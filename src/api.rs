use crate::browser::{connect_or_start_browser, find_outlook_page};
use anyhow::{Context, Result, anyhow};
use chromiumoxide::Page;
use chromiumoxide::browser::Browser;
use serde::{Deserialize, Serialize};
use serde_json::Value;

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Message {
    pub id: String,
    #[serde(
        rename = "conversationId",
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub conversation_id: Option<String>,
    pub subject: Option<String>,
    pub from: Option<String>,
    pub body: Option<String>,
    pub preview: Option<String>,
    #[serde(default)]
    pub labels: Vec<String>,
    #[serde(rename = "isUnread", default)]
    pub is_unread: bool,
}

pub struct Client {
    port: u16,
}

const MENU_SETTLE_DELAY_MS: u64 = 500;
const CATEGORY_SUBMENU_WAIT_MS: u64 = 200;
const CATEGORY_SUBMENU_MAX_ATTEMPTS: u32 = 10;

async fn settle_after_menu_interaction() {
    tokio::time::sleep(tokio::time::Duration::from_millis(MENU_SETTLE_DELAY_MS)).await;
}

async fn ensure_message_is_visible(page: &Page, id: &str) -> Result<()> {
    if crate::menu::wait_for_message(page, id).await? {
        return Ok(());
    }

    anyhow::bail!("Message not found or not visible: {}", id);
}

fn require_message_position(position: Option<(f64, f64)>, id: &str) -> Result<(f64, f64)> {
    position.ok_or_else(|| anyhow!("Message not found: {}", id))
}

async fn open_context_menu_for_message(page: &Page, id: &str) -> Result<()> {
    if crate::menu::is_context_menu_open(page).await? {
        return Ok(());
    }

    let position = crate::menu::get_message_position(page, id).await?;
    let (x, y) = require_message_position(position, id)?;
    crate::menu::open_context_menu_at(page, x, y).await
}

async fn is_category_submenu_open(page: &Page) -> Result<bool> {
    if crate::menu::is_category_visible(page, "category").await? {
        return Ok(true);
    }

    crate::menu::is_category_visible(page, "Manage categories").await
}

async fn wait_for_category_submenu(page: &Page) -> Result<()> {
    for _ in 0..CATEGORY_SUBMENU_MAX_ATTEMPTS {
        if is_category_submenu_open(page).await? {
            return Ok(());
        }
        tokio::time::sleep(tokio::time::Duration::from_millis(CATEGORY_SUBMENU_WAIT_MS)).await;
    }

    anyhow::bail!("Category submenu didn't open");
}

async fn ensure_category_submenu_is_open(page: &Page) -> Result<()> {
    if is_category_submenu_open(page).await? {
        return Ok(());
    }

    if !crate::menu::is_categorize_button_visible(page).await? {
        anyhow::bail!("Categorize button not found in context menu");
    }

    crate::menu::click_categorize(page, Some(300)).await?;
    wait_for_category_submenu(page).await
}

async fn reopen_context_menu_and_category_submenu(page: &Page, id: &str) -> Result<()> {
    crate::menu::close_menus(page).await?;
    settle_after_menu_interaction().await;
    open_context_menu_for_message(page, id).await?;
    crate::menu::click_categorize(page, Some(500)).await
}

async fn ensure_category_exists(page: &Page, id: &str, label: &str) -> Result<()> {
    if crate::menu::is_category_visible(page, label).await? {
        return Ok(());
    }

    ensure_category_submenu_is_open(page).await?;
    if crate::menu::is_category_visible(page, label).await? {
        return Ok(());
    }

    crate::menu::create_category(page, label).await?;
    reopen_context_menu_and_category_submenu(page, id).await
}

async fn find_first_message_id(page: &Page) -> Result<String> {
    let first_msg_script = r#"
        (() => {
            const item = document.querySelector('[data-convid]');
            return item?.getAttribute('data-convid') || null;
        })()
    "#;

    let result = page.evaluate(first_msg_script).await?;
    let msg_id: Option<String> = result.into_value().ok();
    parse_first_message_id(msg_id)
}

fn parse_first_message_id(msg_id: Option<String>) -> Result<String> {
    msg_id.ok_or_else(|| anyhow!("No messages found to open category menu"))
}

async fn open_manage_categories_dialog(page: &Page, msg_id: &str) -> Result<()> {
    ensure_message_is_visible(page, msg_id).await?;
    open_context_menu_for_message(page, msg_id).await?;
    crate::menu::click_categorize(page, Some(800)).await?;
    crate::menu::click_manage_categories(page, Some(1000)).await
}

async fn close_categories_dialog(page: &Page) -> Result<()> {
    let close_script = r#"
        (() => {
            // Try close button first
            const closeBtn = document.querySelector('[role="dialog"] button[aria-label*="Close"], [role="dialog"] button[aria-label*="close"]');
            if (closeBtn) { closeBtn.click(); return true; }
            // Try clicking backdrop/overlay
            const backdrop = document.querySelector('[class*="overlay"], [class*="backdrop"]');
            if (backdrop) { backdrop.click(); return true; }
            // Click outside dialog
            document.body.click();
            return false;
        })()
    "#;

    page.evaluate(close_script).await?;
    tokio::time::sleep(tokio::time::Duration::from_millis(300)).await;
    Ok(())
}

async fn get_categories_with_fallback(page: &Page) -> Result<Vec<String>> {
    let categories = crate::menu::extract_categories_from_dialog(page).await?;
    close_categories_dialog(page).await?;

    if !categories.is_empty() {
        return Ok(categories);
    }

    let fallback_categories = crate::menu::extract_categories_from_submenu(page).await?;
    crate::browser::press_key(page, "Escape", None, None).await?;
    Ok(fallback_categories)
}

async fn apply_label_to_visible_message(page: &Page, id: &str, label: &str) -> Result<()> {
    crate::menu::close_menus(page).await?;
    settle_after_menu_interaction().await;
    ensure_message_is_visible(page, id).await?;
    open_context_menu_for_message(page, id).await?;
    ensure_category_exists(page, id, label).await?;
    crate::menu::click_category(page, label, Some(300)).await
}

async fn open_outlook_page(port: u16) -> Result<(Browser, Page)> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    Ok((browser, page))
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MessageShortcutAction {
    Archive,
    Trash,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MessageMoveAction {
    Archive,
    Delete,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum MessageReadStateAction {
    MarkRead,
    MarkUnread,
}

#[derive(Debug, Deserialize)]
struct OutlookConversationId {
    #[serde(rename = "ConversationId")]
    conversation_id: String,
}

fn shortcut_key_for_action(action: MessageShortcutAction) -> &'static str {
    match action {
        MessageShortcutAction::Archive => "e",
        MessageShortcutAction::Trash => "Delete",
    }
}

fn menu_item_for_read_state(action: MessageReadStateAction) -> &'static str {
    match action {
        MessageReadStateAction::MarkRead => "mark as read",
        MessageReadStateAction::MarkUnread => "mark as unread",
    }
}

fn read_state_value(action: MessageReadStateAction) -> bool {
    matches!(action, MessageReadStateAction::MarkRead)
}

fn destination_folder_for_move(action: MessageMoveAction) -> Option<&'static str> {
    match action {
        MessageMoveAction::Archive => Some("archive"),
        MessageMoveAction::Delete => None,
    }
}

fn current_utc_timestamp() -> Result<String> {
    let now = std::time::SystemTime::now();
    let offset = time::OffsetDateTime::from(now);
    let format =
        time::macros::format_description!("[year]-[month]-[day]T[hour]:[minute]:[second].000Z");
    offset
        .format(format)
        .map_err(|err| anyhow!("Failed to format timestamp: {}", err))
}

fn build_apply_conversation_action_body(action: Value) -> Value {
    serde_json::json!({
        "__type": "ApplyConversationActionJsonRequest:#Exchange",
        "Header": {
            "__type": "JsonRequestHeaders:#Exchange",
            "RequestServerVersion": "V2018_01_08",
            "TimeZoneContext": {
                "__type": "TimeZoneContext:#Exchange",
                "TimeZoneDefinition": {
                    "__type": "TimeZoneDefinitionType:#Exchange",
                    "Id": "Central Standard Time"
                }
            }
        },
        "Body": {
            "__type": "ApplyConversationActionRequest:#Exchange",
            "ConversationActions": [action],
            "ReturnMovedItemIds": false
        }
    })
}

fn conversation_action_base(conversation_id: &str, action: &str, last_sync_time: &str) -> Value {
    serde_json::json!({
        "__type": "ConversationAction:#Exchange",
        "Action": action,
        "ConversationId": {
            "__type": "ItemId:#Exchange",
            "Id": conversation_id
        },
        "ConversationLastSyncTime": last_sync_time
    })
}

fn build_read_state_action_body(
    conversation_id: &str,
    is_read: bool,
    last_sync_time: &str,
) -> Value {
    let mut action = conversation_action_base(conversation_id, "SetReadState", last_sync_time);
    action["IsRead"] = serde_json::json!(is_read);
    action["SuppressReadReceipts"] = serde_json::json!(true);
    build_apply_conversation_action_body(action)
}

fn build_move_action_body(
    conversation_id: &str,
    destination_folder: &str,
    last_sync_time: &str,
) -> Value {
    let mut action = conversation_action_base(conversation_id, "Move", last_sync_time);
    action["DestinationFolderId"] = serde_json::json!({
        "__type": "TargetFolderId:#Exchange",
        "BaseFolderId": {
            "__type": "DistinguishedFolderId:#Exchange",
            "Id": destination_folder
        }
    });
    build_apply_conversation_action_body(action)
}

fn build_delete_action_body(conversation_id: &str, last_sync_time: &str) -> Value {
    let mut action = conversation_action_base(conversation_id, "Delete", last_sync_time);
    action["DeleteType"] = serde_json::json!("MoveToDeletedItems");
    build_apply_conversation_action_body(action)
}

fn parse_apply_conversation_action_response(response_text: &str) -> Result<()> {
    let response: Value = serde_json::from_str(response_text)
        .context("Failed to parse ApplyConversationAction response")?;
    let response_message = &response["Body"]["ResponseMessages"]["Items"][0];
    let response_code = response_message["ResponseCode"]
        .as_str()
        .unwrap_or("Unknown");
    if response_code == "NoError" {
        return Ok(());
    }

    let response_class = response_message["ResponseClass"]
        .as_str()
        .unwrap_or("Unknown");
    anyhow::bail!(
        "ApplyConversationAction failed: {} ({})",
        response_code,
        response_class
    );
}

fn id_looks_like_conversation_id(id: &str) -> bool {
    id.starts_with("AQQk")
}

fn normalize_owa_id(id: &str) -> String {
    id.replace('-', "/").replace('_', "+")
}

async fn resolve_conversation_id(base_url: &str, token: &str, id: &str) -> Result<String> {
    if id_looks_like_conversation_id(id) {
        return Ok(normalize_owa_id(id));
    }

    let url = crate::rest::add_select_query(
        crate::rest::outlook_message_url(base_url, id)?,
        "ConversationId",
    );
    let response_text = crate::rest::get_outlook_api_text(url, token).await?;
    let response: OutlookConversationId =
        serde_json::from_str(&response_text).context("Failed to parse Outlook conversation id")?;
    Ok(normalize_owa_id(&response.conversation_id))
}

async fn run_shortcut_action_on_message(
    port: u16,
    id: &str,
    action: MessageShortcutAction,
) -> Result<()> {
    use crate::browser::{click_element, press_key};

    let (_browser, page) = open_outlook_page(port).await?;
    let selector = crate::browser::message_selector(id);
    click_element(&page, &selector, None).await?;
    press_key(&page, shortcut_key_for_action(action), None, None).await
}

async fn run_read_state_action_on_message(
    port: u16,
    id: &str,
    action: MessageReadStateAction,
) -> Result<()> {
    use crate::menu::{click_menu_item, open_context_menu};

    let (_browser, page) = open_outlook_page(port).await?;
    let selector = crate::browser::message_selector(id);
    open_context_menu(&page, &selector).await?;
    click_menu_item(&page, menu_item_for_read_state(action), None).await
}

async fn run_read_state_action_via_api(
    port: u16,
    id: &str,
    action: MessageReadStateAction,
) -> Result<()> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let browser_headers = crate::rest::extract_browser_request_headers(&page).await?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let conversation_id = resolve_conversation_id(base_url, &token, id).await?;
    let timestamp = current_utc_timestamp()?;
    let body = build_read_state_action_body(&conversation_id, read_state_value(action), &timestamp);
    let response_text = crate::rest::post_owa_urlpostdata(
        base_url,
        &token,
        &browser_headers,
        "ApplyConversationAction",
        &body,
    )
    .await?;
    parse_apply_conversation_action_response(&response_text)
}

async fn run_move_action_via_api(port: u16, id: &str, action: MessageMoveAction) -> Result<()> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let browser_headers = crate::rest::extract_browser_request_headers(&page).await?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let conversation_id = resolve_conversation_id(base_url, &token, id).await?;
    let timestamp = current_utc_timestamp()?;
    let body = match destination_folder_for_move(action) {
        Some(destination_folder) => {
            build_move_action_body(&conversation_id, destination_folder, &timestamp)
        }
        None => build_delete_action_body(&conversation_id, &timestamp),
    };
    let response_text = crate::rest::post_owa_urlpostdata(
        base_url,
        &token,
        &browser_headers,
        "ApplyConversationAction",
        &body,
    )
    .await?;
    parse_apply_conversation_action_response(&response_text)
}

impl Client {
    pub fn new(port: u16) -> Self {
        Self { port }
    }

    pub async fn list_messages(&self, max: u32) -> Result<Vec<Message>> {
        crate::list::list_messages(self.port, max).await
    }

    pub async fn list_spam(&self, max: u32) -> Result<Vec<Message>> {
        crate::list::list_spam(self.port, max).await
    }

    pub async fn get_message(&self, id: &str) -> Result<Message> {
        crate::list::get_message(self.port, id).await
    }

    pub async fn add_label(&self, id: &str, label: &str) -> Result<()> {
        let (_browser, page) = open_outlook_page(self.port).await?;
        apply_label_to_visible_message(&page, id, label).await
    }

    pub async fn remove_label(&self, id: &str, label: &str) -> Result<()> {
        // Remove label is the same as add label - clicking toggles the category
        self.add_label(id, label).await
    }

    pub async fn get_unsubscribe_url(&self, id: &str) -> Result<Option<String>> {
        use crate::browser::click_element;

        let browser = connect_or_start_browser(self.port).await?;
        let page = find_outlook_page(&browser).await?;

        let selector = crate::browser::message_selector(id);
        click_element(&page, &selector, Some(2000)).await?;

        // Search for unsubscribe links in the message body
        let script = r#"
            (() => {
                const bodyEl = document.querySelector('div[role="document"]');
                if (!bodyEl) return null;

                // Look for links with "unsubscribe" in text or href
                const links = bodyEl.querySelectorAll('a[href]');
                for (const link of links) {
                    const href = link.href || '';
                    const text = link.textContent?.toLowerCase() || '';
                    if (text.includes('unsubscribe') ||
                        text.includes('opt out') ||
                        text.includes('opt-out') ||
                        href.toLowerCase().includes('unsubscribe') ||
                        href.toLowerCase().includes('optout')) {
                        return href;
                    }
                }

                // Also check for List-Unsubscribe in any visible headers
                const allText = bodyEl.innerText || '';
                const match = allText.match(/unsubscribe[:\s]*(https?:\/\/[^\s<>"]+)/i);
                if (match) {
                    return match[1];
                }

                return null;
            })()
        "#;

        let result = page.evaluate(script).await?;
        Ok(result.into_value::<Option<String>>().unwrap_or(None))
    }

    pub async fn archive(&self, id: &str) -> Result<()> {
        match run_move_action_via_api(self.port, id, MessageMoveAction::Archive).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        run_shortcut_action_on_message(self.port, id, MessageShortcutAction::Archive).await
    }

    pub async fn trash(&self, id: &str) -> Result<()> {
        match run_move_action_via_api(self.port, id, MessageMoveAction::Delete).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        run_shortcut_action_on_message(self.port, id, MessageShortcutAction::Trash).await
    }

    pub async fn mark_spam(&self, id: &str) -> Result<()> {
        use crate::menu::{click_menu_item, open_context_menu};

        let browser = connect_or_start_browser(self.port).await?;
        let page = find_outlook_page(&browser).await?;

        let selector = crate::browser::message_selector(id);
        open_context_menu(&page, &selector).await?;

        // Click "Report" to open submenu
        click_menu_item(&page, "report", Some(500)).await?;

        // Click "Junk" in submenu
        click_menu_item(&page, "junk", None).await?;

        Ok(())
    }

    pub async fn unspam(&self, id: &str) -> Result<()> {
        use crate::browser::navigate_to_junk;
        use crate::menu::{click_menu_item, open_context_menu};

        let browser = connect_or_start_browser(self.port).await?;
        let page = find_outlook_page(&browser).await?;

        navigate_to_junk(&page).await?;

        let selector = crate::browser::message_selector(id);
        open_context_menu(&page, &selector).await?;

        // Try "Not junk" first, fall back to "Move to" -> "Inbox"
        if click_menu_item(&page, "not junk", None).await.is_err() {
            click_menu_item(&page, "move", Some(500)).await?;
            click_menu_item(&page, "inbox", None).await?;
        }

        Ok(())
    }

    pub async fn mark_read(&self, id: &str) -> Result<()> {
        match run_read_state_action_via_api(self.port, id, MessageReadStateAction::MarkRead).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        run_read_state_action_on_message(self.port, id, MessageReadStateAction::MarkRead).await
    }

    pub async fn mark_unread(&self, id: &str) -> Result<()> {
        match run_read_state_action_via_api(self.port, id, MessageReadStateAction::MarkUnread).await
        {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        run_read_state_action_on_message(self.port, id, MessageReadStateAction::MarkUnread).await
    }

    pub async fn clear_labels(&self, id: &str) -> Result<()> {
        use crate::menu::{click_menu_item, open_context_menu};

        let browser = connect_or_start_browser(self.port).await?;
        let page = find_outlook_page(&browser).await?;

        let selector = crate::browser::message_selector(id);
        open_context_menu(&page, &selector).await?;

        click_menu_item(&page, "categorize", Some(500)).await?;
        click_menu_item(&page, "clear", None).await?;
        Ok(())
    }

    pub async fn list_labels(&self) -> Result<Vec<String>> {
        use crate::browser::navigate_to_inbox;

        let (_browser, page) = open_outlook_page(self.port).await?;
        navigate_to_inbox(&page).await?;
        let msg_id = find_first_message_id(&page).await?;
        open_manage_categories_dialog(&page, &msg_id).await?;
        get_categories_with_fallback(&page).await
    }
}

#[cfg(test)]
mod tests {
    use super::{
        MessageReadStateAction, MessageShortcutAction, build_delete_action_body,
        build_move_action_body, build_read_state_action_body, menu_item_for_read_state,
        normalize_owa_id, parse_first_message_id, require_message_position,
        shortcut_key_for_action,
    };

    #[test]
    fn require_message_position_returns_coordinates() {
        let result = require_message_position(Some((12.5, 33.0)), "msg-1");
        assert_eq!(result.unwrap(), (12.5, 33.0));
    }

    #[test]
    fn require_message_position_fails_when_missing() {
        let err = require_message_position(None, "msg-1").unwrap_err();
        assert_eq!(err.to_string(), "Message not found: msg-1");
    }

    #[test]
    fn parse_first_message_id_returns_value() {
        let msg_id = parse_first_message_id(Some("abc-123".to_string())).unwrap();
        assert_eq!(msg_id, "abc-123");
    }

    #[test]
    fn parse_first_message_id_errors_without_value() {
        let err = parse_first_message_id(None).unwrap_err();
        assert_eq!(err.to_string(), "No messages found to open category menu");
    }

    #[test]
    fn shortcut_key_for_action_maps_archive_and_trash() {
        assert_eq!(shortcut_key_for_action(MessageShortcutAction::Archive), "e");
        assert_eq!(
            shortcut_key_for_action(MessageShortcutAction::Trash),
            "Delete"
        );
    }

    #[test]
    fn menu_item_for_read_state_maps_read_and_unread() {
        assert_eq!(
            menu_item_for_read_state(MessageReadStateAction::MarkRead),
            "mark as read"
        );
        assert_eq!(
            menu_item_for_read_state(MessageReadStateAction::MarkUnread),
            "mark as unread"
        );
    }

    #[test]
    fn read_state_action_body_sets_conversation_id_and_state() {
        let read_body =
            build_read_state_action_body("conversation-1", true, "2026-06-23T09:13:19.000Z");
        let unread_body =
            build_read_state_action_body("conversation-1", false, "2026-06-23T09:13:19.000Z");

        assert_eq!(
            read_body["Body"]["ConversationActions"][0]["Action"],
            "SetReadState"
        );
        assert_eq!(
            read_body["Body"]["ConversationActions"][0]["ConversationId"]["Id"],
            "conversation-1"
        );
        assert_eq!(read_body["Body"]["ConversationActions"][0]["IsRead"], true);
        assert_eq!(
            unread_body["Body"]["ConversationActions"][0]["IsRead"],
            false
        );
    }

    #[test]
    fn move_action_body_sets_archive_destination() {
        let body = build_move_action_body("conversation-1", "archive", "2026-06-23T09:13:19.000Z");
        let action = &body["Body"]["ConversationActions"][0];

        assert_eq!(action["Action"], "Move");
        assert_eq!(action["ConversationId"]["Id"], "conversation-1");
        assert_eq!(
            action["DestinationFolderId"]["BaseFolderId"]["__type"],
            "DistinguishedFolderId:#Exchange"
        );
        assert_eq!(
            action["DestinationFolderId"]["BaseFolderId"]["Id"],
            "archive"
        );
        assert_eq!(
            action["ConversationLastSyncTime"],
            "2026-06-23T09:13:19.000Z"
        );
    }

    #[test]
    fn delete_action_body_moves_to_deleted_items() {
        let body = build_delete_action_body("conversation-1", "2026-06-23T09:13:19.000Z");
        let action = &body["Body"]["ConversationActions"][0];

        assert_eq!(action["Action"], "Delete");
        assert_eq!(action["ConversationId"]["Id"], "conversation-1");
        assert_eq!(action["DeleteType"], "MoveToDeletedItems");
        assert_eq!(
            action["ConversationLastSyncTime"],
            "2026-06-23T09:13:19.000Z"
        );
    }

    #[test]
    fn normalize_owa_id_converts_base64url_characters() {
        assert_eq!(normalize_owa_id("AQQk-abc_def=="), "AQQk/abc+def==");
    }
}
