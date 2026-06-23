use crate::browser::{connect_or_start_browser, find_outlook_page};
use anyhow::{Context, Result, anyhow};
use base64::Engine;
use chromiumoxide::Page;
use chromiumoxide::browser::Browser;
use quick_xml::Reader;
use quick_xml::events::Event;
use serde::{Deserialize, Serialize};
use serde_json::Value;

mod owa;
use owa::{
    add_category, build_delete_action_body, build_get_user_configuration_body,
    build_mark_as_junk_body, build_move_action_body, build_read_state_action_body,
    build_update_categories_body, remove_category,
};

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

#[derive(Debug, Deserialize)]
struct OutlookItemIdentity {
    #[serde(rename = "Id")]
    id: String,
    #[serde(rename = "ChangeKey")]
    change_key: String,
    #[serde(rename = "Categories", default)]
    categories: Vec<String>,
}

#[derive(Debug, Deserialize)]
struct OutlookUnsubscribeMessage {
    #[serde(rename = "InternetMessageHeaders", default)]
    internet_message_headers: Vec<OutlookInternetMessageHeader>,
    #[serde(rename = "Body")]
    body: Option<OutlookUnsubscribeBody>,
}

#[derive(Debug, Deserialize)]
struct OutlookInternetMessageHeader {
    #[serde(rename = "Name")]
    name: String,
    #[serde(rename = "Value")]
    value: String,
}

#[derive(Debug, Deserialize)]
struct OutlookUnsubscribeBody {
    #[serde(rename = "Content")]
    content: Option<String>,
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

fn parse_category_list_response(response_text: &str) -> Result<Vec<String>> {
    let response: Value = serde_json::from_str(response_text)
        .context("Failed to parse GetUserConfiguration response")?;
    let response_message = &response["Body"]["ResponseMessages"]["Items"][0];
    ensure_owa_response_ok(response_message, "GetUserConfiguration")?;
    let xml_data = response_message["UserConfiguration"]["XmlData"]
        .as_str()
        .ok_or_else(|| anyhow!("GetUserConfiguration response missing XmlData"))?;
    let xml = decode_category_xml(xml_data)?;
    parse_category_names_from_xml(&xml)
}

fn parse_unsubscribe_response(response_text: &str) -> Result<Option<String>> {
    let message: OutlookUnsubscribeMessage =
        serde_json::from_str(response_text).context("Failed to parse Outlook unsubscribe data")?;
    Ok(find_unsubscribe_url(&message))
}

fn find_unsubscribe_url(message: &OutlookUnsubscribeMessage) -> Option<String> {
    find_list_unsubscribe_url(&message.internet_message_headers).or_else(|| {
        message
            .body
            .as_ref()
            .and_then(|body| body.content.as_deref())
            .and_then(find_body_unsubscribe_url)
    })
}

fn find_list_unsubscribe_url(headers: &[OutlookInternetMessageHeader]) -> Option<String> {
    headers
        .iter()
        .find(|header| header.name.eq_ignore_ascii_case("List-Unsubscribe"))
        .and_then(|header| first_http_url(&header.value))
}

fn find_body_unsubscribe_url(body: &str) -> Option<String> {
    first_http_url(body)
        .filter(|url| body_mentions_unsubscribe(body) || url_mentions_unsubscribe(url))
}

fn body_mentions_unsubscribe(body: &str) -> bool {
    let body = body.to_ascii_lowercase();
    body.contains("unsubscribe") || body.contains("opt out") || body.contains("opt-out")
}

fn url_mentions_unsubscribe(url: &str) -> bool {
    let url = url.to_ascii_lowercase();
    url.contains("unsubscribe") || url.contains("optout") || url.contains("opt-out")
}

fn first_http_url(text: &str) -> Option<String> {
    text.split(is_url_boundary)
        .map(trim_url_punctuation)
        .find(is_http_url)
        .map(str::to_string)
}

fn is_url_boundary(character: char) -> bool {
    character.is_whitespace() || matches!(character, '<' | '>' | '"' | '\'' | ',')
}

fn trim_url_punctuation(candidate: &str) -> &str {
    candidate.trim_end_matches(['.', ';', ':', ')', ']', '}'])
}

fn is_http_url(candidate: &&str) -> bool {
    let Ok(url) = reqwest::Url::parse(candidate) else {
        return false;
    };
    matches!(url.scheme(), "http" | "https")
}

fn ensure_owa_response_ok(response_message: &Value, action: &str) -> Result<()> {
    let response_code = response_message["ResponseCode"]
        .as_str()
        .unwrap_or("Unknown");
    if response_code == "NoError" {
        return Ok(());
    }

    let response_class = response_message["ResponseClass"]
        .as_str()
        .unwrap_or("Unknown");
    anyhow::bail!("{} failed: {} ({})", action, response_code, response_class);
}

fn decode_category_xml(xml_data: &str) -> Result<String> {
    let bytes = base64::engine::general_purpose::STANDARD
        .decode(xml_data)
        .context("Failed to decode CategoryList XmlData")?;
    String::from_utf8(bytes).context("CategoryList XmlData was not UTF-8")
}

fn parse_category_names_from_xml(xml: &str) -> Result<Vec<String>> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut labels = Vec::new();

    loop {
        let event = reader
            .read_event()
            .context("Failed to parse CategoryList XML")?;
        match event {
            Event::Empty(element) | Event::Start(element) => {
                append_category_name(&reader, &element, &mut labels)?;
            }
            Event::Eof => return Ok(labels),
            _ => {}
        }
    }
}

fn append_category_name(
    reader: &Reader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    labels: &mut Vec<String>,
) -> Result<()> {
    if element.name().as_ref() != b"category" {
        return Ok(());
    }

    for attribute in element.attributes() {
        let attribute = attribute.context("Failed to parse CategoryList XML attribute")?;
        if attribute.key.as_ref() != b"name" {
            continue;
        }

        let label = attribute
            .decode_and_unescape_value(reader.decoder())
            .context("Failed to decode category name")?;
        labels.push(label.into_owned());
    }
    Ok(())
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

async fn resolve_item_identity(
    base_url: &str,
    token: &str,
    id: &str,
) -> Result<OutlookItemIdentity> {
    if id_looks_like_conversation_id(id) {
        anyhow::bail!("MarkAsJunk requires a message id, got a conversation id");
    }

    let url = crate::rest::add_select_query(
        crate::rest::outlook_message_url(base_url, id)?,
        "Id,ChangeKey,Categories",
    );
    let response_text = crate::rest::get_outlook_api_text(url, token).await?;
    let mut response: OutlookItemIdentity =
        serde_json::from_str(&response_text).context("Failed to parse Outlook item identity")?;
    response.id = normalize_owa_id(&response.id);
    Ok(response)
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

async fn run_mark_as_junk_via_api(port: u16, id: &str, is_junk: bool) -> Result<()> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let browser_headers = crate::rest::extract_browser_request_headers(&page).await?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let item = resolve_item_identity(base_url, &token, id).await?;
    let body = build_mark_as_junk_body(&item.id, &item.change_key, is_junk);
    let response_text =
        crate::rest::post_owa_urlpostdata(base_url, &token, &browser_headers, "MarkAsJunk", &body)
            .await?;
    parse_apply_conversation_action_response(&response_text)
}

async fn run_update_categories_via_api(port: u16, id: &str, categories: &[String]) -> Result<()> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let browser_headers = crate::rest::extract_browser_request_headers(&page).await?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let item = resolve_item_identity(base_url, &token, id).await?;
    let body = build_update_categories_body(&item, categories);
    let response_text =
        crate::rest::post_owa_urlpostdata(base_url, &token, &browser_headers, "UpdateItem", &body)
            .await?;
    parse_apply_conversation_action_response(&response_text)
}

async fn list_labels_via_api(port: u16) -> Result<Vec<String>> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let browser_headers = crate::rest::extract_browser_request_headers(&page).await?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let body = build_get_user_configuration_body();
    let response_text = crate::rest::post_owa_urlpostdata(
        base_url,
        &token,
        &browser_headers,
        "GetUserConfiguration",
        &body,
    )
    .await?;
    parse_category_list_response(&response_text)
}

async fn get_unsubscribe_url_via_api(port: u16, id: &str) -> Result<Option<String>> {
    if id_looks_like_conversation_id(id) {
        anyhow::bail!("unsubscribe requires a message id, got a conversation id");
    }

    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let url = crate::rest::add_select_query(
        crate::rest::outlook_message_url(base_url, id)?,
        "InternetMessageHeaders,Body",
    );
    let response_text = crate::rest::get_outlook_api_text(url, &token).await?;
    parse_unsubscribe_response(&response_text)
}

async fn run_label_change_via_api(port: u16, id: &str, label: &str, add: bool) -> Result<()> {
    let (_browser, page) = open_outlook_page(port).await?;
    let token = crate::rest::extract_outlook_api_token(&page)
        .await?
        .ok_or_else(|| anyhow!("Outlook API token not found"))?;
    let base_url = crate::rest::outlook_api_base_url(&page).await?;
    let item = resolve_item_identity(base_url, &token, id).await?;
    let categories = if add {
        add_category(&item.categories, label)
    } else {
        remove_category(&item.categories, label)
    };
    run_update_categories_via_api(port, id, &categories).await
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
        match run_label_change_via_api(self.port, id, label, true).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        let (_browser, page) = open_outlook_page(self.port).await?;
        apply_label_to_visible_message(&page, id, label).await
    }

    pub async fn remove_label(&self, id: &str, label: &str) -> Result<()> {
        match run_label_change_via_api(self.port, id, label, false).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

        // Browser fallback toggles the category by clicking it.
        let (_browser, page) = open_outlook_page(self.port).await?;
        apply_label_to_visible_message(&page, id, label).await
    }

    pub async fn get_unsubscribe_url(&self, id: &str) -> Result<Option<String>> {
        get_unsubscribe_url_via_api(self.port, id).await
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
        match run_mark_as_junk_via_api(self.port, id, true).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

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
        match run_mark_as_junk_via_api(self.port, id, false).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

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
        match run_update_categories_via_api(self.port, id, &[]).await {
            Ok(()) => return Ok(()),
            Err(err) if !id_looks_like_conversation_id(id) => return Err(err),
            Err(_) => {}
        }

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
        list_labels_via_api(self.port).await
    }
}

#[cfg(test)]
mod tests;
