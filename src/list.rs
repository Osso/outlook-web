use crate::api::Message;
use crate::browser::{connect_or_start_browser, find_outlook_page, navigate_to_inbox};
use anyhow::{Context, Result};
use chromiumoxide::Page;
use reqwest::Url;
use serde::Deserialize;

const OUTLOOK_API_SELECT_LIST: &str =
    "Id,Subject,From,BodyPreview,IsRead,Categories,ReceivedDateTime";
const OUTLOOK_API_SELECT_READ: &str = "Id,Subject,From,BodyPreview,Body,IsRead,Categories";
const OUTLOOK_TOKEN_TARGET: &str = "service::outlook.office.com::mbi_ssl";
const EXTRACT_OUTLOOK_API_TOKEN_JS: &str = r#"
    (() => {
        const target = "service::outlook.office.com::mbi_ssl";
        for (let i = 0; i < localStorage.length; i++) {
            const key = localStorage.key(i);
            if (!key || !key.includes("|accesstoken|")) continue;
            try {
                const entry = JSON.parse(localStorage.getItem(key) || "{}");
                if ((entry.target || "").toLowerCase() === target) {
                    return entry.secret || "";
                }
            } catch (_) {}
        }
        return "";
    })()
"#;

/// JavaScript function to extract labels from an element
const EXTRACT_LABELS_JS: &str = r#"
    function extractLabels(el) {
        const labels = [];
        // Look for "Remove X" buttons
        el.querySelectorAll('button[aria-label^="Remove "]').forEach(btn => {
            const label = btn.getAttribute('aria-label').replace('Remove ', '');
            if (label && !labels.includes(label)) labels.push(label);
        });
        // Fallback: look for elements with category title
        if (labels.length === 0) {
            el.querySelectorAll('[title^="Search for all messages with the category "]').forEach(el => {
                const title = el.getAttribute('title');
                const label = title.replace('Search for all messages with the category ', '');
                if (label && !labels.includes(label)) labels.push(label);
            });
        }
        return labels;
    }
"#;

const EXTRACT_LABELS_PLACEHOLDER: &str = "__EXTRACT_LABELS__";

const EXTRACT_MESSAGE_LIST_JS_TEMPLATE: &str = r#"
    (() => {
        __EXTRACT_LABELS__
        const messages = [];
        const items = document.querySelectorAll('[data-convid]');
        items.forEach(item => {
            const id = item.getAttribute('data-convid');
            const ariaLabel = item.getAttribute('aria-label') || '';
            const labels = extractLabels(item);

            // Extract from DOM elements using stable patterns
            let from = '';
            let subject = '';
            let preview = '';

            // Sender: span with email address in title attribute
            const senderEl = item.querySelector('span[title*="@"]');
            if (senderEl) {
                from = senderEl.textContent?.trim() || '';
            }

            // Subject and preview: find text spans that aren't the sender
            const allSpans = item.querySelectorAll('span[title]');
            for (const span of allSpans) {
                const title = span.getAttribute('title') || '';
                const text = span.textContent?.trim() || '';
                // Skip sender (has @ in title) and empty spans
                if (title.includes('@') || !text) continue;
                // Skip time spans (contain : like "15:38")
                if (/^\d{1,2}:\d{2}$/.test(text)) continue;
                // Skip recipient lists (names separated by semicolons like "John; Jane" or "A; B; C")
                // These are CC/To lists, not subject lines - but use first name as sender if needed
                if (text.includes(';')) {
                    const parts = text.split(';').map(p => p.trim());
                    // Detect if any part contains an email address
                    const hasEmails = parts.some(p => p.includes('@'));
                    // Or if all parts look like names (start with capital, reasonably short)
                    const looksLikeNames = parts.every(p => p.length > 0 && p.length < 40 && /^[A-Z]/.test(p));
                    if ((hasEmails || looksLikeNames) && parts.length >= 2) {
                        // Use first name as sender if we don't have one yet
                        if (!from && parts[0] && !parts[0].includes('@')) {
                            from = parts[0];
                        }
                        continue;
                    }
                }
                // First non-sender span with title is likely subject
                if (!subject) {
                    subject = title || text;
                }
            }

            // Preview: look for longer text content that's not the subject
            const textSpans = item.querySelectorAll('span');
            for (const span of textSpans) {
                const text = span.textContent?.trim() || '';
                if (text.length > 50 && text !== subject && !text.includes('@')) {
                    preview = text;
                    break;
                }
            }

            // Check for Unread marker
            const isUnread = ariaLabel.toLowerCase().includes('unread');

            if (id) {
                messages.push({ id, subject, from, preview, labels, isUnread });
            }
        });
        return JSON.stringify(messages);
    })()
"#;

const GET_MESSAGE_JS_TEMPLATE: &str = r#"
    (() => {
        __EXTRACT_LABELS__
        const labels = extractLabels(document);

        // Get subject - prefer title attribute for full text
        let subject = '';
        const subjectEl = document.querySelector('.allowTextSelection, [class*="SubjectLine"], [class*="JdFsz"]');
        if (subjectEl) {
            subject = subjectEl.getAttribute('title') || subjectEl.textContent?.trim() || '';
        }

        // From
        let from = '';
        const senderEl = document.querySelector('[class*="Sender"], [class*="sender"], [class*="From"], button[class*="Persona"]');
        if (senderEl) {
            from = senderEl.textContent?.trim();
        }
        if (!from) {
            const selected = document.querySelector('[data-convid][aria-selected="true"]');
            if (selected) {
                const label = selected.getAttribute('aria-label') || '';
                const match = label.match(/^([^<]+?)(?:\s+(?:Re:|Fw:|New\s|Your\s|Microsoft|Amazon))/i);
                if (match) from = match[1].trim();
            }
        }

        // Body
        const bodyEl = document.querySelector('div[role="document"]');
        const body = bodyEl?.innerText?.trim();

        // Get ID from selected item
        const selected = document.querySelector('[data-convid][aria-selected="true"]');
        const id = selected?.getAttribute('data-convid') || '';

        return JSON.stringify({ id, subject, from, body, labels, isUnread: false });
    })()
"#;

async fn evaluate_message_list_script(page: &Page) -> Result<String> {
    let script = render_script_template(EXTRACT_MESSAGE_LIST_JS_TEMPLATE);
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<String>().unwrap_or_default())
}

fn parse_and_truncate_messages(messages_json: &str, max: u32) -> Vec<Message> {
    let mut parsed: Vec<Message> = serde_json::from_str(messages_json).unwrap_or_default();
    parsed.truncate(max as usize);
    parsed
}

async fn evaluate_get_message_script(page: &Page) -> Result<String> {
    let script = render_script_template(GET_MESSAGE_JS_TEMPLATE);
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<String>().unwrap_or_default())
}

fn render_script_template(template: &str) -> String {
    template.replace(EXTRACT_LABELS_PLACEHOLDER, EXTRACT_LABELS_JS)
}

fn parse_message(message_json: &str) -> Result<Message> {
    serde_json::from_str(message_json).context("Failed to parse message")
}

#[derive(Debug, Deserialize)]
struct OutlookMessageList {
    value: Vec<OutlookMessage>,
}

#[derive(Debug, Deserialize)]
struct OutlookMessage {
    #[serde(rename = "Id")]
    id: String,
    #[serde(rename = "Subject")]
    subject: Option<String>,
    #[serde(rename = "From")]
    from: Option<OutlookRecipient>,
    #[serde(rename = "Body")]
    body: Option<OutlookBody>,
    #[serde(rename = "BodyPreview")]
    body_preview: Option<String>,
    #[serde(rename = "Categories", default)]
    categories: Vec<String>,
    #[serde(rename = "IsRead", default)]
    is_read: bool,
}

#[derive(Debug, Deserialize)]
struct OutlookRecipient {
    #[serde(rename = "EmailAddress")]
    email_address: Option<OutlookEmailAddress>,
}

#[derive(Debug, Deserialize)]
struct OutlookEmailAddress {
    #[serde(rename = "Name")]
    name: Option<String>,
    #[serde(rename = "Address")]
    address: Option<String>,
}

#[derive(Debug, Deserialize)]
struct OutlookBody {
    #[serde(rename = "Content")]
    content: Option<String>,
}

fn non_empty_string(value: Option<String>) -> Option<String> {
    value.and_then(|text| {
        let trimmed = text.trim();
        if trimmed.is_empty() { None } else { Some(text) }
    })
}

fn outlook_sender_name(recipient: Option<OutlookRecipient>) -> Option<String> {
    let email_address = recipient?.email_address?;
    non_empty_string(email_address.name).or_else(|| non_empty_string(email_address.address))
}

fn outlook_message_to_message(message: OutlookMessage) -> Message {
    Message {
        id: message.id,
        subject: message.subject,
        from: outlook_sender_name(message.from),
        body: message.body.and_then(|body| body.content),
        preview: message.body_preview,
        labels: message.categories,
        is_unread: !message.is_read,
    }
}

fn parse_outlook_message_list(message_json: &str) -> Result<Vec<Message>> {
    let response: OutlookMessageList =
        serde_json::from_str(message_json).context("Failed to parse Outlook message list")?;
    Ok(response
        .value
        .into_iter()
        .map(outlook_message_to_message)
        .collect())
}

fn parse_outlook_message(message_json: &str) -> Result<Message> {
    let message: OutlookMessage =
        serde_json::from_str(message_json).context("Failed to parse Outlook message")?;
    Ok(outlook_message_to_message(message))
}

async fn extract_outlook_api_token(page: &Page) -> Result<Option<String>> {
    debug_assert!(EXTRACT_OUTLOOK_API_TOKEN_JS.contains(OUTLOOK_TOKEN_TARGET));
    let result = page.evaluate(EXTRACT_OUTLOOK_API_TOKEN_JS).await?;
    let token = result.into_value::<String>().unwrap_or_default();
    Ok(non_empty_string(Some(token)))
}

async fn outlook_api_base_url(page: &Page) -> Result<&'static str> {
    let page_url = page.url().await?.unwrap_or_default();
    if page_url.contains("outlook.live.com") {
        Ok("https://outlook.live.com")
    } else {
        Ok("https://outlook.office.com")
    }
}

fn outlook_api_auth_header(token: &str) -> String {
    format!("MSAuth1.0 usertoken=\"{}\", type=\"MSACT\"", token)
}

fn outlook_messages_url(base_url: &str, max: u32) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/messages")?;
    url.query_pairs_mut()
        .append_pair("$top", &max.to_string())
        .append_pair("$select", OUTLOOK_API_SELECT_LIST);
    Ok(url)
}

fn outlook_message_url(base_url: &str, id: &str) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/messages/")?;
    url.path_segments_mut()
        .map_err(|_| anyhow::anyhow!("Outlook API base URL cannot be a base"))?
        .push(id);
    url.query_pairs_mut()
        .append_pair("$select", OUTLOOK_API_SELECT_READ);
    Ok(url)
}

async fn get_outlook_api_text(url: Url, token: &str) -> Result<String> {
    let response = reqwest::Client::new()
        .get(url)
        .header("Authorization", outlook_api_auth_header(token))
        .header("Accept", "application/json")
        .header("Prefer", "outlook.body-content-type=\"text\"")
        .send()
        .await
        .context("Outlook API request failed")?
        .error_for_status()
        .context("Outlook API returned an error")?;

    response
        .text()
        .await
        .context("Failed to read Outlook API response")
}

async fn list_messages_via_api(page: &Page, max: u32) -> Result<Vec<Message>> {
    let token = extract_outlook_api_token(page)
        .await?
        .ok_or_else(|| anyhow::anyhow!("Outlook API token not found"))?;
    let base_url = outlook_api_base_url(page).await?;
    let response_text = get_outlook_api_text(outlook_messages_url(base_url, max)?, &token).await?;
    parse_outlook_message_list(&response_text)
}

async fn get_message_via_api(page: &Page, id: &str) -> Result<Message> {
    let token = extract_outlook_api_token(page)
        .await?
        .ok_or_else(|| anyhow::anyhow!("Outlook API token not found"))?;
    let base_url = outlook_api_base_url(page).await?;
    let response_text = get_outlook_api_text(outlook_message_url(base_url, id)?, &token).await?;
    parse_outlook_message(&response_text)
}

async fn open_message_by_id(page: &Page, id: &str) -> Result<()> {
    use crate::browser::click_element;

    let selector = crate::browser::message_selector(id);
    click_element(page, &selector, Some(2000)).await
}

async fn read_selected_message(page: &Page) -> Result<Message> {
    let message_str = evaluate_get_message_script(page).await?;
    parse_message(&message_str)
}

async fn extract_message_list(page: &Page, max: u32) -> Result<Vec<Message>> {
    let messages_str = evaluate_message_list_script(page).await?;
    Ok(parse_and_truncate_messages(&messages_str, max))
}

pub async fn list_messages(port: u16, max: u32) -> Result<Vec<Message>> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    navigate_to_inbox(&page).await?;

    if let Ok(messages) = list_messages_via_api(&page, max).await {
        return Ok(messages);
    }

    extract_message_list(&page, max).await
}

pub async fn list_spam(port: u16, max: u32) -> Result<Vec<Message>> {
    use crate::browser::navigate_to_junk;

    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    navigate_to_junk(&page).await?;
    extract_message_list(&page, max).await
}

pub async fn get_message(port: u16, id: &str) -> Result<Message> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;

    if let Ok(message) = get_message_via_api(&page, id).await {
        return Ok(message);
    }

    open_message_by_id(&page, id).await?;
    read_selected_message(&page).await
}

#[cfg(test)]
mod tests {
    use super::{
        parse_and_truncate_messages, parse_message, parse_outlook_message,
        parse_outlook_message_list, render_script_template,
    };

    #[test]
    fn parse_and_truncate_messages_limits_results() {
        let json = r#"[{"id":"1"},{"id":"2"},{"id":"3"}]"#;
        let messages = parse_and_truncate_messages(json, 2);
        assert_eq!(messages.len(), 2);
        assert_eq!(messages[0].id, "1");
        assert_eq!(messages[1].id, "2");
    }

    #[test]
    fn parse_and_truncate_messages_returns_empty_on_invalid_json() {
        let messages = parse_and_truncate_messages("{invalid", 10);
        assert!(messages.is_empty());
    }

    #[test]
    fn parse_message_parses_valid_payload() {
        let json =
            r#"{"id":"abc","subject":"s","from":"f","body":"b","labels":["x"],"isUnread":false}"#;
        let message = parse_message(json).unwrap();
        assert_eq!(message.id, "abc");
        assert_eq!(message.subject.as_deref(), Some("s"));
    }

    #[test]
    fn parse_message_fails_on_invalid_payload() {
        let err = parse_message("{invalid").unwrap_err();
        assert!(err.to_string().contains("Failed to parse message"));
    }

    #[test]
    fn render_script_template_inlines_extract_labels_function() {
        let rendered = render_script_template("__EXTRACT_LABELS__ return 1;");
        assert!(rendered.contains("function extractLabels(el)"));
        assert!(!rendered.contains("__EXTRACT_LABELS__"));
    }

    #[test]
    fn parse_outlook_message_list_maps_api_fields() {
        let json = r#"{
            "@odata.context": "https://outlook.live.com/api/v2.0/$metadata#Me/Messages",
            "value": [{
                "Id": "api-1",
                "Subject": "Hello",
                "From": {
                    "EmailAddress": {
                        "Name": "Sender Name",
                        "Address": "sender@example.com"
                    }
                },
                "BodyPreview": "Preview text",
                "Categories": ["Work", "Receipts"],
                "IsRead": false
            }]
        }"#;

        let messages = parse_outlook_message_list(json).unwrap();

        assert_eq!(messages.len(), 1);
        assert_eq!(messages[0].id, "api-1");
        assert_eq!(messages[0].subject.as_deref(), Some("Hello"));
        assert_eq!(messages[0].from.as_deref(), Some("Sender Name"));
        assert_eq!(messages[0].preview.as_deref(), Some("Preview text"));
        assert_eq!(messages[0].labels, ["Work", "Receipts"]);
        assert!(messages[0].is_unread);
        assert_eq!(messages[0].body, None);
    }

    #[test]
    fn parse_outlook_message_maps_body_and_falls_back_to_address() {
        let json = r#"{
            "Id": "api-2",
            "Subject": "Read me",
            "From": {
                "EmailAddress": {
                    "Name": "",
                    "Address": "sender@example.com"
                }
            },
            "BodyPreview": "Preview",
            "Body": {
                "ContentType": "HTML",
                "Content": "<p>Full body</p>"
            },
            "Categories": [],
            "IsRead": true
        }"#;

        let message = parse_outlook_message(json).unwrap();

        assert_eq!(message.id, "api-2");
        assert_eq!(message.from.as_deref(), Some("sender@example.com"));
        assert_eq!(message.body.as_deref(), Some("<p>Full body</p>"));
        assert!(!message.is_unread);
    }
}
