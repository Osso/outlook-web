use crate::api::Message;
use crate::browser::{connect_or_start_browser, find_outlook_page};
use crate::rest::{
    OUTLOOK_API_SELECT_READ, add_select_query, extract_outlook_api_token, get_outlook_api_text,
    non_empty_string, outlook_api_base_url, outlook_folder_messages_url, outlook_message_url,
    outlook_messages_url,
};
use anyhow::{Context, Result};
use chromiumoxide::Page;
use serde::Deserialize;

#[derive(Debug, Deserialize)]
struct OutlookMessageList {
    value: Vec<OutlookMessage>,
}

#[derive(Debug, Deserialize)]
struct OutlookMessage {
    #[serde(rename = "Id")]
    id: String,
    #[serde(rename = "ConversationId", default)]
    conversation_id: Option<String>,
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

fn outlook_sender_name(recipient: Option<OutlookRecipient>) -> Option<String> {
    let email_address = recipient?.email_address?;
    non_empty_string(email_address.name).or_else(|| non_empty_string(email_address.address))
}

fn outlook_message_to_message(message: OutlookMessage) -> Message {
    Message {
        id: message.id,
        conversation_id: message.conversation_id,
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

#[cfg_attr(coverage_nightly, coverage(off))]
async fn outlook_token(page: &Page) -> Result<String> {
    extract_outlook_api_token(page)
        .await?
        .ok_or_else(|| anyhow::anyhow!("Outlook API token not found"))
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn list_messages_via_api(page: &Page, max: u32) -> Result<Vec<Message>> {
    let token = outlook_token(page).await?;
    let base_url = outlook_api_base_url(page).await?;
    let response_text = get_outlook_api_text(outlook_messages_url(base_url, max)?, &token).await?;
    parse_outlook_message_list(&response_text)
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn list_spam_via_api(page: &Page, max: u32) -> Result<Vec<Message>> {
    let token = outlook_token(page).await?;
    let base_url = outlook_api_base_url(page).await?;
    let url = outlook_folder_messages_url(base_url, "junkemail", max)?;
    let response_text = get_outlook_api_text(url, &token).await?;
    parse_outlook_message_list(&response_text)
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn get_message_via_api(page: &Page, id: &str) -> Result<Message> {
    let token = outlook_token(page).await?;
    let base_url = outlook_api_base_url(page).await?;
    let url = add_select_query(outlook_message_url(base_url, id)?, OUTLOOK_API_SELECT_READ);
    let response_text = get_outlook_api_text(url, &token).await?;
    parse_outlook_message(&response_text)
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn list_messages(port: u16, max: u32) -> Result<Vec<Message>> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    list_messages_via_api(&page, max).await
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn list_spam(port: u16, max: u32) -> Result<Vec<Message>> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    list_spam_via_api(&page, max).await
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn get_message(port: u16, id: &str) -> Result<Message> {
    let browser = connect_or_start_browser(port).await?;
    let page = find_outlook_page(&browser).await?;
    get_message_via_api(&page, id).await
}

#[cfg(test)]
mod tests {
    use super::{parse_outlook_message, parse_outlook_message_list};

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
