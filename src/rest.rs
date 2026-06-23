use anyhow::{Context, Result};
use chromiumoxide::Page;
use reqwest::{Response, Url};

pub const OUTLOOK_API_SELECT_LIST: &str =
    "Id,Subject,From,BodyPreview,IsRead,Categories,ReceivedDateTime";
pub const OUTLOOK_API_SELECT_READ: &str = "Id,Subject,From,BodyPreview,Body,IsRead,Categories";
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

pub fn non_empty_string(value: Option<String>) -> Option<String> {
    value.and_then(|text| {
        let trimmed = text.trim();
        if trimmed.is_empty() { None } else { Some(text) }
    })
}

pub async fn extract_outlook_api_token(page: &Page) -> Result<Option<String>> {
    debug_assert!(EXTRACT_OUTLOOK_API_TOKEN_JS.contains(OUTLOOK_TOKEN_TARGET));
    let result = page.evaluate(EXTRACT_OUTLOOK_API_TOKEN_JS).await?;
    let token = result.into_value::<String>().unwrap_or_default();
    Ok(non_empty_string(Some(token)))
}

pub async fn outlook_api_base_url(page: &Page) -> Result<&'static str> {
    let page_url = page.url().await?.unwrap_or_default();
    if page_url.contains("outlook.live.com") {
        Ok("https://outlook.live.com")
    } else {
        Ok("https://outlook.office.com")
    }
}

pub fn outlook_api_auth_header(token: &str) -> String {
    format!("MSAuth1.0 usertoken=\"{}\", type=\"MSACT\"", token)
}

pub fn outlook_message_url(base_url: &str, id: &str) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/messages/")?;
    url.path_segments_mut()
        .map_err(|_| anyhow::anyhow!("Outlook API base URL cannot be a base"))?
        .push(id);
    Ok(url)
}

pub fn outlook_messages_url(base_url: &str, max: u32) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/messages")?;
    url.query_pairs_mut()
        .append_pair("$top", &max.to_string())
        .append_pair("$select", OUTLOOK_API_SELECT_LIST);
    Ok(url)
}

pub fn add_select_query(mut url: Url, fields: &str) -> Url {
    url.query_pairs_mut().append_pair("$select", fields);
    url
}

pub async fn get_outlook_api_text(url: Url, token: &str) -> Result<String> {
    send_outlook_api_request(reqwest::Client::new().get(url), token)
        .await?
        .text()
        .await
        .context("Failed to read Outlook API response")
}

async fn send_outlook_api_request(
    request: reqwest::RequestBuilder,
    token: &str,
) -> Result<Response> {
    request
        .header("Authorization", outlook_api_auth_header(token))
        .header("Accept", "application/json")
        .header("Prefer", "outlook.body-content-type=\"text\"")
        .send()
        .await
        .context("Outlook API request failed")?
        .error_for_status()
        .context("Outlook API returned an error")
}
