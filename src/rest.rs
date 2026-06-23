use anyhow::{Context, Result};
use chromiumoxide::Page;
use reqwest::{Response, Url};
use serde_json::Value;

pub const OUTLOOK_API_SELECT_LIST: &str =
    "Id,ConversationId,Subject,From,BodyPreview,IsRead,Categories,ReceivedDateTime";
pub const OUTLOOK_API_SELECT_READ: &str =
    "Id,ConversationId,Subject,From,BodyPreview,Body,IsRead,Categories";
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

pub async fn post_owa_urlpostdata(
    base_url: &str,
    token: &str,
    action: &str,
    body: &Value,
) -> Result<String> {
    let url = owa_service_url(base_url, action)?;
    let encoded_body = encode_owa_body(body)?;
    let response = build_owa_action_client()?
        .post(url)
        .headers(owa_action_headers(base_url, token, action, encoded_body)?)
        .body(Vec::new())
        .send()
        .await
        .context("OWA action request failed")?;
    read_owa_action_response(response).await
}

fn owa_service_url(base_url: &str, action: &str) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/owa/service.svc")?;
    url.query_pairs_mut()
        .append_pair("action", action)
        .append_pair("UA", "0")
        .append_pair("app", "Mail")
        .append_pair("n", "1");
    Ok(url)
}

fn encode_owa_body(body: &Value) -> Result<String> {
    Ok(urlencoding::encode(&serde_json::to_string(body)?).into_owned())
}

fn build_owa_action_client() -> Result<reqwest::Client> {
    reqwest::Client::builder()
        .http1_only()
        .build()
        .context("Failed to build OWA action HTTP client")
}

fn owa_action_headers(
    base_url: &str,
    token: &str,
    action: &str,
    encoded_body: String,
) -> Result<reqwest::header::HeaderMap> {
    use reqwest::header::{HeaderMap, HeaderName, HeaderValue};

    let mut headers = HeaderMap::new();
    headers.insert("Action", HeaderValue::from_str(action)?);
    headers.insert(
        "Authorization",
        HeaderValue::from_str(&outlook_api_auth_header(token))?,
    );
    headers.insert("Accept", HeaderValue::from_static("application/json"));
    headers.insert(
        "Content-Type",
        HeaderValue::from_static("application/json; charset=utf-8"),
    );
    headers.insert("Content-Length", HeaderValue::from_static("0"));
    headers.insert("Origin", HeaderValue::from_str(base_url)?);
    headers.insert(
        "Referer",
        HeaderValue::from_str(&format!("{}/mail/", base_url))?,
    );
    headers.insert("User-Agent", HeaderValue::from_static("Mozilla/5.0"));
    headers.insert(
        "Prefer",
        HeaderValue::from_static(
            "IdType=\"ImmutableId\", exchange.behavior=\"IncludeThirdPartyOnlineMeetingProviders\"",
        ),
    );
    headers.insert("X-OWA-ActionSource", HeaderValue::from_str(action)?);
    headers.insert(
        HeaderName::from_static("x-owa-urlpostdata"),
        HeaderValue::from_str(&encoded_body)?,
    );
    Ok(headers)
}

async fn read_owa_action_response(response: Response) -> Result<String> {
    let status = response.status();
    let response_text = response
        .text()
        .await
        .context("Failed to read OWA action response")?;
    if !status.is_success() {
        anyhow::bail!("OWA action returned {}: {}", status, response_text);
    }
    Ok(response_text)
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
