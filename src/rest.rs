use anyhow::{Context, Result};
use chromiumoxide::Page;
use reqwest::{Response, Url};
use serde::Deserialize;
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
const EXTRACT_BROWSER_REQUEST_HEADERS_JS: &str = r#"
    (() => {
        const uaData = navigator.userAgentData || null;
        const brands = uaData?.brands || [];
        const secChUa = brands
            .map((brand) => `"${brand.brand}";v="${brand.version}"`)
            .join(", ");
        return {
            userAgent: navigator.userAgent || "Mozilla/5.0",
            acceptLanguage: (navigator.languages && navigator.languages.length)
                ? navigator.languages.join(",")
                : (navigator.language || "en-US"),
            secChUa: secChUa || null,
            secChUaMobile: uaData ? (uaData.mobile ? "?1" : "?0") : null,
            secChUaPlatform: uaData?.platform ? `"${uaData.platform}"` : null
        };
    })()
"#;

#[derive(Debug, Clone, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct BrowserRequestHeaders {
    pub user_agent: String,
    pub accept_language: String,
    pub cookie: Option<String>,
    pub sec_ch_ua: Option<String>,
    pub sec_ch_ua_mobile: Option<String>,
    pub sec_ch_ua_platform: Option<String>,
}

pub fn non_empty_string(value: Option<String>) -> Option<String> {
    value.and_then(|text| {
        let trimmed = text.trim();
        if trimmed.is_empty() { None } else { Some(text) }
    })
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn extract_outlook_api_token(page: &Page) -> Result<Option<String>> {
    debug_assert!(EXTRACT_OUTLOOK_API_TOKEN_JS.contains(OUTLOOK_TOKEN_TARGET));
    let result = page.evaluate(EXTRACT_OUTLOOK_API_TOKEN_JS).await?;
    let token = result.into_value::<String>().unwrap_or_default();
    Ok(non_empty_string(Some(token)))
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn extract_browser_request_headers(page: &Page) -> Result<BrowserRequestHeaders> {
    let result = page.evaluate(EXTRACT_BROWSER_REQUEST_HEADERS_JS).await?;
    let mut headers = result
        .into_value::<BrowserRequestHeaders>()
        .context("Failed to read browser request headers")?;
    headers.cookie = extract_cookie_header(page).await?;
    Ok(headers)
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn extract_cookie_header(page: &Page) -> Result<Option<String>> {
    let cookies = page
        .get_cookies()
        .await
        .context("Failed to read browser cookies")?;
    let cookie_header = cookies
        .iter()
        .filter(|cookie| !cookie.name.is_empty())
        .map(|cookie| format!("{}={}", cookie.name, cookie.value))
        .collect::<Vec<_>>()
        .join("; ");
    Ok(non_empty_string(Some(cookie_header)))
}

#[cfg_attr(coverage_nightly, coverage(off))]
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
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/messages")?;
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

pub fn outlook_folder_messages_url(base_url: &str, folder_id: &str, max: u32) -> Result<Url> {
    let mut url = Url::parse(base_url)?.join("/api/v2.0/me/mailfolders")?;
    url.path_segments_mut()
        .map_err(|_| anyhow::anyhow!("Outlook API base URL cannot be a base"))?
        .push(folder_id)
        .push("messages");
    url.query_pairs_mut()
        .append_pair("$top", &max.to_string())
        .append_pair("$select", OUTLOOK_API_SELECT_LIST);
    Ok(url)
}

pub fn add_select_query(mut url: Url, fields: &str) -> Url {
    url.query_pairs_mut().append_pair("$select", fields);
    url
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn get_outlook_api_text(url: Url, token: &str) -> Result<String> {
    send_outlook_api_request(reqwest::Client::new().get(url), token)
        .await?
        .text()
        .await
        .context("Failed to read Outlook API response")
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn post_owa_urlpostdata(
    base_url: &str,
    token: &str,
    browser_headers: &BrowserRequestHeaders,
    action: &str,
    body: &Value,
) -> Result<String> {
    let url = owa_service_url(base_url, action)?;
    let encoded_body = encode_owa_body(body)?;
    let response = build_owa_action_client()?
        .post(url)
        .headers(owa_action_headers(
            base_url,
            token,
            browser_headers,
            action,
            encoded_body,
        )?)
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

#[cfg_attr(coverage_nightly, coverage(off))]
fn build_owa_action_client() -> Result<reqwest::Client> {
    reqwest::Client::builder()
        .http1_only()
        .build()
        .context("Failed to build OWA action HTTP client")
}

fn owa_action_headers(
    base_url: &str,
    token: &str,
    browser_headers: &BrowserRequestHeaders,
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
    headers.insert(
        "Accept",
        HeaderValue::from_static("application/json, text/plain, */*"),
    );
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
    insert_browser_like_headers(&mut headers, browser_headers)?;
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

fn insert_browser_like_headers(
    headers: &mut reqwest::header::HeaderMap,
    browser_headers: &BrowserRequestHeaders,
) -> Result<()> {
    use reqwest::header::HeaderValue;

    headers.insert(
        "User-Agent",
        HeaderValue::from_str(&browser_headers.user_agent)?,
    );
    headers.insert(
        "Accept-Language",
        HeaderValue::from_str(&browser_headers.accept_language)?,
    );
    insert_optional_header(headers, "Cookie", &browser_headers.cookie)?;
    headers.insert("Sec-Fetch-Dest", HeaderValue::from_static("empty"));
    headers.insert("Sec-Fetch-Mode", HeaderValue::from_static("cors"));
    headers.insert("Sec-Fetch-Site", HeaderValue::from_static("same-origin"));
    insert_optional_header(headers, "Sec-CH-UA", &browser_headers.sec_ch_ua)?;
    insert_optional_header(
        headers,
        "Sec-CH-UA-Mobile",
        &browser_headers.sec_ch_ua_mobile,
    )?;
    insert_optional_header(
        headers,
        "Sec-CH-UA-Platform",
        &browser_headers.sec_ch_ua_platform,
    )
}

fn insert_optional_header(
    headers: &mut reqwest::header::HeaderMap,
    name: &'static str,
    value: &Option<String>,
) -> Result<()> {
    use reqwest::header::HeaderValue;

    if let Some(value) = value {
        headers.insert(name, HeaderValue::from_str(value)?);
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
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

#[cfg_attr(coverage_nightly, coverage(off))]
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

#[cfg(test)]
mod tests {
    use super::{
        BrowserRequestHeaders, add_select_query, encode_owa_body, non_empty_string,
        outlook_api_auth_header, outlook_folder_messages_url, outlook_message_url,
        outlook_messages_url, owa_action_headers, owa_service_url,
    };
    use serde_json::json;

    #[test]
    fn non_empty_string_trims_before_accepting_value() {
        assert_eq!(
            non_empty_string(Some("value".to_string())),
            Some("value".to_string())
        );
        assert_eq!(non_empty_string(Some("   ".to_string())), None);
        assert_eq!(non_empty_string(None), None);
    }

    #[test]
    fn outlook_api_urls_use_expected_paths_and_query() {
        let message = outlook_message_url("https://outlook.live.com", "message-id").unwrap();
        assert_eq!(
            message.as_str(),
            "https://outlook.live.com/api/v2.0/me/messages/message-id"
        );

        let messages = outlook_messages_url("https://outlook.live.com", 7).unwrap();
        assert_eq!(messages.path(), "/api/v2.0/me/messages");
        assert_eq!(
            messages
                .query_pairs()
                .find(|(key, _)| key == "$top")
                .unwrap()
                .1,
            "7"
        );
        let select = messages
            .query_pairs()
            .find(|(key, _)| key == "$select")
            .unwrap()
            .1;
        assert!(select.starts_with("Id,ConversationId"));

        let folder =
            outlook_folder_messages_url("https://outlook.live.com", "junkemail", 3).unwrap();
        assert_eq!(folder.path(), "/api/v2.0/me/mailfolders/junkemail/messages");
        assert_eq!(
            folder
                .query_pairs()
                .find(|(key, _)| key == "$top")
                .unwrap()
                .1,
            "3"
        );
    }

    #[test]
    fn add_select_query_appends_requested_fields() {
        let url = outlook_message_url("https://outlook.live.com", "message-id").unwrap();
        let selected = add_select_query(url, "Id,Body");

        assert_eq!(
            selected
                .query_pairs()
                .find(|(key, _)| key == "$select")
                .unwrap()
                .1,
            "Id,Body"
        );
    }

    #[test]
    fn owa_service_url_sets_action_parameters() {
        let url = owa_service_url("https://outlook.live.com", "MarkAsJunk").unwrap();

        assert_eq!(url.path(), "/owa/service.svc");
        assert_eq!(
            url.query_pairs()
                .find(|(key, _)| key == "action")
                .unwrap()
                .1,
            "MarkAsJunk"
        );
        assert_eq!(
            url.query_pairs().find(|(key, _)| key == "app").unwrap().1,
            "Mail"
        );
    }

    #[test]
    fn encode_owa_body_url_encodes_json_payload() {
        let encoded = encode_owa_body(&json!({"Body": {"Value": true}})).unwrap();

        assert!(encoded.contains("%22Body%22"));
        assert!(encoded.contains("%22Value%22"));
        assert!(encoded.contains("true"));
    }

    #[test]
    fn outlook_api_auth_header_uses_msauth_scheme() {
        assert_eq!(
            outlook_api_auth_header("token"),
            "MSAuth1.0 usertoken=\"token\", type=\"MSACT\""
        );
    }

    #[test]
    fn owa_action_headers_use_browser_values() {
        let browser_headers = BrowserRequestHeaders {
            user_agent: "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/149.0.0.0 Safari/537.36".to_string(),
            accept_language: "en-US,en".to_string(),
            cookie: Some("MSPAuth=abc; OIDC=def".to_string()),
            sec_ch_ua: Some("\"Chromium\";v=\"149\", \"Not)A;Brand\";v=\"24\"".to_string()),
            sec_ch_ua_mobile: Some("?0".to_string()),
            sec_ch_ua_platform: Some("\"Linux\"".to_string()),
        };

        let headers = owa_action_headers(
            "https://outlook.live.com",
            "token",
            &browser_headers,
            "ApplyConversationAction",
            "%7B%7D".to_string(),
        )
        .unwrap();

        assert_eq!(
            headers["User-Agent"],
            "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/149.0.0.0 Safari/537.36"
        );
        assert_eq!(headers["Accept-Language"], "en-US,en");
        assert_eq!(headers["Accept"], "application/json, text/plain, */*");
        assert_eq!(headers["Cookie"], "MSPAuth=abc; OIDC=def");
        assert_eq!(
            headers["Sec-CH-UA"],
            "\"Chromium\";v=\"149\", \"Not)A;Brand\";v=\"24\""
        );
        assert_eq!(headers["Sec-CH-UA-Mobile"], "?0");
        assert_eq!(headers["Sec-CH-UA-Platform"], "\"Linux\"");
        assert_eq!(headers["Sec-Fetch-Dest"], "empty");
        assert_eq!(headers["Sec-Fetch-Mode"], "cors");
        assert_eq!(headers["Sec-Fetch-Site"], "same-origin");
        assert_eq!(headers["Origin"], "https://outlook.live.com");
        assert_eq!(headers["Referer"], "https://outlook.live.com/mail/");
        assert_eq!(headers["Content-Length"], "0");
        assert_eq!(headers["X-OWA-ActionSource"], "ApplyConversationAction");
    }

    #[test]
    fn owa_action_headers_omit_absent_optional_browser_headers() {
        let browser_headers = BrowserRequestHeaders {
            user_agent: "Mozilla/5.0".to_string(),
            accept_language: "en-US".to_string(),
            cookie: None,
            sec_ch_ua: None,
            sec_ch_ua_mobile: None,
            sec_ch_ua_platform: None,
        };

        let headers = owa_action_headers(
            "https://outlook.live.com",
            "token",
            &browser_headers,
            "GetUserConfiguration",
            "%7B%7D".to_string(),
        )
        .unwrap();

        assert!(!headers.contains_key("Cookie"));
        assert!(!headers.contains_key("Sec-CH-UA"));
        assert_eq!(headers["Action"], "GetUserConfiguration");
    }
}
