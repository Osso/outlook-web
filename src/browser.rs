use anyhow::{Context, Result, anyhow};
use chromiumoxide::browser::Browser;
use futures::StreamExt;
use serde::Deserialize;
use std::process::{Command, Stdio};

#[derive(Debug, Deserialize)]
struct BrowserVersion {
    #[serde(rename = "webSocketDebuggerUrl")]
    ws_url: String,
}

/// Browser executable paths to try in order of preference
const BROWSER_CANDIDATES: &[(&str, &[&str])] = &[
    (
        "Vivaldi",
        &[
            // Linux
            "/usr/bin/vivaldi",
            "/usr/bin/vivaldi-stable",
            "/opt/vivaldi/vivaldi",
            // macOS
            "/Applications/Vivaldi.app/Contents/MacOS/Vivaldi",
        ],
    ),
    (
        "Chromium",
        &[
            // Linux
            "/usr/bin/chromium",
            "/usr/bin/chromium-browser",
            "/snap/bin/chromium",
            // macOS
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
        ],
    ),
    (
        "Chrome",
        &[
            // Linux
            "/usr/bin/google-chrome",
            "/usr/bin/google-chrome-stable",
            "/opt/google/chrome/google-chrome",
            // macOS
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        ],
    ),
];

/// Find the first available browser executable
#[cfg_attr(coverage_nightly, coverage(off))]
fn find_browser() -> Option<(&'static str, &'static str)> {
    for (name, paths) in BROWSER_CANDIDATES {
        for path in *paths {
            if std::path::Path::new(path).exists() {
                return Some((name, path));
            }
        }
    }
    None
}

/// Start a browser with remote debugging enabled
#[cfg_attr(coverage_nightly, coverage(off))]
pub fn start_browser(port: u16) -> Result<()> {
    let (name, path) = find_browser().ok_or_else(|| {
        anyhow!("No supported browser found. Install one of: Vivaldi, Chromium, or Chrome")
    })?;

    eprintln!(
        "Starting {} with remote debugging on port {}...",
        name, port
    );

    Command::new(path)
        .arg(format!("--remote-debugging-port={}", port))
        .arg("https://outlook.office.com/mail/")
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .context(format!("Failed to start {}", name))?;

    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn get_browser_ws_url(port: u16) -> Result<String> {
    let url = format!("http://127.0.0.1:{}/json/version", port);
    let resp: BrowserVersion = reqwest::get(&url)
        .await
        .context(format!("Failed to connect to browser on port {}", port))?
        .json()
        .await?;
    Ok(resp.ws_url)
}

/// Check if a browser process is already running
fn browser_process_name(path: &str) -> Option<String> {
    std::path::Path::new(path)
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
}

#[cfg_attr(coverage_nightly, coverage(off))]
fn is_process_running(process_name: &str) -> bool {
    Command::new("pgrep")
        .arg("-x")
        .arg(process_name)
        .output()
        .map(|output| output.status.success())
        .unwrap_or(false)
}

#[cfg_attr(coverage_nightly, coverage(off))]
fn is_browser_running() -> bool {
    BROWSER_CANDIDATES
        .iter()
        .flat_map(|(_, paths)| paths.iter().copied())
        .filter_map(browser_process_name)
        .any(|process_name| is_process_running(&process_name))
}

/// Try to connect to browser, starting one if needed
#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn connect_or_start_browser(port: u16) -> Result<Browser> {
    // First try to connect to existing browser
    if let Ok(browser) = connect_browser(port).await {
        return Ok(browser);
    }

    // Check if browser is running without remote debugging
    if is_browser_running() {
        return Err(anyhow!(
            "Browser is running but remote debugging is not enabled.\n\
            Please close your browser and run this command again,\n\
            or restart it with: vivaldi --remote-debugging-port={}",
            port
        ));
    }

    // No browser running, start one
    start_browser(port)?;

    // Wait for browser to start and retry connection (60 second timeout)
    for attempt in 1..=120 {
        tokio::time::sleep(tokio::time::Duration::from_millis(500)).await;
        if let Ok(browser) = connect_browser(port).await {
            return Ok(browser);
        }
        if attempt == 120 {
            return Err(anyhow!(
                "Browser started but failed to connect after 60 seconds"
            ));
        }
    }

    unreachable!()
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn connect_browser(port: u16) -> Result<Browser> {
    let ws_url = get_browser_ws_url(port).await?;

    let (mut browser, mut handler) = Browser::connect(&ws_url)
        .await
        .context("Failed to connect to browser via WebSocket")?;

    tokio::spawn(async move { while handler.next().await.is_some() {} });

    // Fetch existing targets (pages that were open before we connected)
    browser.fetch_targets().await?;

    // Give pages a moment to be ready
    tokio::time::sleep(tokio::time::Duration::from_millis(100)).await;

    Ok(browser)
}

#[cfg_attr(coverage_nightly, coverage(off))]
pub async fn find_outlook_page(browser: &Browser) -> Result<chromiumoxide::Page> {
    let pages = browser.pages().await?;
    let timeout = std::time::Duration::from_secs(2);

    for page in pages {
        let url_result = tokio::time::timeout(timeout, page.url()).await;
        if let Ok(Ok(Some(u))) = url_result {
            if u.contains("outlook.office.com")
                || u.contains("outlook.live.com")
                || u.contains("outlook.office365.com")
            {
                return Ok(page);
            }
        }
    }

    Err(anyhow!(
        "No Outlook tab found. Open Outlook in the browser first."
    ))
}

#[cfg(test)]
mod tests {
    use super::browser_process_name;

    #[test]
    fn browser_process_name_extracts_filename() {
        let process_name = browser_process_name("/usr/bin/google-chrome");
        assert_eq!(process_name.as_deref(), Some("google-chrome"));
    }

    #[test]
    fn browser_process_name_returns_none_for_root_path() {
        assert_eq!(browser_process_name("/"), None);
    }
}
