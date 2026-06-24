#![cfg_attr(coverage_nightly, feature(coverage_attribute))]

use anyhow::Result;
use clap::{Parser, Subcommand};
use outlook_web::{api::Client, browser, config};

#[derive(Parser)]
#[command(name = "outlook-web")]
#[command(about = "CLI to access Outlook Web via browser automation")]
struct Cli {
    /// Output as JSON
    #[arg(long, global = true)]
    json: bool,

    /// Chrome debugging port (default: 9222)
    #[arg(long, global = true)]
    port: Option<u16>,

    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// List inbox messages
    List {
        /// Maximum number of messages
        #[arg(short = 'n', long, default_value = "20")]
        max: u32,
    },
    /// List junk/spam folder messages
    ListSpam {
        /// Maximum number of messages
        #[arg(short = 'n', long, default_value = "20")]
        max: u32,
    },
    /// Read a specific message by ID
    Read {
        /// Message ID
        id: String,
    },
    /// Archive a message
    Archive {
        /// Message ID
        id: String,
    },
    /// Delete a message
    Delete {
        /// Message ID
        id: String,
    },
    /// Mark as spam
    Spam {
        /// Message ID
        id: String,
    },
    /// Add label/category to message
    Label {
        /// Message ID
        id: String,
        /// Label to add
        label: String,
    },
    /// Remove label/category from message
    Unlabel {
        /// Message ID
        id: String,
        /// Label to remove
        label: String,
    },
    /// List available labels/categories
    Labels,
    /// Move message from Junk to Inbox
    Unspam {
        /// Message ID
        id: String,
    },
    /// Mark message as read
    MarkRead {
        /// Message ID
        id: String,
    },
    /// Mark message as unread
    MarkUnread {
        /// Message ID
        id: String,
    },
    /// Remove all labels from message
    ClearLabels {
        /// Message ID
        id: String,
    },
    /// Unsubscribe from a mailing list (opens unsubscribe link)
    Unsubscribe {
        /// Message ID
        id: String,
    },
    /// Sync labels: show categories used on messages but not in master list
    SyncLabels,
    /// Test connection to browser
    Test,
    /// Inspect DOM to find selectors
    Inspect,
    /// Configure settings
    Config {
        /// Set default port
        #[arg(long)]
        port: Option<u16>,
    },
}

#[tokio::main]
#[cfg_attr(coverage_nightly, coverage(off))]
async fn main() -> Result<()> {
    let cli = Cli::parse();
    let cfg = config::load_config()?;
    let port = resolve_port(cli.port, cfg.port());
    execute_command(cli.command, port, cli.json).await?;

    Ok(())
}

fn resolve_port(cli_port: Option<u16>, config_port: u16) -> u16 {
    cli_port.unwrap_or(config_port)
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn execute_command(command: Commands, port: u16, json: bool) -> Result<()> {
    match command {
        Commands::Config { port: new_port } => configure(new_port),
        mail_command => execute_mail_command(mail_command, port, json).await,
    }
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn execute_mail_command(command: Commands, port: u16, json: bool) -> Result<()> {
    match command {
        Commands::List { max } => list_messages(port, max, json).await,
        Commands::ListSpam { max } => list_spam_messages(port, max, json).await,
        Commands::Read { id } => read_message(port, &id, json).await,
        Commands::Archive { id } => archive_message(port, &id).await,
        Commands::Delete { id } => delete_message(port, &id).await,
        Commands::Spam { id } => spam_message(port, &id).await,
        Commands::Label { id, label } => label_message(port, &id, &label).await,
        Commands::Unlabel { id, label } => unlabel_message(port, &id, &label).await,
        Commands::Labels => list_labels(port, json).await,
        Commands::Unspam { id } => unspam_message(port, &id).await,
        Commands::MarkRead { id } => mark_read(port, &id).await,
        Commands::MarkUnread { id } => mark_unread(port, &id).await,
        Commands::ClearLabels { id } => clear_labels(port, &id).await,
        Commands::Unsubscribe { id } => unsubscribe_message(port, &id).await,
        Commands::SyncLabels => sync_labels(port).await,
        Commands::Test => test_connection(port).await,
        Commands::Inspect => inspect_dom(port).await,
        Commands::Config { .. } => unreachable!("config command handled in execute_command"),
    }
}

#[cfg_attr(coverage_nightly, coverage(off))]
fn configure(new_port: Option<u16>) -> Result<()> {
    let mut cfg = config::load_config()?;
    if let Some(p) = new_port {
        cfg.port = Some(p);
        config::save_config(&cfg)?;
        println!("Port set to: {}", p);
    } else {
        println!("Current settings:");
        println!("  port: {}", cfg.port());
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn list_messages(port: u16, max: u32, json: bool) -> Result<()> {
    let client = Client::new(port);
    let messages = client.list_messages(max).await?;

    if json {
        println!("{}", serde_json::to_string(&messages)?);
    } else if messages.is_empty() {
        println!("No messages found. Make sure Outlook inbox is visible.");
    } else {
        for msg in &messages {
            let from = msg.from.as_deref().unwrap_or("Unknown");
            let subject = msg.subject.as_deref().unwrap_or("(no subject)");
            let unread = if msg.is_unread { "*" } else { " " };
            let labels = if msg.labels.is_empty() {
                String::new()
            } else {
                format!(" [{}]", msg.labels.join(", "))
            };
            println!("{}{} | {} | {}{}", unread, msg.id, from, subject, labels);
        }
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn list_spam_messages(port: u16, max: u32, json: bool) -> Result<()> {
    let client = Client::new(port);
    let messages = client.list_spam(max).await?;

    if json {
        println!("{}", serde_json::to_string(&messages)?);
    } else if messages.is_empty() {
        println!("No spam messages found.");
    } else {
        for msg in &messages {
            let from = msg.from.as_deref().unwrap_or("Unknown");
            let subject = msg.subject.as_deref().unwrap_or("(no subject)");
            println!("{} | {} | {}", msg.id, from, subject);
        }
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn read_message(port: u16, id: &str, json: bool) -> Result<()> {
    let client = Client::new(port);
    let msg = client.get_message(id).await?;

    if json {
        println!("{}", serde_json::to_string(&msg)?);
    } else {
        println!("From: {}", msg.from.as_deref().unwrap_or("Unknown"));
        println!(
            "Subject: {}",
            msg.subject.as_deref().unwrap_or("(no subject)")
        );
        if !msg.labels.is_empty() {
            println!("Labels: {}", msg.labels.join(", "));
        }
        println!("---");
        println!("{}", msg.body.as_deref().unwrap_or(""));
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn archive_message(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.archive(id).await?;
    println!("Archived: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn delete_message(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.trash(id).await?;
    println!("Deleted: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn spam_message(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.mark_spam(id).await?;
    println!("Marked as spam: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn label_message(port: u16, id: &str, label: &str) -> Result<()> {
    let client = Client::new(port);
    client.add_label(id, label).await?;
    println!("Added label '{}' to: {}", label, id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn unlabel_message(port: u16, id: &str, label: &str) -> Result<()> {
    let client = Client::new(port);
    client.remove_label(id, label).await?;
    println!("Removed label '{}' from: {}", label, id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn list_labels(port: u16, json: bool) -> Result<()> {
    let client = Client::new(port);
    let labels = client.list_labels().await?;
    if json {
        println!("{}", serde_json::to_string(&labels)?);
    } else {
        for label in &labels {
            println!("{}", label);
        }
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn unspam_message(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.unspam(id).await?;
    println!("Moved to inbox: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn mark_read(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.mark_read(id).await?;
    println!("Marked as read: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn mark_unread(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.mark_unread(id).await?;
    println!("Marked as unread: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn clear_labels(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    client.clear_labels(id).await?;
    println!("Cleared labels from: {}", id);
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn unsubscribe_message(port: u16, id: &str) -> Result<()> {
    let client = Client::new(port);
    if let Some(url) = client.get_unsubscribe_url(id).await? {
        println!("Opening unsubscribe link: {}", url);
        open::that(&url)?;
    } else {
        anyhow::bail!("No unsubscribe link found in message");
    }
    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn sync_labels(port: u16) -> Result<()> {
    let client = Client::new(port);
    let known_labels = client.list_labels().await?;
    let known_set: std::collections::HashSet<String> =
        known_labels.into_iter().map(|l| l.to_lowercase()).collect();

    let messages = client.list_messages(100).await?;
    let mut found: std::collections::HashSet<String> = std::collections::HashSet::new();

    for msg in &messages {
        for label in &msg.labels {
            if !known_set.contains(&label.to_lowercase()) {
                found.insert(label.clone());
            }
        }
    }

    if found.is_empty() {
        println!("All categories are in the known list.");
    } else {
        println!("Categories found on messages but not in known list:");
        for label in found {
            println!("  - {}", label);
        }
        println!("\nAdd these to list_labels() in src/api.rs");
    }
    Ok(())
}

fn format_test_page_url<E>(
    url_result: std::result::Result<
        std::result::Result<Option<String>, E>,
        tokio::time::error::Elapsed,
    >,
) -> String {
    match url_result {
        Ok(Ok(Some(url))) => url,
        Ok(Ok(None)) => "(no url)".to_string(),
        Ok(Err(_)) => "(error getting url)".to_string(),
        Err(_) => "(timeout getting url)".to_string(),
    }
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn get_test_page_title(page: &chromiumoxide::Page, timeout: std::time::Duration) -> String {
    tokio::time::timeout(timeout, page.evaluate("document.title"))
        .await
        .ok()
        .and_then(|result| result.ok())
        .and_then(|result| result.into_value::<String>().ok())
        .unwrap_or_else(|| "(no title)".to_string())
}

#[cfg_attr(coverage_nightly, coverage(off))]
fn print_test_page(title: &str, url: &str) {
    let marker = if url.contains("outlook") {
        " <-- Outlook"
    } else {
        ""
    };
    println!("  {} [{}]{}", title, url, marker);
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn print_test_pages(pages: &[chromiumoxide::Page], timeout: std::time::Duration) {
    for page in pages {
        let url_result = tokio::time::timeout(timeout, page.url()).await;
        let url = format_test_page_url(url_result);
        let title = get_test_page_title(page, timeout).await;
        print_test_page(&title, &url);
    }
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn find_outlook_tab_url(
    browser_instance: &chromiumoxide::browser::Browser,
    timeout: std::time::Duration,
) -> Option<String> {
    let page = browser::find_outlook_page(browser_instance).await.ok()?;
    tokio::time::timeout(timeout, page.url())
        .await
        .ok()
        .and_then(|result| result.ok())
        .flatten()
}

#[cfg_attr(coverage_nightly, coverage(off))]
fn print_outlook_tab_status(outlook_url: Option<String>) {
    if let Some(url) = outlook_url {
        println!("\nOutlook tab found: {}", url);
    } else {
        println!("\nNo Outlook tab found. Open Outlook in the browser.");
    }
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn test_connection(port: u16) -> Result<()> {
    let browser_instance = browser::connect_or_start_browser(port).await?;
    let pages = browser_instance.pages().await?;

    println!("Connected to browser successfully!");
    println!("Found {} pages:", pages.len());

    let timeout = std::time::Duration::from_secs(2);
    print_test_pages(&pages, timeout).await;
    let outlook_url = find_outlook_tab_url(&browser_instance, timeout).await;
    print_outlook_tab_status(outlook_url);

    Ok(())
}

#[cfg_attr(coverage_nightly, coverage(off))]
async fn inspect_dom(port: u16) -> Result<()> {
    let info = outlook_web::inspect::inspect_dom(port).await?;
    println!("{}", info);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{format_test_page_url, resolve_port};
    use anyhow::anyhow;

    #[test]
    fn resolve_port_prefers_cli_argument() {
        assert_eq!(resolve_port(Some(9555), 9222), 9555);
    }

    #[test]
    fn resolve_port_falls_back_to_config_value() {
        assert_eq!(resolve_port(None, 9333), 9333);
    }

    #[test]
    fn format_test_page_url_handles_missing_url() {
        let url = format_test_page_url::<()>(Ok(Ok(None)));
        assert_eq!(url, "(no url)");
    }

    #[test]
    fn format_test_page_url_returns_present_url() {
        let url =
            format_test_page_url::<()>(Ok(Ok(Some("https://outlook.live.com/mail/".to_string()))));

        assert_eq!(url, "https://outlook.live.com/mail/");
    }

    #[test]
    fn format_test_page_url_handles_page_error() {
        let url = format_test_page_url(Ok(Err(anyhow!("target closed"))));

        assert_eq!(url, "(error getting url)");
    }

    #[test]
    fn format_test_page_url_handles_timeout() {
        let runtime = tokio::runtime::Builder::new_current_thread()
            .enable_time()
            .build()
            .unwrap();
        let elapsed = runtime.block_on(async {
            tokio::time::timeout(std::time::Duration::from_millis(1), async {
                tokio::time::sleep(std::time::Duration::from_millis(20)).await;
            })
            .await
            .unwrap_err()
        });

        let url = format_test_page_url::<()>(Err(elapsed));
        assert_eq!(url, "(timeout getting url)");
    }
}
