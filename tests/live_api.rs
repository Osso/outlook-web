use anyhow::{Context, Result, anyhow};
use outlook_web::api::{Client, Message};

const TEMP_LABEL: &str = "Codex Temp Live API Drift";

fn live_port() -> u16 {
    std::env::var("OUTLOOK_WEB_LIVE_PORT")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(9222)
}

fn live_client() -> Client {
    Client::new(live_port())
}

fn require_mutation_message_id() -> Result<String> {
    if std::env::var("OUTLOOK_WEB_LIVE_RUN_MUTATIONS").as_deref() != Ok("1") {
        anyhow::bail!("set OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1 to run mutation smoke tests");
    }

    std::env::var("OUTLOOK_WEB_LIVE_MESSAGE_ID")
        .context("set OUTLOOK_WEB_LIVE_MESSAGE_ID to a disposable inbox message id")
}

fn require_message_id(message: &Message) -> Result<&str> {
    if message.id.trim().is_empty() {
        anyhow::bail!("live message id was empty");
    }
    Ok(&message.id)
}

fn require_conversation_id(message: &Message) -> Result<&str> {
    message
        .conversation_id
        .as_deref()
        .filter(|id| !id.trim().is_empty())
        .ok_or_else(|| anyhow!("live message conversation id was missing"))
}

async fn first_inbox_message(client: &Client) -> Result<Message> {
    client
        .list_messages(1)
        .await?
        .into_iter()
        .next()
        .ok_or_else(|| anyhow!("live inbox returned no messages"))
}

async fn find_junk_message_by_conversation(
    client: &Client,
    conversation_id: &str,
) -> Result<Message> {
    client
        .list_spam(10)
        .await?
        .into_iter()
        .find(|message| message.conversation_id.as_deref() == Some(conversation_id))
        .ok_or_else(|| anyhow!("moved message was not visible in junk folder"))
}

async fn restore_original_labels(
    client: &Client,
    message_id: &str,
    original_labels: &[String],
) -> Result<()> {
    client.clear_labels(message_id).await?;
    for label in original_labels {
        client.add_label(message_id, label).await?;
    }
    Ok(())
}

#[tokio::test]
#[ignore = "requires logged-in Outlook browser session"]
async fn live_read_only_api_contracts() -> Result<()> {
    let client = live_client();
    let first = first_inbox_message(&client).await?;
    let message_id = require_message_id(&first)?;

    let message = client.get_message(message_id).await?;
    require_message_id(&message)?;
    require_conversation_id(&message)?;

    let labels = client.list_labels().await?;
    if labels.is_empty() {
        anyhow::bail!("live category list was empty");
    }

    client.list_spam(1).await?;
    client.get_unsubscribe_url(message_id).await?;

    Ok(())
}

#[tokio::test]
#[ignore = "mutates a disposable Outlook message and restores it"]
async fn live_reversible_message_actions() -> Result<()> {
    let client = live_client();
    let message_id = require_mutation_message_id()?;
    let original = client.get_message(&message_id).await?;
    let conversation_id = require_conversation_id(&original)?.to_string();

    verify_read_state_round_trip(&client, &message_id).await?;
    verify_label_round_trip(&client, &message_id, &original.labels).await?;
    verify_spam_round_trip(&client, &message_id, &conversation_id).await
}

async fn verify_read_state_round_trip(client: &Client, message_id: &str) -> Result<()> {
    client.mark_unread(message_id).await?;
    let unread = client.get_message(message_id).await?;
    if !unread.is_unread {
        anyhow::bail!("mark_unread did not update IsRead");
    }

    client.mark_read(message_id).await?;
    let read = client.get_message(message_id).await?;
    if read.is_unread {
        anyhow::bail!("mark_read did not update IsRead");
    }
    Ok(())
}

async fn verify_label_round_trip(
    client: &Client,
    message_id: &str,
    original_labels: &[String],
) -> Result<()> {
    client.add_label(message_id, TEMP_LABEL).await?;
    let labeled = client.get_message(message_id).await?;
    if !labeled.labels.iter().any(|label| label == TEMP_LABEL) {
        anyhow::bail!("label was not applied");
    }

    client.remove_label(message_id, TEMP_LABEL).await?;
    client.clear_labels(message_id).await?;
    let cleared = client.get_message(message_id).await?;
    if !cleared.labels.is_empty() {
        anyhow::bail!("clear_labels left categories behind");
    }
    restore_original_labels(client, message_id, original_labels).await
}

async fn verify_spam_round_trip(
    client: &Client,
    message_id: &str,
    conversation_id: &str,
) -> Result<()> {
    client.mark_spam(message_id).await?;
    let junk_message = find_junk_message_by_conversation(client, conversation_id).await?;
    client.unspam(require_message_id(&junk_message)?).await?;
    Ok(())
}
