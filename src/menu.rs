use anyhow::Result;
use chromiumoxide::Page;
use chromiumoxide::cdp::browser_protocol::input::{
    DispatchMouseEventParams, DispatchMouseEventType, MouseButton,
};

const MENU_ITEM_TEXT_PLACEHOLDER: &str = "__MENU_ITEM_TEXT__";
const CATEGORY_LABEL_PLACEHOLDER: &str = "__CATEGORY_LABEL__";
const MESSAGE_ID_PLACEHOLDER: &str = "__MESSAGE_ID__";
const CLICK_CATEGORY_LABEL_PLACEHOLDER: &str = "__CLICK_CATEGORY_LABEL__";

const CLICK_MENU_ITEM_JS_TEMPLATE: &str = r#"
    (() => {
        const targetText = __MENU_ITEM_TEXT__;
        const items = document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"]');
        for (const item of items) {
            const itemText = item.textContent?.toLowerCase() || '';
            if (itemText.includes(targetText)) {
                item.click();
                return true;
            }
        }
        return false;
    })()
"#;

const IS_CATEGORY_VISIBLE_JS_TEMPLATE: &str = r#"
    (() => {
        const targetLabel = __CATEGORY_LABEL__;
        const items = document.querySelectorAll('[role="menuitemcheckbox"], [role="menuitem"]');
        for (const item of items) {
            if (item.textContent?.endsWith(targetLabel)) {
                return true;
            }
        }
        return false;
    })()
"#;

const WAIT_FOR_MESSAGE_JS_TEMPLATE: &str = r#"
    (async () => {
        const targetId = __MESSAGE_ID__;
        for (let i = 0; i < 50; i++) {
            const item = document.querySelector(`[data-convid="${targetId}"]`);
            if (item && item.getBoundingClientRect().height > 0) {
                return true;
            }
            await new Promise(r => setTimeout(r, 100));
        }
        return false;
    })()
"#;

const CLICK_CATEGORY_JS_TEMPLATE: &str = r#"
    (() => {
        const targetLabel = __CLICK_CATEGORY_LABEL__;
        const items = document.querySelectorAll('[role="menuitemcheckbox"], [role="menuitem"]');
        for (const item of items) {
            const text = item.textContent?.trim() || '';
            if (!text.endsWith(targetLabel)) {
                continue;
            }

            // Check if already applied (aria-checked="true")
            if (item.getAttribute('aria-checked') === 'true') {
                return 'already_set';
            }

            item.click();
            return 'clicked';
        }
        return 'not_found';
    })()
"#;

fn build_click_menu_item_script(text: &str) -> Result<String> {
    let target_text = serde_json::to_string(&text.to_lowercase())?;
    Ok(CLICK_MENU_ITEM_JS_TEMPLATE.replace(MENU_ITEM_TEXT_PLACEHOLDER, &target_text))
}

fn build_is_category_visible_script(label: &str) -> Result<String> {
    let target_label = serde_json::to_string(label)?;
    Ok(IS_CATEGORY_VISIBLE_JS_TEMPLATE.replace(CATEGORY_LABEL_PLACEHOLDER, &target_label))
}

fn build_wait_for_message_script(id: &str) -> Result<String> {
    let message_id = serde_json::to_string(id)?;
    Ok(WAIT_FOR_MESSAGE_JS_TEMPLATE.replace(MESSAGE_ID_PLACEHOLDER, &message_id))
}

fn build_click_category_script(label: &str) -> Result<String> {
    let category_label = serde_json::to_string(label)?;
    Ok(CLICK_CATEGORY_JS_TEMPLATE.replace(CLICK_CATEGORY_LABEL_PLACEHOLDER, &category_label))
}

async fn evaluate_click_menu_item(page: &Page, text: &str) -> Result<bool> {
    let script = build_click_menu_item_script(text)?;
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<bool>().unwrap_or(false))
}

async fn evaluate_is_category_visible(page: &Page, label: &str) -> Result<bool> {
    let script = build_is_category_visible_script(label)?;
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<bool>().unwrap_or(false))
}

async fn evaluate_wait_for_message(page: &Page, id: &str) -> Result<bool> {
    let script = build_wait_for_message_script(id)?;
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<bool>().unwrap_or(false))
}

async fn evaluate_click_category_status(page: &Page, label: &str) -> Result<String> {
    let script = build_click_category_script(label)?;
    let result = page.evaluate(script).await?;
    Ok(result.into_value::<String>().unwrap_or_default())
}

fn ensure_click_category_status(status: &str, label: &str) -> Result<()> {
    if status == "not_found" {
        anyhow::bail!("Category not found: {}", label);
    }
    Ok(())
}

#[derive(Debug, Clone, Copy)]
enum ContextMenuTarget<'a> {
    Selector(&'a str),
    Coordinates { x: f64, y: f64 },
}

fn should_retry_context_menu_open(attempt: u32, max_attempts: u32) -> bool {
    attempt < max_attempts
}

async fn trigger_context_menu_open(page: &Page, target: ContextMenuTarget<'_>) -> Result<()> {
    match target {
        ContextMenuTarget::Selector(selector) => {
            right_click_element(page, selector, Some(500)).await
        }
        ContextMenuTarget::Coordinates { x, y } => right_click(page, x, y, Some(500)).await,
    }
}

async fn open_context_menu_with_retry(page: &Page, target: ContextMenuTarget<'_>) -> Result<()> {
    const MAX_ATTEMPTS: u32 = 3;

    for attempt in 1..=MAX_ATTEMPTS {
        trigger_context_menu_open(page, target).await?;

        if is_context_menu_open(page).await? {
            return Ok(());
        }

        if should_retry_context_menu_open(attempt, MAX_ATTEMPTS) {
            tokio::time::sleep(tokio::time::Duration::from_millis(300)).await;
        }
    }

    anyhow::bail!("Context menu didn't open after {} attempts", MAX_ATTEMPTS)
}

/// Open context menu on an element with retry logic for slower computers
pub async fn open_context_menu(page: &Page, selector: &str) -> Result<()> {
    open_context_menu_with_retry(page, ContextMenuTarget::Selector(selector)).await
}

/// Open context menu at coordinates with retry logic for slower computers
pub async fn open_context_menu_at(page: &Page, x: f64, y: f64) -> Result<()> {
    open_context_menu_with_retry(page, ContextMenuTarget::Coordinates { x, y }).await
}

/// Right-click on an element by selector
pub async fn right_click_element(page: &Page, selector: &str, sleep_ms: Option<u64>) -> Result<()> {
    let script = format!(
        r#"
        (() => {{
            const item = document.querySelector('{}');
            if (!item) return false;
            const rect = item.getBoundingClientRect();
            return {{ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }};
        }})()
        "#,
        selector
    );

    let result = page.evaluate(script).await?;
    let pos: Option<serde_json::Value> = result.into_value().ok();

    let (x, y) = pos
        .and_then(|p| {
            let x = p.get("x").and_then(|v| v.as_f64())?;
            let y = p.get("y").and_then(|v| v.as_f64())?;
            Some((x, y))
        })
        .ok_or_else(|| anyhow::anyhow!("Element not found: {}", selector))?;

    right_click(page, x, y, sleep_ms).await
}

/// Click on a menu item by text (partial match, case-insensitive)
pub async fn click_menu_item(page: &Page, text: &str, sleep_ms: Option<u64>) -> Result<()> {
    let clicked = evaluate_click_menu_item(page, text).await?;

    if !clicked {
        anyhow::bail!("Menu item not found: {}", text);
    }

    let ms = sleep_ms.unwrap_or(300);
    tokio::time::sleep(tokio::time::Duration::from_millis(ms)).await;

    Ok(())
}

/// Check if the category submenu is open and the specific category is visible
pub async fn is_category_visible(page: &Page, label: &str) -> Result<bool> {
    evaluate_is_category_visible(page, label).await
}

/// Check if a context menu is open (any menu with menuitems)
pub async fn is_context_menu_open(page: &Page) -> Result<bool> {
    let script = r#"
        (() => {
            const menu = document.querySelector('[role="menu"]');
            return menu !== null;
        })()
    "#;

    let result = page.evaluate(script).await?;
    Ok(result.into_value::<bool>().unwrap_or(false))
}

/// Close any open menus by pressing Escape multiple times to ensure clean state
pub async fn close_menus(page: &Page) -> Result<()> {
    // Press Escape twice to close any nested menus (submenu + main menu)
    for _ in 0..2 {
        crate::browser::press_key(page, "Escape", None, None).await?;
        tokio::time::sleep(tokio::time::Duration::from_millis(150)).await;
    }
    // Click somewhere neutral to deselect any focused elements
    page.evaluate("document.body.click()").await?;
    tokio::time::sleep(tokio::time::Duration::from_millis(200)).await;
    Ok(())
}

/// Check if the Categorize button is visible in the context menu
pub async fn is_categorize_button_visible(page: &Page) -> Result<bool> {
    let script = r#"
        (() => {
            const items = document.querySelectorAll('[role="menuitem"]');
            for (const item of items) {
                if (item.textContent?.toLowerCase().includes('categor')) {
                    return true;
                }
            }
            return false;
        })()
    "#;

    let result = page.evaluate(script).await?;
    Ok(result.into_value::<bool>().unwrap_or(false))
}

/// Right-click at the specified coordinates using CDP
pub async fn right_click(page: &Page, x: f64, y: f64, sleep_ms: Option<u64>) -> Result<()> {
    // Move mouse to position
    let move_params = DispatchMouseEventParams::builder()
        .r#type(DispatchMouseEventType::MouseMoved)
        .x(x)
        .y(y)
        .build()
        .unwrap();
    page.execute(move_params).await?;

    // Press right mouse button
    let down_params = DispatchMouseEventParams::builder()
        .r#type(DispatchMouseEventType::MousePressed)
        .x(x)
        .y(y)
        .button(MouseButton::Right)
        .click_count(1)
        .build()
        .unwrap();
    page.execute(down_params).await?;

    // Release right mouse button
    let up_params = DispatchMouseEventParams::builder()
        .r#type(DispatchMouseEventType::MouseReleased)
        .x(x)
        .y(y)
        .button(MouseButton::Right)
        .click_count(1)
        .build()
        .unwrap();
    page.execute(up_params).await?;

    let ms = sleep_ms.unwrap_or(300);
    tokio::time::sleep(tokio::time::Duration::from_millis(ms)).await;

    Ok(())
}

/// Get the center position of a message element
pub async fn get_message_position(page: &Page, id: &str) -> Result<Option<(f64, f64)>> {
    let script = format!(
        r#"
        (() => {{
            const item = document.querySelector('[data-convid="{}"]');
            if (!item) return null;
            const rect = item.getBoundingClientRect();
            return {{ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }};
        }})()
        "#,
        id
    );

    let result = page.evaluate(script).await?;
    let pos: Option<serde_json::Value> = result.into_value().ok();

    Ok(pos.and_then(|p| {
        let x = p.get("x").and_then(|v| v.as_f64())?;
        let y = p.get("y").and_then(|v| v.as_f64())?;
        Some((x, y))
    }))
}

/// Wait for a message element to be visible
pub async fn wait_for_message(page: &Page, id: &str) -> Result<bool> {
    evaluate_wait_for_message(page, id).await
}

/// Extract category names from the Manage Categories dialog
pub async fn extract_categories_from_dialog(page: &Page) -> Result<Vec<String>> {
    let script = r#"
        (() => {
            const categories = [];
            const dialog = document.querySelector('[role="dialog"]');
            if (!dialog) return JSON.stringify([]);

            // Table rows have aria-label with category name
            const rows = dialog.querySelectorAll('tr[aria-label]');
            for (const row of rows) {
                const label = row.getAttribute('aria-label');
                if (label) {
                    categories.push(label);
                }
            }

            return JSON.stringify(categories);
        })()
    "#;

    let result = page.evaluate(script).await?;
    let categories_json = result.into_value::<String>().unwrap_or_default();
    let categories: Vec<String> = serde_json::from_str(&categories_json).unwrap_or_default();
    Ok(categories)
}

/// Extract category names from the submenu (fallback if dialog extraction fails)
pub async fn extract_categories_from_submenu(page: &Page) -> Result<Vec<String>> {
    let script = r#"
        (() => {
            const categories = [];
            const items = document.querySelectorAll('[role="menuitemcheckbox"]');
            for (const item of items) {
                let text = item.textContent?.trim() || '';
                // Remove icon prefix (categories often start with a colored icon)
                const parts = text.split(/[\s\u00A0]/);
                if (parts.length > 1) {
                    text = parts.slice(1).join(' ').trim();
                }
                if (text && text.length > 0 && text.length < 50 &&
                    !text.toLowerCase().includes('clear') &&
                    !text.toLowerCase().includes('all categor')) {
                    categories.push(text);
                }
            }
            return JSON.stringify(categories);
        })()
    "#;

    let result = page.evaluate(script).await?;
    let categories_json = result.into_value::<String>().unwrap_or_default();
    let categories: Vec<String> = serde_json::from_str(&categories_json).unwrap_or_default();
    Ok(categories)
}

/// List all visible menu items (for debugging)
pub async fn list_menu_items(page: &Page) -> Result<Vec<String>> {
    let script = r#"
        (() => {
            const items = [];
            document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"]').forEach(item => {
                const text = item.textContent?.trim();
                if (text) items.push(text);
            });
            return JSON.stringify(items);
        })()
    "#;

    let result = page.evaluate(script).await?;
    let json = result.into_value::<String>().unwrap_or_default();
    Ok(serde_json::from_str(&json).unwrap_or_default())
}

/// Click on "Manage Categories" to open the categories dialog
pub async fn click_manage_categories(page: &Page, sleep_ms: Option<u64>) -> Result<()> {
    click_menu_item(page, "manage categories", sleep_ms).await
}

async fn wait_for_dialog(page: &Page) -> Result<()> {
    let script = r#"document.querySelector('[role="dialog"]') !== null"#;
    for _ in 0..10 {
        let result = page.evaluate(script).await?;
        if result.into_value::<bool>().unwrap_or(false) {
            return Ok(());
        }
        tokio::time::sleep(tokio::time::Duration::from_millis(200)).await;
    }
    anyhow::bail!("New category dialog didn't open")
}

async fn focus_dialog_input(page: &Page) -> Result<()> {
    let script = r#"
        (() => {
            const dialog = document.querySelector('[role="dialog"]');
            if (!dialog) return false;
            const input = dialog.querySelector('input[type="text"]');
            if (!input) return false;
            input.focus();
            input.select();
            return true;
        })()
    "#;
    let result = page.evaluate(script).await?;
    if !result.into_value::<bool>().unwrap_or(false) {
        anyhow::bail!("Could not find category name input");
    }
    Ok(())
}

async fn click_dialog_save(page: &Page) -> Result<()> {
    let script = r#"
        (() => {
            const dialog = document.querySelector('[role="dialog"]');
            if (!dialog) return false;
            const buttons = dialog.querySelectorAll('button');
            for (const btn of buttons) {
                const text = btn.textContent?.toLowerCase() || '';
                if (text.includes('save') || text.includes('create') || text.includes('ok')) {
                    btn.click();
                    return true;
                }
            }
            return false;
        })()
    "#;
    let result = page.evaluate(script).await?;
    if !result.into_value::<bool>().unwrap_or(false) {
        anyhow::bail!("Could not find Save button in category dialog");
    }
    Ok(())
}

pub async fn create_category(page: &Page, name: &str) -> Result<()> {
    click_menu_item(page, "New category", Some(500)).await?;
    wait_for_dialog(page).await?;
    focus_dialog_input(page).await?;

    tokio::time::sleep(tokio::time::Duration::from_millis(100)).await;
    crate::browser::type_text(page, name).await?;
    tokio::time::sleep(tokio::time::Duration::from_millis(200)).await;

    click_dialog_save(page).await?;
    tokio::time::sleep(tokio::time::Duration::from_millis(500)).await;

    Ok(())
}

/// Click on the "Categorize" menu item to open the submenu
pub async fn click_categorize(page: &Page, sleep_ms: Option<u64>) -> Result<()> {
    click_menu_item(page, "categorize", sleep_ms).await
}

/// Click on a specific category in the submenu
/// Assumes the category submenu is already open
pub async fn click_category(page: &Page, label: &str, sleep_ms: Option<u64>) -> Result<()> {
    // Small delay to ensure submenu is fully rendered
    tokio::time::sleep(tokio::time::Duration::from_millis(200)).await;
    let status = evaluate_click_category_status(page, label).await?;
    ensure_click_category_status(&status, label)?;

    let ms = sleep_ms.unwrap_or(300);
    tokio::time::sleep(tokio::time::Duration::from_millis(ms)).await;

    // Close menu after clicking category using close_menus for consistent cleanup
    close_menus(page).await?;

    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{
        build_click_category_script, build_click_menu_item_script,
        build_is_category_visible_script, build_wait_for_message_script,
        ensure_click_category_status, should_retry_context_menu_open,
    };

    #[test]
    fn build_click_menu_item_script_replaces_placeholder() {
        let script = build_click_menu_item_script("Mark As Read").unwrap();
        assert!(script.contains("\"mark as read\""));
        assert!(!script.contains("__MENU_ITEM_TEXT__"));
    }

    #[test]
    fn build_is_category_visible_script_replaces_placeholder() {
        let script = build_is_category_visible_script("Work").unwrap();
        assert!(script.contains("\"Work\""));
        assert!(!script.contains("__CATEGORY_LABEL__"));
    }

    #[test]
    fn build_wait_for_message_script_replaces_placeholder() {
        let script = build_wait_for_message_script("abc-123").unwrap();
        assert!(script.contains("\"abc-123\""));
        assert!(!script.contains("__MESSAGE_ID__"));
    }

    #[test]
    fn build_click_category_script_replaces_placeholder() {
        let script = build_click_category_script("Work").unwrap();
        assert!(script.contains("\"Work\""));
        assert!(!script.contains("__CLICK_CATEGORY_LABEL__"));
    }

    #[test]
    fn ensure_click_category_status_rejects_not_found() {
        let err = ensure_click_category_status("not_found", "Work").unwrap_err();
        assert_eq!(err.to_string(), "Category not found: Work");
    }

    #[test]
    fn should_retry_context_menu_open_only_before_max_attempts() {
        assert!(should_retry_context_menu_open(1, 3));
        assert!(should_retry_context_menu_open(2, 3));
        assert!(!should_retry_context_menu_open(3, 3));
    }
}
