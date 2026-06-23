use super::OutlookItemIdentity;
use serde_json::Value;

pub(super) fn build_apply_conversation_action_body(action: Value) -> Value {
    serde_json::json!({
        "__type": "ApplyConversationActionJsonRequest:#Exchange",
        "Header": json_request_headers(),
        "Body": {
            "__type": "ApplyConversationActionRequest:#Exchange",
            "ConversationActions": [action],
            "ReturnMovedItemIds": false
        }
    })
}

pub(super) fn build_read_state_action_body(
    conversation_id: &str,
    is_read: bool,
    last_sync_time: &str,
) -> Value {
    let mut action = conversation_action_base(conversation_id, "SetReadState", last_sync_time);
    action["IsRead"] = serde_json::json!(is_read);
    action["SuppressReadReceipts"] = serde_json::json!(true);
    build_apply_conversation_action_body(action)
}

pub(super) fn build_move_action_body(
    conversation_id: &str,
    destination_folder: &str,
    last_sync_time: &str,
) -> Value {
    let mut action = conversation_action_base(conversation_id, "Move", last_sync_time);
    action["DestinationFolderId"] = distinguished_target_folder(destination_folder);
    build_apply_conversation_action_body(action)
}

pub(super) fn build_delete_action_body(conversation_id: &str, last_sync_time: &str) -> Value {
    let mut action = conversation_action_base(conversation_id, "Delete", last_sync_time);
    action["DeleteType"] = serde_json::json!("MoveToDeletedItems");
    build_apply_conversation_action_body(action)
}

pub(super) fn build_mark_as_junk_body(item_id: &str, change_key: &str, is_junk: bool) -> Value {
    serde_json::json!({
        "__type": "MarkAsJunkJsonRequest:#Exchange",
        "Header": json_request_headers(),
        "Body": {
            "__type": "MarkAsJunkRequest:#Exchange",
            "ItemIds": [{
                "__type": "ItemId:#Exchange",
                "Id": item_id,
                "ChangeKey": change_key
            }],
            "IsJunk": is_junk,
            "MoveItem": true,
            "SendCopy": false,
            "JunkMessageHeader": "Outlook junk mail report"
        }
    })
}

pub(super) fn build_update_categories_body(
    item: &OutlookItemIdentity,
    categories: &[String],
) -> Value {
    serde_json::json!({
        "__type": "UpdateItemJsonRequest:#Exchange",
        "Header": json_request_headers(),
        "Body": {
            "__type": "UpdateItemRequest:#Exchange",
            "ConflictResolution": "AlwaysOverwrite",
            "MessageDisposition": "SaveOnly",
            "ItemChanges": [category_item_change(item, categories)]
        }
    })
}

pub(super) fn build_get_user_configuration_body() -> Value {
    serde_json::json!({
        "__type": "GetUserConfigurationJsonRequest:#Exchange",
        "Header": json_request_headers(),
        "Body": {
            "__type": "GetUserConfigurationRequest:#Exchange",
            "UserConfigurationName": {
                "__type": "UserConfigurationNameType:#Exchange",
                "Name": "CategoryList",
                "BaseFolderId": {
                    "__type": "DistinguishedFolderId:#Exchange",
                    "Id": "calendar"
                }
            },
            "UserConfigurationProperties": "All"
        }
    })
}

pub(super) fn add_category(categories: &[String], label: &str) -> Vec<String> {
    let mut updated = categories.to_vec();
    if !updated.iter().any(|category| category == label) {
        updated.push(label.to_string());
    }
    updated
}

pub(super) fn remove_category(categories: &[String], label: &str) -> Vec<String> {
    categories
        .iter()
        .filter(|category| category.as_str() != label)
        .cloned()
        .collect()
}

fn json_request_headers() -> Value {
    serde_json::json!({
        "__type": "JsonRequestHeaders:#Exchange",
        "RequestServerVersion": "V2018_01_08",
        "TimeZoneContext": {
            "__type": "TimeZoneContext:#Exchange",
            "TimeZoneDefinition": {
                "__type": "TimeZoneDefinitionType:#Exchange",
                "Id": "Central Standard Time"
            }
        }
    })
}

fn conversation_action_base(conversation_id: &str, action: &str, last_sync_time: &str) -> Value {
    serde_json::json!({
        "__type": "ConversationAction:#Exchange",
        "Action": action,
        "ConversationId": {
            "__type": "ItemId:#Exchange",
            "Id": conversation_id
        },
        "ConversationLastSyncTime": last_sync_time
    })
}

fn distinguished_target_folder(folder_id: &str) -> Value {
    serde_json::json!({
        "__type": "TargetFolderId:#Exchange",
        "BaseFolderId": {
            "__type": "DistinguishedFolderId:#Exchange",
            "Id": folder_id
        }
    })
}

fn category_item_change(item: &OutlookItemIdentity, categories: &[String]) -> Value {
    serde_json::json!({
        "__type": "ItemChange:#Exchange",
        "ItemId": {
            "__type": "ItemId:#Exchange",
            "Id": item.id,
            "ChangeKey": item.change_key
        },
        "Updates": [{
            "__type": "SetItemField:#Exchange",
            "Path": {
                "__type": "PropertyUri:#Exchange",
                "FieldURI": "Categories"
            },
            "Item": {
                "__type": "Message:#Exchange",
                "Categories": categories
            }
        }]
    })
}
