use super::{
    MessageMoveAction, MessageReadStateAction, OutlookItemIdentity, add_category,
    build_delete_action_body, build_get_user_configuration_body, build_mark_as_junk_body,
    build_move_action_body, build_read_state_action_body, build_update_categories_body,
    destination_folder_for_move, id_looks_like_conversation_id, normalize_owa_id,
    parse_apply_conversation_action_response, parse_category_list_response,
    parse_unsubscribe_response, read_state_value, remove_category,
};

#[test]
fn read_state_action_body_sets_conversation_id_and_state() {
    let read_body =
        build_read_state_action_body("conversation-1", true, "2026-06-23T09:13:19.000Z");
    let unread_body =
        build_read_state_action_body("conversation-1", false, "2026-06-23T09:13:19.000Z");

    assert_eq!(
        read_body["Body"]["ConversationActions"][0]["Action"],
        "SetReadState"
    );
    assert_eq!(
        read_body["Body"]["ConversationActions"][0]["ConversationId"]["Id"],
        "conversation-1"
    );
    assert_eq!(read_body["Body"]["ConversationActions"][0]["IsRead"], true);
    assert_eq!(
        unread_body["Body"]["ConversationActions"][0]["IsRead"],
        false
    );
}

#[test]
fn read_state_value_maps_actions_to_boolean_state() {
    assert!(read_state_value(MessageReadStateAction::MarkRead));
    assert!(!read_state_value(MessageReadStateAction::MarkUnread));
}

#[test]
fn move_action_destination_distinguishes_archive_and_delete() {
    assert_eq!(
        destination_folder_for_move(MessageMoveAction::Archive),
        Some("archive")
    );
    assert_eq!(destination_folder_for_move(MessageMoveAction::Delete), None);
}

#[test]
fn move_action_body_sets_archive_destination() {
    let body = build_move_action_body("conversation-1", "archive", "2026-06-23T09:13:19.000Z");
    let action = &body["Body"]["ConversationActions"][0];

    assert_eq!(action["Action"], "Move");
    assert_eq!(action["ConversationId"]["Id"], "conversation-1");
    assert_eq!(
        action["DestinationFolderId"]["BaseFolderId"]["__type"],
        "DistinguishedFolderId:#Exchange"
    );
    assert_eq!(
        action["DestinationFolderId"]["BaseFolderId"]["Id"],
        "archive"
    );
    assert_eq!(
        action["ConversationLastSyncTime"],
        "2026-06-23T09:13:19.000Z"
    );
}

#[test]
fn delete_action_body_moves_to_deleted_items() {
    let body = build_delete_action_body("conversation-1", "2026-06-23T09:13:19.000Z");
    let action = &body["Body"]["ConversationActions"][0];

    assert_eq!(action["Action"], "Delete");
    assert_eq!(action["ConversationId"]["Id"], "conversation-1");
    assert_eq!(action["DeleteType"], "MoveToDeletedItems");
    assert_eq!(
        action["ConversationLastSyncTime"],
        "2026-06-23T09:13:19.000Z"
    );
}

#[test]
fn mark_as_junk_body_sets_item_identity_and_report_flags() {
    let body = build_mark_as_junk_body("item-1", "change-1", true);
    let request = &body["Body"];
    let item = &request["ItemIds"][0];

    assert_eq!(body["__type"], "MarkAsJunkJsonRequest:#Exchange");
    assert_eq!(request["__type"], "MarkAsJunkRequest:#Exchange");
    assert_eq!(item["__type"], "ItemId:#Exchange");
    assert_eq!(item["Id"], "item-1");
    assert_eq!(item["ChangeKey"], "change-1");
    assert_eq!(request["IsJunk"], true);
    assert_eq!(request["MoveItem"], true);
    assert_eq!(request["SendCopy"], false);
    assert_eq!(request["JunkMessageHeader"], "Outlook junk mail report");
}

#[test]
fn mark_as_not_junk_body_keeps_move_item_enabled() {
    let body = build_mark_as_junk_body("item-1", "change-1", false);
    let request = &body["Body"];

    assert_eq!(request["IsJunk"], false);
    assert_eq!(request["MoveItem"], true);
    assert_eq!(request["SendCopy"], false);
}

#[test]
fn update_categories_body_sets_item_categories() {
    let item = OutlookItemIdentity {
        id: "item-1".to_string(),
        change_key: "change-1".to_string(),
        categories: vec!["Existing".to_string()],
    };
    let categories = vec!["Existing".to_string(), "Codex Temp".to_string()];
    let body = build_update_categories_body(&item, &categories);
    let change = &body["Body"]["ItemChanges"][0];
    let update = &change["Updates"][0];

    assert_eq!(body["__type"], "UpdateItemJsonRequest:#Exchange");
    assert_eq!(body["Body"]["MessageDisposition"], "SaveOnly");
    assert_eq!(change["ItemId"]["Id"], "item-1");
    assert_eq!(change["ItemId"]["ChangeKey"], "change-1");
    assert_eq!(update["__type"], "SetItemField:#Exchange");
    assert_eq!(update["Path"]["FieldURI"], "Categories");
    assert_eq!(update["Item"]["Categories"], serde_json::json!(categories));
}

#[test]
fn update_categories_body_allows_empty_categories() {
    let item = OutlookItemIdentity {
        id: "item-1".to_string(),
        change_key: "change-1".to_string(),
        categories: vec!["Existing".to_string()],
    };
    let body = build_update_categories_body(&item, &[]);

    assert_eq!(
        body["Body"]["ItemChanges"][0]["Updates"][0]["Item"]["Categories"],
        serde_json::json!([])
    );
}

#[test]
fn get_user_configuration_body_requests_category_list() {
    let body = build_get_user_configuration_body();
    let request = &body["Body"];
    let configuration = &request["UserConfigurationName"];

    assert_eq!(body["__type"], "GetUserConfigurationJsonRequest:#Exchange");
    assert_eq!(request["__type"], "GetUserConfigurationRequest:#Exchange");
    assert_eq!(configuration["Name"], "CategoryList");
    assert_eq!(configuration["BaseFolderId"]["Id"], "calendar");
    assert_eq!(request["UserConfigurationProperties"], "All");
}

#[test]
fn parse_category_list_response_decodes_xml_names() {
    let xml = r#"<?xml version="1.0" encoding="utf-8"?>
        <categories>
            <category name="Urgent" color="preset0" />
            <category name="Security &amp; Account" color="preset1" />
        </categories>"#;
    let xml_data = base64::Engine::encode(&base64::engine::general_purpose::STANDARD, xml);
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseCode": "NoError",
                    "UserConfiguration": {
                        "XmlData": xml_data
                    }
                }]
            }
        }
    });

    let labels = parse_category_list_response(&response.to_string()).unwrap();

    assert_eq!(labels, ["Urgent", "Security & Account"]);
}

#[test]
fn parse_category_list_response_reports_owa_errors() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseClass": "Error",
                    "ResponseCode": "ErrorAccessDenied"
                }]
            }
        }
    });

    let err = parse_category_list_response(&response.to_string()).unwrap_err();

    assert_eq!(
        err.to_string(),
        "GetUserConfiguration failed: ErrorAccessDenied (Error)"
    );
}

#[test]
fn parse_category_list_response_requires_xml_data() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseCode": "NoError",
                    "UserConfiguration": {}
                }]
            }
        }
    });

    let err = parse_category_list_response(&response.to_string()).unwrap_err();

    assert_eq!(
        err.to_string(),
        "GetUserConfiguration response missing XmlData"
    );
}

#[test]
fn parse_category_list_response_reports_invalid_base64() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseCode": "NoError",
                    "UserConfiguration": {
                        "XmlData": "not base64!"
                    }
                }]
            }
        }
    });

    let err = parse_category_list_response(&response.to_string()).unwrap_err();

    assert!(
        err.to_string()
            .contains("Failed to decode CategoryList XmlData")
    );
}

#[test]
fn parse_unsubscribe_response_prefers_list_unsubscribe_header_url() {
    let response = serde_json::json!({
        "InternetMessageHeaders": [{
            "Name": "List-Unsubscribe",
            "Value": "<mailto:unsubscribe@example.com>, <https://example.com/unsubscribe?id=123>"
        }],
        "Body": {
            "Content": "Visit https://example.com/body-unsubscribe"
        }
    });

    let url = parse_unsubscribe_response(&response.to_string()).unwrap();

    assert_eq!(
        url.as_deref(),
        Some("https://example.com/unsubscribe?id=123")
    );
}

#[test]
fn parse_unsubscribe_response_falls_back_to_body_url() {
    let response = serde_json::json!({
        "InternetMessageHeaders": [],
        "Body": {
            "Content": "You can opt out at https://example.com/optout."
        }
    });

    let url = parse_unsubscribe_response(&response.to_string()).unwrap();

    assert_eq!(url.as_deref(), Some("https://example.com/optout"));
}

#[test]
fn parse_unsubscribe_response_ignores_mailto_only_header() {
    let response = serde_json::json!({
        "InternetMessageHeaders": [{
            "Name": "List-Unsubscribe",
            "Value": "<mailto:unsubscribe@example.com>"
        }],
        "Body": {
            "Content": "Routine message with no opt-out link"
        }
    });

    let url = parse_unsubscribe_response(&response.to_string()).unwrap();

    assert_eq!(url, None);
}

#[test]
fn parse_apply_conversation_action_response_accepts_no_error() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseCode": "NoError"
                }]
            }
        }
    });

    parse_apply_conversation_action_response(&response.to_string()).unwrap();
}

#[test]
fn parse_apply_conversation_action_response_reports_error_code() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{
                    "ResponseCode": "ErrorInvalidId",
                    "ResponseClass": "Error"
                }]
            }
        }
    });

    let err = parse_apply_conversation_action_response(&response.to_string()).unwrap_err();

    assert_eq!(
        err.to_string(),
        "ApplyConversationAction failed: ErrorInvalidId (Error)"
    );
}

#[test]
fn parse_apply_conversation_action_response_uses_unknown_defaults() {
    let response = serde_json::json!({
        "Body": {
            "ResponseMessages": {
                "Items": [{}]
            }
        }
    });

    let err = parse_apply_conversation_action_response(&response.to_string()).unwrap_err();

    assert_eq!(
        err.to_string(),
        "ApplyConversationAction failed: Unknown (Unknown)"
    );
}

#[test]
fn conversation_id_detection_matches_owa_prefix() {
    assert!(id_looks_like_conversation_id("AQQkADAwATYwMA=="));
    assert!(!id_looks_like_conversation_id("message-id"));
}

#[test]
fn add_category_appends_without_duplicates() {
    let categories = vec!["Existing".to_string()];

    assert_eq!(
        add_category(&categories, "Codex Temp"),
        vec!["Existing".to_string(), "Codex Temp".to_string()]
    );
    assert_eq!(add_category(&categories, "Existing"), categories);
}

#[test]
fn remove_category_drops_matching_label() {
    let categories = vec!["Existing".to_string(), "Codex Temp".to_string()];

    assert_eq!(
        remove_category(&categories, "Codex Temp"),
        vec!["Existing".to_string()]
    );
    assert_eq!(remove_category(&categories, "Missing"), categories);
}

#[test]
fn normalize_owa_id_converts_base64url_characters() {
    assert_eq!(normalize_owa_id("AQQk-abc_def=="), "AQQk/abc+def==");
}
