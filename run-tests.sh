#!/usr/bin/env bash
set -euo pipefail

usage() {
    cat <<'USAGE'
Usage:
  ./run-tests.sh unit
  ./run-tests.sh live-read-only
  ./run-tests.sh live-mutations
  ./run-tests.sh live-coverage

Environment:
  OUTLOOK_WEB_LIVE_PORT              Chrome remote debugging port. Default: 9222.
  OUTLOOK_WEB_LIVE_MESSAGE_ID        Disposable inbox message id for live-mutations.
  OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1   Required for live-mutations.
  OUTLOOK_WEB_COVERAGE_DIR           Optional output dir for live-coverage.
USAGE
}

live_port() {
    printf '%s' "${OUTLOOK_WEB_LIVE_PORT:-9222}"
}

require_command() {
    if ! command -v "$1" >/dev/null 2>&1; then
        echo "Missing required command: $1" >&2
        exit 1
    fi
}

unit_tests() {
    cargo test
}

live_read_only_tests() {
    OUTLOOK_WEB_LIVE_PORT="$(live_port)" \
        cargo test --test live_api -- --ignored live_read_only_api_contracts
}

live_mutation_tests() {
    if [[ "${OUTLOOK_WEB_LIVE_RUN_MUTATIONS:-}" != "1" ]]; then
        echo "Set OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1 to run reversible live mutations." >&2
        exit 1
    fi

    if [[ -z "${OUTLOOK_WEB_LIVE_MESSAGE_ID:-}" ]]; then
        echo "Set OUTLOOK_WEB_LIVE_MESSAGE_ID to a disposable inbox message id." >&2
        exit 1
    fi

    OUTLOOK_WEB_LIVE_PORT="$(live_port)" \
    OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1 \
    OUTLOOK_WEB_LIVE_MESSAGE_ID="$OUTLOOK_WEB_LIVE_MESSAGE_ID" \
        cargo test --test live_api -- --ignored live_reversible_message_actions
}

json_first_id() {
    python3 -c '
import json
import sys

messages = json.load(sys.stdin)
if not messages:
    raise SystemExit("No messages returned")
print(messages[0]["id"])
'
}

profile_path() {
    printf '%s/%s-%%p-%%m.profraw' "$PROF_DIR" "$1"
}

run_profiled() {
    local name="$1"
    shift
    LLVM_PROFILE_FILE="$(profile_path "$name")" "$BIN" "$@"
}

capture_profiled() {
    local name="$1"
    shift
    LLVM_PROFILE_FILE="$(profile_path "$name")" "$BIN" "$@"
}

expect_failure_profiled() {
    local name="$1"
    shift
    if run_profiled "$name" "$@"; then
        echo "Expected command to fail: $*" >&2
        exit 1
    fi
}

find_coverage_binary() {
    local path
    path="$(/usr/bin/find "$CARGO_TARGET_DIR" -type f -path '*/debug/outlook-web' -perm -111 | head -n 1)"
    if [[ -z "$path" ]]; then
        echo "Could not find instrumented outlook-web binary under $CARGO_TARGET_DIR" >&2
        exit 1
    fi
    printf '%s' "$path"
}

coverage_test_binaries() {
    /usr/bin/find "$CARGO_TARGET_DIR" -type f -path '*/debug/deps/*' -perm -111
}

coverage_report() {
    local report_args=(
        --ignore-filename-regex='/.cargo/registry|/rustc/|/usr/src/debug/rust'
        --instr-profile="$coverage_root/merged.profdata"
        "$BIN"
    )

    while IFS= read -r test_binary; do
        report_args+=("-object=$test_binary")
    done < <(coverage_test_binaries)

    llvm-cov report "${report_args[@]}"
}

live_coverage() {
    require_command python3
    require_command llvm-profdata
    require_command llvm-cov

    local coverage_root
    coverage_root="${OUTLOOK_WEB_COVERAGE_DIR:-${TMPDIR:-/tmp}/outlook-web-coverage-$(date +%s)-$$}"

    export OUTLOOK_WEB_LIVE_PORT
    OUTLOOK_WEB_LIVE_PORT="$(live_port)"

    export CARGO_TARGET_DIR="$coverage_root/target"
    export RUSTFLAGS="-Cinstrument-coverage"
    export PROF_DIR="$coverage_root/profraw"
    mkdir -p "$PROF_DIR"

    echo "Coverage output: $coverage_root"

    LLVM_PROFILE_FILE="$(profile_path unit)" cargo test
    LLVM_PROFILE_FILE="$(profile_path build)" cargo build

    export BIN
    BIN="$(find_coverage_binary)"

    local message_id
    message_id="$(capture_profiled cli-list-json --json list -n 1 | json_first_id)"

    run_profiled cli-list-text list -n 1
    run_profiled cli-read-json --json read "$message_id"
    run_profiled cli-read-text read "$message_id"
    run_profiled cli-labels-json --json labels
    run_profiled cli-labels-text labels
    run_profiled cli-list-spam-json --json list-spam -n 1
    run_profiled cli-list-spam-text list-spam -n 1
    run_profiled cli-test test
    run_profiled cli-sync-labels sync-labels
    run_profiled cli-inspect inspect
    run_profiled cli-help --help
    XDG_CONFIG_HOME="$coverage_root/config-home" run_profiled cli-config config --port "$OUTLOOK_WEB_LIVE_PORT"

    run_profiled cli-mark-unread mark-unread "$message_id"
    run_profiled cli-mark-read mark-read "$message_id"
    run_profiled cli-label label "$message_id" "Codex Temp Coverage"
    run_profiled cli-unlabel unlabel "$message_id" "Codex Temp Coverage"
    run_profiled cli-clear-labels clear-labels "$message_id"

    expect_failure_profiled cli-unsubscribe-no-link unsubscribe "$message_id"
    expect_failure_profiled cli-archive-invalid archive not-a-real-message-id
    expect_failure_profiled cli-delete-invalid delete not-a-real-message-id
    expect_failure_profiled cli-spam-invalid spam AQQk-invalid-conversation
    expect_failure_profiled cli-clear-labels-invalid clear-labels AQQk-invalid-conversation

    run_profiled cli-spam spam "$message_id"

    local spam_id
    spam_id="$(capture_profiled cli-list-spam-after --json list-spam -n 1 | json_first_id)"
    run_profiled cli-unspam unspam "$spam_id"

    local mutation_id
    mutation_id="$(capture_profiled cli-list-after-unspam --json list -n 1 | json_first_id)"
    OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1 \
    OUTLOOK_WEB_LIVE_MESSAGE_ID="$mutation_id" \
    LLVM_PROFILE_FILE="$(profile_path live-api)" \
        cargo test --test live_api -- --ignored

    llvm-profdata merge -sparse "$PROF_DIR"/*.profraw -o "$coverage_root/merged.profdata"
    coverage_report
}

case "${1:-}" in
    unit)
        unit_tests
        ;;
    live-read-only)
        live_read_only_tests
        ;;
    live-mutations)
        live_mutation_tests
        ;;
    live-coverage)
        live_coverage
        ;;
    -h|--help|help)
        usage
        ;;
    *)
        usage >&2
        exit 1
        ;;
esac
