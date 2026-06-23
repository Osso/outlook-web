# outlook-web

[![CI](https://github.com/Osso/outlook-web/actions/workflows/ci.yml/badge.svg)](https://github.com/Osso/outlook-web/actions/workflows/ci.yml)
[![GitHub release](https://img.shields.io/github/v/release/Osso/outlook-web)](https://github.com/Osso/outlook-web/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

CLI for Outlook Web using the logged-in Outlook Web browser session as the
token, cookie, and browser-header source for Outlook REST/OWA API calls.

## Installation

```bash
cargo install --path .
```

## Setup

Launch Chrome/Chromium with remote debugging:
```bash
chromium --remote-debugging-port=9222
```

## Usage

```bash
outlook-web list              # List inbox messages
outlook-web list-spam         # List junk folder
outlook-web read <id>         # Read a specific message
outlook-web archive <id>      # Archive message
outlook-web spam <id>         # Mark as spam
outlook-web label <id> <cat>  # Add category
outlook-web delete <id>       # Delete message
outlook-web test              # Test browser connection
```

## Live API Drift Tests

These tests are ignored by default because they require a logged-in Outlook tab
and call the live Outlook service.

Unit tests:

```bash
./run-tests.sh unit
```

Read-only contract smoke:

```bash
OUTLOOK_WEB_LIVE_PORT=9222 ./run-tests.sh live-read-only
```

Reversible mutation smoke for a disposable inbox message:

```bash
OUTLOOK_WEB_LIVE_PORT=9222 \
OUTLOOK_WEB_LIVE_RUN_MUTATIONS=1 \
OUTLOOK_WEB_LIVE_MESSAGE_ID='<message-id>' \
./run-tests.sh live-mutations
```

Manual live coverage:

```bash
OUTLOOK_WEB_LIVE_PORT=9222 ./run-tests.sh live-coverage
```

The live coverage run merges unit, integration, ignored live API, and
instrumented CLI smoke profiles before reporting project line coverage.

## License

MIT
