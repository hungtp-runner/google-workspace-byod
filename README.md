# Google Workspace BYOD Lifecycle

A Google Apps Script portfolio for personal **iOS and Android** device requests:
registration, replacement, removal and manual support through Google Forms,
Sheets, Slack and the Google Workspace Admin SDK.

This repository contains an isolated, sanitized snapshot with independent Git
history. The working company repository is not modified. Examples use synthetic
identities; operator names, Slack IDs, customer IDs and guide links are supplied
through Script Properties.

## Workflow

```mermaid
flowchart TD
  Form[Trusted Google Form submission] --> Intake[Validate New / Change / Delete]
  Intake --> New[New: enforce one active device policy]
  Intake --> Change[Change: remove registered old device]
  Intake --> Delete[Delete: validate active record and serial]
  New --> Guide[Send enrollment guide]
  Change --> Removed{Old device removed?}
  Removed -->|Yes| Guide
  Removed -->|No| Manual[Infra support / manual confirmation]
  Manual --> Guide
  Guide --> User[User installs work profile and confirms]
  User --> Slack[Slack callback]
  Slack --> Relay[External authenticated relay]
  Relay --> Auth[Check secret, actor, channel and row]
  Auth --> Verify[Lookup owned mobile devices]
  Verify --> IOS[iOS: exact serial approval]
  Verify --> Android[Android: one pending device or user selection]
  Verify --> Manual
  Delete --> Remove[Exact device removal / manual escalation]
  IOS --> Audit[Sheet audit and Slack status]
  Android --> Audit
  Remove --> Audit
```

The snapshot sends enrollment instructions after validation; there is **no ISO
human approval gate**. Some inherited sheet/variable names use `ISO` to refer to
the intake sheet, and its status column records workflow outcomes.

## What the portfolio changes

- Require an authenticated relay envelope before processing a callback.
- Normalize `pd_` action IDs and validate the action's row/value format.
- Check request ownership for user actions, including Android device selection.
  Operator actions require an allowlisted Slack ID and the admin channel.
- Reject missing owners, out-of-range rows and terminal request records.
- Serialize callbacks with the same script lock used by form processing.
  Cache successful dispatches for ten minutes; an uncaught exception is not cached.
- Paginate mobile-device listings and check exact returned owner email rather
  than trusting a search query alone.
- Reject blank and ambiguous device identities; recheck cached Android choices
  against current ownership and pending status before approval.
- Replace environment-specific operator/guide configuration with properties.

## Run tests

Node.js 22+ is sufficient. There are no npm dependencies:

```bash
npm test
```

Tests execute the actual GAS source with mocked Google/Slack/Sheets services and
no live network. CI runs the same suite on push and pull request.

## Layout

```text
src/byod.gs                    GAS workflow and Google/Slack adapters
src/appsscript.json            V8 manifest and AdminDirectory service
tests/byod.test.cjs            Offline regression suite
examples/relay-callback.json   Synthetic relay callback
docs/setup.md                 Properties and test deployment steps
docs/sheet-schema.md          Spreadsheet column contract
docs/relay-contract.md        External relay responsibilities and responses
docs/verification.md          Evidence, gaps and live-test checklist
```

## Setup and boundaries

See [setup](docs/setup.md) and [sheet schema](docs/sheet-schema.md). A test tenant,
Google administrator privileges, sheets, a Slack bot, an installation guide and
an external relay are integration prerequisites. The relay implementation and
Slack modal UI are **not included**. The GAS endpoint accepts authenticated relay
JSON; it must not be configured as the direct Slack Interactivity URL.

Approval uses the Admin SDK mobile-device action; device IDs and resource IDs
have different meanings. See Google's
[MobileDevice reference](https://developers.google.com/workspace/admin/directory/reference/rest/v1/mobiledevices)
and [action reference](https://developers.google.com/workspace/admin/directory/reference/rest/v1/mobiledevices/action).
Enrollment and work-profile installation are performed by the user; the script
does not install a profile or create the personal mobile device itself.

This portfolio snapshot has not been verified against a live Workspace.
[Verification notes](docs/verification.md) distinguish offline coverage from
untested integrations and inherited workflow limitations.

## Author

Tran Phu Hung · [hungtp-runner](https://github.com/hungtp-runner)
