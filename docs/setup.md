# Test deployment setup

1. Create a dedicated test Apps Script project and copy `src/byod.gs` and
   `src/appsscript.json` into it.
2. Enable the Admin SDK API in its Google Cloud project. The manifest enables
   the Apps Script advanced `AdminDirectory` service and requests mobile-device,
   spreadsheet, external-request and trigger permissions.
3. Execute as a test administrator with the required mobile management privileges
   and access to the test spreadsheets. This version uses the executing user's
   advanced service authorization, **not** a service-account key.
4. Create the intake and management spreadsheets with the column order in
   [sheet-schema.md](sheet-schema.md). Configure the imports described there;
   this repository does not provision spreadsheets or Google Forms.
5. Create a verified-email intake Form with New/Change/Delete and iOS/Android
   choices. Restrict form/sheet access. The trigger trusts the configured intake
   sheet; its code is not an independent identity provider for submitted emails.
6. Set Script Properties below. Supply only test identities and IDs.
7. Run `installRemoteTrigger` once to install the spreadsheet form-submit trigger.
8. Deploy a dedicated Web App executing as that administrator. Configure an
   external relay according to [relay-contract.md](relay-contract.md). Invite the
   bot to the support/admin channels and grant only the scopes its enabled API
   calls need. Owner lookup can use the Directory sheet; API fallback uses
   `users.lookupByEmail` and requires `users:read.email`.
9. Test a synthetic New request before Change/Delete, then record evidence in
   [verification.md](verification.md).

## Properties

| Property | Meaning |
| --- | --- |
| CUSTOMER_ID | Test Workspace customer ID |
| RELAY_SECRET | Shared secret between the trusted relay and GAS |
| ADMIN_USER_IDS | Comma-separated Slack IDs authorized for operator actions |
| SLACK_BOT_TOKEN | Test Slack bot credential |
| CHANNEL_SUPPORT / CHANNEL_ADMIN | User and operator channel IDs |
| ISO_SHEET_ID / ISO_SHEET_NAME / ISO_SHEET_GID | Intake spreadsheet, tab and link GID |
| INFRA_SHEET_ID / INFRA_SHEET_NAME / INFRA_SHEET_GID | Management spreadsheet, tab and link GID |
| DB_SHEET_NAME | Identity lookup tab in management spreadsheet; default `Directory` |
| GUIDE_SHEET_ID | Spreadsheet containing test installation guides |
| GUIDE_GIDS | JSON mapping of `iOS` and `Android` to guide tab GIDs |
| PIC_LIST | JSON array of demo operator display names; default `["Demo Operator"]` |
| PIC_MAPPING | JSON mapping of operator display names to Slack IDs; default `{}` |
| PIC_COUNTER | Managed round-robin counter; starts at zero |
| ISO_MENTION | Optional legacy group mention |

The default intake and management tab names are `Personal_Mobile` and
`Personal_Mobile Management`. JSON properties must be valid JSON; `PIC_LIST`
must contain at least one operator. Keep credentials outside source/Git.

## Request labels

This portfolio accepts `New`, `New device`, `Change`, `Change device`, `Delete`
and `Delete device` (case-insensitive after trimming). Use exact `iOS`/`Android`
Form labels for consistent guide lookup. Desktop OS submissions are rejected.
These are demo choices, not a claim about any company's request conventions.
