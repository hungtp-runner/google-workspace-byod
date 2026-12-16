# Spreadsheet contract

Both intake and management tabs must preserve row identity and A:V column order.
Row 1 is a header; request rows start at 2. Do not sort or delete rows independently:
callbacks identify requests by row number, not a durable external request ID.

| Column | Purpose |
| --- | --- |
| A | Form timestamp |
| B | Manager email |
| C | Requester email |
| D:G | Reserved form fields; preserve these columns |
| H | OS (`iOS` / `Android`) |
| I | OS version |
| J | Device serial |
| K | New / Change / Delete request type |
| L | Reserved form field |
| M | User notes |
| N | Intake status (`Approved` / `Reject`) |
| O | Infra status |
| P | Request sequence count |
| Q | Intake note/rejection reason |
| R | Google device ID (not resource ID) |
| S | Operator/PIC name |
| T | Append-only Infra notes |
| U | User Slack thread timestamp |
| V | Admin Slack message timestamp |

The intended model imports A:N and P:Q from intake to management, while O and
R:V are writable in management. Intake mirrors O and R:T from management.
Provision these formulas manually and verify row alignment before testing.
Imports may lag; this design is not a transactional database.

The management spreadsheet also needs a `Directory` tab (or `DB_SHEET_NAME`):
column A display name, B email, C Slack user ID, header on row 1.
Use synthetic records such as `Demo User`, `owner@example.com`, `U_DEMO_OWNER`.

Infra outcomes include `Done`, `In Progress`, `Reject`, `Cancel`, `Not Found`,
`Can't Install`, `Deleted`. Callbacks reject terminal outcomes. `Not Found`
remains actionable so the user can retry enrollment.
