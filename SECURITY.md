# Security boundaries

This repository is a private portfolio snapshot for review. Configuration and
examples use synthetic identities; configure live secrets only in Apps Script
Properties and a separately controlled relay. Restrict script project editors,
sheet editors, bot scopes and administrator privileges to the test workflow.

The relay shared secret authorizes forwarding trusted actor/channel assertions;
it is not a Slack signature. Anyone with the secret can impersonate assertions.
The external relay must authenticate Slack and defend against replay before
dispatch. This repository does not ship that relay implementation.

Form submissions must come from a restricted, verified-email Form and aligned
protected sheets. Do not treat an editable requester-email cell as a verified
identity. User/operator checks protect callbacks, not the form intake boundary.

Callbacks serialize through a script lock. Duplicate caching is temporary and
best-effort; it is not durable delivery or global ordering. Device lookups check
owner email and exact identifiers, but list results are not an atomic snapshot.

Avoid committing keys, tokens, real staff names/emails, device serials, sheet
IDs, channel IDs or internal endpoints. Slack messages and sheet audits can hold
personal device information; set access and retention policies deliberately.
Report issues with sanitized reproductions. Publication/licensing requires
appropriate rights to adapted source; no new license is assigned here.
