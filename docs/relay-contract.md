# Trusted relay contract

The external relay must authenticate Slack requests before forwarding anything
to GAS. Use Slack signature validation on the exact raw body plus timestamp
checks, or an authenticated Slack Socket Mode connection. A plain public endpoint
that trusts `user.id` from arbitrary JSON does not meet this requirement.

The relay posts JSON to GAS:

```json
{
  "relay_secret": "REPLACE_LOCALLY",
  "request_id": "stable-demo-event-0001",
  "payload": {
    "type": "block_actions",
    "user": { "id": "U_DEMO_OWNER" },
    "channel": { "id": "C_DEMO_SUPPORT" },
    "message": { "ts": "100.001", "blocks": [] },
    "actions": [{ "action_id": "pd_user_done", "value": "user_done_2" }]
  }
}
```

`request_id` must be 16–128 letters, digits, periods, underscores, colons or
hyphens. Preserve it on delivery retries and issue a new one for each distinct
interaction. Do not use a stable ID for all clicks on the same request.
CacheService duplicate suppression lasts ten minutes and may evict early;
this is not a durable exactly-once guarantee or replay protection.

For `block_actions`, retain authenticated actor/channel identities and message
data. The backend strips `pd_` from allowlisted action IDs. Ordinary button
values are `<action>_<row>`; Android selection is `android_select_<index>_<row>`.

The relay may also translate authenticated modal submissions into:

| Type | Required fields in payload |
| --- | --- |
| save_device_id | row, device_id, user_id, channel |
| save_reject_reason | row, action_id, reason, message_ts, user_id, channel |
| ios_delete_serial_retry | row, new_serial, user_id, channel |

`save_reject_reason.action_id` is `user_cancel`, `infra_error_reject` or
`infra_cant_install`. The relay must derive user/channel from authenticated
interaction context, not an untrusted form field or supplied hidden metadata.
Its modal UI and translation code are outside this repository.

GAS responds with JSON `{status, code, retryable}`; codes are application fields,
not HTTP status overrides. Inspect the body even for HTTP 200. `success` means
the handler returned; some handlers can escalate to manual support rather than
complete a device action. It is not proof that the device is approved/deleted.
`duplicate` means a dispatch was already cached. Validation/auth failures use
400/401/403; missing configuration uses 500; lock contention uses 503 with
`retryable: true`; uncaught service errors use 502 with `retryable: true`.
Use bounded retries and surface persistent failures for operator investigation.

ACK Slack promptly at the relay, queue dispatch there if necessary, and track
delivery outcomes separately. GAS itself is synchronous and this repository
does not include a relay queue, scheduler or DLQ.
