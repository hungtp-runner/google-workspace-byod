# Verification and limitations

The portfolio has offline regression tests using the actual GAS source in a Node
VM. Run `npm test`. Tests cover callback authentication and routing, actor/channel
authorization, row validation, terminal rows, cache/lock behavior, paginated
device ownership lookup, ambiguous identities, iOS/Android approval selection,
empty identifiers and rejection of unsupported form inputs. Mocked form-submit
tests also exercise New guide delivery, Change removal success/fallback and
Delete matching/mismatched-serial paths. These are offline workflow tests, not
live integration tests.

The complete New/Change/Delete integrations have **not** been deployed and tested
for this portfolio snapshot. Test predecessors do not establish live evidence
for these changes. Google OAuth, API access, sheet formulas, Slack bot delivery,
relay signatures and enrollment behavior need separate integration testing.

## Before recording live evidence

1. Use a dedicated test Workspace, test bot, empty spreadsheets and synthetic users.
2. New: submit an iOS request, verify guide delivery, install and approve, then
   verify inventory and sheet state. Repeat with Android and multiple candidates.
3. Change: confirm the old owned device is removed before the guide is released;
   exercise manual fallback when removal fails.
4. Delete: verify exact requester/serial/device identity and read back removal.
5. Attempt unauthorized, stale, duplicate and malformed callbacks.
6. Record sanitized outcomes, actual environment and date. Do not include tokens,
   real users, personal serials, device IDs or internal URLs in shared evidence.

## Remaining design limits

- Row-number identity depends on stable, aligned sheets; independent sorting or
  row deletion breaks that assumption.
- Sheets, Script Properties, CacheService, Slack and Google API writes are not
  a distributed transaction. Some inherited handlers catch service failures and
  may leave partial state; a returned callback is not proof of completion.
- Intake request counts are written early. A failure later in form processing
  may require manual recovery; it is not a durable event queue.
- Locks coordinate one script project only. Cache eviction, relay retries and
  manual changes still need reconciliation.
- Owner email data from Google lists may lag. Missing ownership fails closed;
  time-of-check/time-of-use races with external administrators remain possible.
- Callback checks enforce actor/channel and terminal-state boundaries, not a
  complete formal state machine for every intermediate action.
- Direct GAS endpoints do not verify Slack signatures; a correctly implemented
  trusted relay is a required external component.
- This demo has no device wipe action, background polling or automatic renewal.

No production deployment, throughput, uptime, cost-saving metric or full security
assessment is claimed.
