# Smoke test in an authorised tenant

> **Current state:** the twelve writes are executable in the authentication modes whose
> permission records carry them, and **every write call requires the host's approval before
> dispatch**. This runbook is the procedure for exercising them in an authorised tenant;
> running it does not authorise bypassing dispatch by calling handlers directly, and each write
> step still needs explicit authorisation for that tenant. No write has been executed against a
> tenant to date: promotion was a product decision, not a verification.

This runbook takes the plugin from "verified offline" to "verified for real". It is the only
document that authorises anyone to claim that a permission was granted or that an operation
works against Microsoft Graph -- offline tests, `plugins validate` and `plugins doctor` do not
substitute for this evidence.

Run it in the same Hermes environment that provides `agent.secret_scope`; the plugin resolves
`MICROSOFT365_CLIENT_SECRET` inside the secret scope. The secret never enters the repository,
the chat, or this document.

## Evidence rule

Record **only**: date/time, plugin version (`git rev-parse HEAD`), anonymised tenant (e.g.
`tenant-A`), operation, `status`, error category, and item count.

Never record: token, secret, full e-mail address, subject, body, real file name, `chat_id`,
real `tenant_id`, or `upload_url`. The result envelopes already redact identities and sensitive
URLs by construction -- if one appears in evidence, that is a defect to report, not data to
paste.

## Prerequisites

- a Microsoft 365 tenant with a dedicated test account and no personal data;
- administrative consent for the app-only permissions in
  [`graph-permissions.md`](../references/graph-permissions.md);
- `tenant_id`, `client_id` and `user_id` configured in the plugin namespace;
- `MICROSOFT365_CLIENT_SECRET` available only in the secret scope;
- for the delegated steps: a delegated identity configured and consent granted;
- for step 6: a Bot Framework bot registration and the webhook pointed at the host.

## Required order

The steps are cumulative and each one is a prerequisite of the next. **Stop at the first
failure** and fix the cause before continuing: an authentication failure in step 1 makes
everything after it uninterpretable.

### Step 0 -- configuration, no network

Confirm the plugin is configured before touching Graph:

```text
hermes plugins validate microsoft365
hermes plugins doctor microsoft365 --ci
```

Expected: the capabilities you intend to test appear enabled and the credentials are recognised
as present. A disabled capability must not appear on the model surface.

### Step 1 -- minimal read

The smallest possible read, to prove authentication and consent in isolation:

```text
outlook.search(user_id=<configured-user>, query="", top=1)
```

Expected: `status=succeeded` with at most 1 item.

**Triage:**

| Result | Meaning | Action |
| --- | --- | --- |
| `authentication_required` | credential missing or refused | check the secret scope and `client_id`/`tenant_id` |
| `consent_required` | administrative consent not granted | grant it in the portal and repeat |
| `permission_denied` | consent exists, app role not assigned | assign the app role and repeat |
| `configuration_error` | `user_id` missing for a user-scoped operation | configure `user_id`; the plugin is fail-closed here |
| `throttled` | tenant limit reached | wait; do not raise `top` |
| `transport_error` | network/proxy | confirm egress to `graph.microsoft.com` |

### Step 2 -- reads across the four services

One read per service, to confirm that permissions are per resource and not global:

```text
sharepoint.search(query="*", top=1)
onedrive.search(query="*", drive_id=<drive-id>, top=1)
teams.list_teams(user_id=<configured-user>)
calendar.search(user_id=<configured-user>, top=1)
planner.list_plans()
todo.list_task_lists(user_id=<configured-user>, top=1)
```

Expected: `status=succeeded` for each. An isolated failure means a permission is missing **for
that** resource; it is not evidence that the others are wrong.

### Step 3 -- large transfer, both directions

This is the step most worth exercising, because it is where a `2xx` may not mean what it seems.

1. Upload a small file with the definitive conflict behaviour:

   ```text
   sharepoint.upload_files(
     drive_id=<drive-id>, item_path="smoke/small.bin",
     content_base64=<base64>, content_type="application/octet-stream",
     conflict_behavior="replace"
   )
   ```

   Expected: `status=succeeded`, `result.transfer="simple"` and
   `reconciliation.status="confirmed"`.

2. Upload a file **just above 10 MiB**:

   Expected: `result.transfer="session"` and `reconciliation.status="confirmed"`. The session
   path uses 320 KiB fragments and resumes from `nextExpectedRanges`. The confirmation reads the
   committed item by its id, so a `rename` policy is confirmable as well.

3. Download the same file and compare the size:

   ```text
   sharepoint.download_files(drive_id=<drive-id>, item_path="smoke/big.bin")
   ```

   Expected: `download_range_not_implemented`. Downloads are bounded by the small-file budget
   (2 MiB) because the result carrier buffers and base64-encodes the whole file in memory, and
   there is no bounded host artifact sink yet; refusing a larger file is the current, documented
   behaviour, not a defect. For a file at or under the budget, expect `result.size` to equal the
   declared size and the body to arrive `identity`-encoded (any other `Content-Encoding` is
   refused, so a compressed carrier cannot expand past the budget).

4. Read the reconciliation verdict carefully. It is the part that distinguishes success from
   truth:

   | `reconciliation.status` | Meaning | Action |
   | --- | --- | --- |
   | `confirmed` | every field named in `reconciliation.compared` matches what was asked for | continue |
   | `mismatched` | Graph reported success and the item contradicts it | **incident**; stop and investigate |
   | `unverified` | the write may be fine; the plugin could not confirm it | investigate the read-back |

   `reconciliation.compared` names exactly which fields the verdict covers (for a draft:
   subject, body and the recipient lists; for an event: subject, body, start/end, location,
   the all-day flag and attendee addresses; for an upload: size, identity and, when the read
   reports one, the tag). A `confirmed` that names no field is not a confirmation.

**Transfer status triage:**

| `status` | Meaning |
| --- | --- |
| `upload_session_incomplete` | the session stopped before completing; nothing was reported as success |
| `upload_session_failed` | a fragment was refused or the transfer was abandoned; the session was cancelled |
| `download_size_mismatch` | the assembled total differs from the size declared in the metadata |
| `range_window_mismatch` | the server returned a different window than the one requested -- transfer refused |
| `range_not_content_partial` | the server ignored `Range`; refused instead of accepted as the whole file |
| `download_too_large` | the body exceeded the small-file budget |
| `download_encoding_refused` | the body was compressed; only `identity` is accepted |
| `download_range_not_implemented` | the file is above the small-file budget, which is the current boundary |
| `invalid_conflict_behavior` | `conflict_behavior` outside `replace`/`rename`/`fail` |
| `invalid_chunk_size` | the fragment size is not a 320 KiB multiple within bounds |
| `invalid_upload_url` | the session returned no usable pre-authenticated URL |
| `not_a_file` | the target is a folder or not a file drive item |
| `metadata_without_size` | the item metadata declared no size |

5. Cleanup: remove `smoke/small.bin` and `smoke/big.bin` through the approved operation, and
   confirm by reading that they are no longer visible.

### Step 4 -- reversible write

Writes are enabled; every call requires the host's approval. Before relying on that approval,
confirm the deployed host binds the approval decision to the final arguments
([`hermes-core-approval-fix.md`](../hermes-core-approval-fix.md) describes the recommended
hardening). If the host cannot bind it, treat this step as authorised only after a separate
decision for that deployment.

1. Enable **only** `outlook.create_draft`.
2. Create a draft identifiable by a non-sensitive marker.
3. Confirm `reconciliation.status="confirmed"` and check that `reconciliation.compared` names
   the subject, the body and the recipient list -- the draft was read back and compared.
4. Remove the draft through the approved cleanup operation.
5. Confirm by reading that it is no longer available.
6. Disable the capability again.

**Do not use `outlook.send` in this step.** Sending is irreversible and needs its own campaign,
with a controlled internal recipient, adversarial review and explicit approval.

### Step 5 -- delegated authentication

Only if a delegated identity is configured:

1. enable a single delegated read (e.g. `teams.list_chats`);
2. complete the device-code flow;
3. confirm the token cache is the OS-protected one -- an unencrypted cache is refused by the
   plugin, and that refusal is the correct behaviour;
4. confirm `status=succeeded`;
5. record whether there was a consent prompt and for which account.

Expected: the operation uses delegated scopes derived from the enabled set, not the app-only
scopes. If delegated mode uses an application credential, that is a defect to report.

### Step 6 -- Teams: authenticated inbound and routed reply

The endpoint exists and is tested over a real socket (`microsoft365/teams_webhook.py`, a WSGI
application). What this step adds is what **only** the tenant can prove: the bot registration,
the App ID, the published keys, and the URL the cloud service actually calls.

Mount the application on the host:

```text
from microsoft365.teams_webhook import build_application
app = build_application(
    registry=registry,           # ConversationRegistry
    audience=<bot-app-id>,       # the bot registration's App ID
    keys=<jwks>,                 # public keys; fetching and caching them is the host's job
    on_activity=hand_off_to_session,
    reply=answer,                # deliver_reply(plan_reply_for(...), send=<authorised dispatch>)
)
```

1. Register the external identity against a Hermes session and bind the reply route, on the
   host:

   ```text
   registry.bind(Identity(tenant_id, sender_id, conversation_id), session_id)
   router.bind(Identity(...), ReplyRoute(chat_id=<graph-chat-id>))
   ```

   Note: `chat_id` is a **Graph** identifier, not the Bot Framework `conversation.id`. They are
   identifiers from different systems.

2. Send a Teams message to the bot.
3. Confirm, in the admission decision: `session_bound=true`, `duplicate=false`, and that the
   text reached the bound session. A message longer than the body limit arrives truncated with
   `text_truncated=true`; it is not silently shortened.
4. Confirm the reply went out **in the bound chat** -- and in no other.
5. Resend the same Activity (or force a retry) and confirm the decision reports `duplicate=true`
   and that **no second reply** was sent. Redelivery is **not** an error: the boundary returns a
   decision, not a failure status, and that is deliberate -- Bot Framework retries until it gets
   a success.
6. If the host's `on_activity` callback re-enters the registry (binding, unbinding, marking a
   delivery, or admitting another Activity), confirm it fails with `registry_reentered` instead
   of hanging the request thread.

**Triage:**

| `status` | Meaning | Action |
| --- | --- | --- |
| `invalid_token` | header missing, malformed, or invalid signature | check the bot registration and the webhook URL |
| `token_algorithm_not_allowed` | the token is not RS256 | investigate: this may be a forgery attempt |
| `token_audience_mismatch` | token issued for another bot | confirm the App ID |
| `token_issuer_mismatch` | token did not come from Bot Framework | same |
| `token_expired` | token outside its window | Bot Framework retries; if it persists, check the host clock |
| `token_not_yet_valid` | the token's `nbf` is beyond the accepted skew | check the host clock; the leeway is 300 s |
| `unknown_identity` | sender not bound | bind before expecting delivery; the plugin does not guess a session |
| `no_reply_route` | no route bound | bind the route; the destination never comes from the body |
| `reply_not_deliverable` | lifecycle Activity, or a duplicate | do not answer: it is not a turn |
| `registry_reentered` | the handoff callback re-entered the registry | make the callback idempotent and keep it out of the registry |

## Acceptance criterion

The tenant can be marked as verified only when **all** applicable steps complete, including the
post-write read-back and the cleanup, with the sanitised evidence recorded.

At the end, update [`graph-permissions.md`](../references/graph-permissions.md) marking each
tested permission as verified, and record the date and tested version in `CHANGELOG.md`.

## What this runbook does not prove

Say this alongside the result, so nobody reads more than the evidence supports:

- **It does not prove durability.** Teams correlation and route state are process-local; a
  restart loses bindings, and multiple replicas would need a shared store.
- **It does not prove scale.** Transfers are buffered in memory; the 250 GiB ceiling is Graph's,
  not what one tool call can actually carry (downloads are capped at 2 MiB, uploads stream).
- **It does not prove idempotency under concurrency.** Not every operation verifies an ETag on
  the post-write read, and there is no coordination between instances.
- **It does not cover delegated-only writes in an application-mode tenant.**
  `teams.send_messages`, `teams.send_chat_message`, `todo.create_tasks` and `todo.update_tasks`
  are executable only in delegated mode; an application-mode smoke deliberately does not
  exercise them.
- **It does not prove approval-to-final-arguments binding.** If the host lets a modifier rewrite
  a complete payload after approval, that is the host's responsibility; the plugin re-validates
  the final payload but cannot prove it is the one that was approved.
- **It does not replace a security review.** The secret scan and the offline suite are not a
  threat model.
