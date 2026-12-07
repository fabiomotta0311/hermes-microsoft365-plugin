# Hermes core approval fix

This document describes a **recommended hardening** of the host, not a prerequisite for this
plugin's writes. The writes were promoted by product decision: every call receives an approval
decision from the host before dispatch, the final payload is re-validated against the
operation's contract, and executability is re-evaluated in the configured mode.

What the host still has to guarantee, and what the plugin cannot do on its own: an approval must
remain valid after every middleware has finished modifying the arguments. Otherwise a hook can
approve one payload and the executor receive another -- and a *complete, valid* payload of a
different operation will be dispatched as that operation.

The patch [`hermes-core-approval-final-args.patch`](hermes-core-approval-final-args.patch)
implements that guarantee in the Hermes core:

- it re-evaluates the decision when arguments are modified;
- it does not re-apply modifiers during the re-evaluation;
- it blocks when the final arguments did not receive a valid approval;
- it re-evaluates again when `tool execution middleware` changes the payload;
- it registers an adversarial test for post-approval modification.

## Applying it

The patch belongs in the Hermes Agent checkout, not in this repository:

```bash
git am docs/hermes-core-approval-final-args.patch
```

Then run the Hermes suite and install this plugin in the same environment. The reference commit
in the checkout used to produce the patch is:

```text
97104da814a fix(approval): bind write approval to final tool arguments
```

## Current limit

Applying the patch is not tenant evidence. What is still missing, and is not supplied by any
offline test:

1. administrative consent in the tenant;
2. a remote run authorised by the runbook
   [`tenant-smoke.md`](runbooks/tenant-smoke.md) -- no write has been executed against a tenant
   to date;
3. for `outlook.send` and `teams.send_messages`, which are irreversible, an authorised smoke
   test before any production use.

Recommended rollout: enable the reversible capabilities first (`outlook.create_draft`,
`calendar.create_events`, uploads with `conflict_behavior: fail`), and only then the sending
ones.
