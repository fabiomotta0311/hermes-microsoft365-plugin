# Hermes Microsoft 365 Plugin

> **Pre-release:** this repository is an offline-verified standalone foundation. It is not a production release and has not been tested against a Microsoft 365 tenant.

One opt-in native Hermes plugin for Outlook, SharePoint, OneDrive, Calendar, Teams Graph, Microsoft To Do, and Planner. It preserves the complete requested operation catalog while exposing only operations that are both compatible with the selected authentication mode and implemented by the current milestone.

![Sanitized architecture](microsoft365/assets/architecture.svg)

## Current release and installation

The `main` branch is the canonical implementation: the former PRO work was integrated
through [PR #34](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/pull/34).
There is no separate PRO edition needed. The current released alpha is
[**v0.1.0a7**](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a7),
published on 2026-12-30 at the immutable release commit
`702a2e8987aceb85d8fd309b7e635f52fcb1775a`.

The community catalog entry currently pins **0.1.0a4**, not this release; the catalog
update is tracked in [#40](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/issues/40).
The a7 manifest declares Hermes `>=0.21.3,<1.2`. The
[release CI](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/actions/runs/52845516098)
passed on Hermes 0.21.3 (Python 3.11–3.13) and Hermes release v1.1.2
(Python 3.14; host package metadata 1.0.6), including native installation and Doctor.
Do not bypass version checks or assume compatibility for host builds that have not been tested.
See [#39](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/issues/39).

Install the exact a7 source, independently of the catalog pin:

```bash
hermes plugins install fabiomotta0311/hermes-microsoft365-plugin/microsoft365 --ref 702a2e8987aceb85d8fd309b7e635f52fcb1775a --no-enable
hermes plugins enable microsoft365
hermes plugins doctor microsoft365 --ci
```

Review dependency consent and requested capabilities before enabling; configure credentials
using Hermes. The command selects the plugin subdirectory and pins the source.
Start with read-only, least-privilege capabilities and the
[tenant smoke runbook](docs/runbooks/tenant-smoke.md) before controlled writes.
No live Microsoft 365 tenant has been verified. The upstream host approval binding remains
an open limitation. The [release page](https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a7)
also contains the wheel, CycloneDX SBOM, and SHA256SUMS.


## Install for development

```bash
python -m pip install -e '.[test]'
hermes plugins validate microsoft365
hermes plugins doctor microsoft365 --ci
```

The plugin is `kind: standalone`; installation does not enable it. See the pinned source installation above for the released implementation.

## Configuration

Non-secret settings live under the plugin's settings namespace:

```yaml
tenant_id: "00000000-0000-0000-0000-000000000000"
client_id: "11111111-1111-1111-1111-111111111111"
user_id: "22222222-2222-2222-2222-222222222222"
authentication_mode: application
capabilities:
  outlook:
    search: true
  teams:
    send_messages: false
```

`MICROSOFT365_CLIENT_SECRET` is declared as a structured `requires_env` secret. It is resolved only at execution or local preflight through `agent.secret_scope`; it is not an ordinary config field and is never captured during registration.

Capability values must be actual YAML booleans. Strings (`"false"`), numbers, unknown services, and unknown operations are configuration errors. A service with no executable selected actions is not registered as a model-facing tool, but every selected operation remains visible in `microsoft365_preflight`.

The manifest declares the union of the default and maximum configured registrations: `microsoft365_preflight` plus the seven service tool names. Runtime registration remains conditional, so disabled services do not receive model-facing schemas. This keeps catalog metadata truthful without exposing disabled operations.

## Product contract

The administrative registry retains all operations:

- Outlook: `search`, `read`, `create_draft`, `send`
- SharePoint: `search`, `read`, `download_files`, `upload_files`
- OneDrive: `search`, `read`, `download_files`, `upload_files`
- Calendar: `search`, `create_events`, `update_events`
- Teams Graph: `list_teams`, `list_channels`, `search_messages`, `send_messages`, `list_chats`, `read_chat_messages`, `send_chat_message`
- Microsoft To Do: `list_task_lists`, `search`, `read`, `create_tasks`, `update_tasks`
- Planner: `list_plans`, `list_buckets`, `list_tasks`, `read`, `create_tasks`, `update_tasks`

The registry records authentication support, implementation state, permissions, and write approval requirements per operation. All twelve writes are executable in the authentication modes whose permission record can carry them -- the Teams sends and the To Do writes are delegated-only -- and every write call is approved by the host before dispatch. Unsupported or not-yet-verified combinations are reported rather than deleted or silently promoted into active schemas.

`calendar.create_events` supports the optional `transaction_id` argument. It is sent as Graph's
`transactionId`, so a caller can make retries of the same create operation deduplicable.

## Verification boundary

The test suite is offline. It uses `msgraph-sdk==1.68.0` generated request builders, generated models, Kiota `RequestInformation`, and a strict transport-boundary adapter. It verifies typed request configurations for representative Outlook, Calendar, To Do, drive, Teams, and Planner collections; real collection response normalization; complete binary base64 preservation; strict capability parsing; schema registration; and scoped secret access.

This does **not** verify tenant authentication, consent, endpoint permissions, throttling, pagination against Graph, or mutation behavior in a remote tenant.

## Known limitations

See [Known limitations](docs/known-limitations.md). In particular:

- delegated authentication uses Azure Identity device-code OAuth with an OS-protected persistent token cache;
- operations without strict executable contracts stay in preflight as `not_implemented` or `not_verified` and are not model-facing;
- writes are enabled, and every write call is approved by the host before dispatch; a host that rewrites a fully valid payload after approval was evaluated must bind that decision to the final arguments itself — the included core patch is the recommended hardening, not a prerequisite;
- the community catalog entry was merged in [Hermes PR #114530](https://github.com/NousResearch/hermes-agent/pull/114530), pinned to 0.1.0a4; catalog admission does not establish that the newer main or tagged release is cataloged, tenant-verified, or production-ready.

## Version

`pyproject.toml` is the single source of truth for the version. `microsoft365/plugin.yaml` must
declare that **exact same string** — already in PEP 440 canonical form (`0.1.0a1`, never the
equivalent-looking `0.1.0-alpha.1`), so the manifest always matches the metadata of the built wheel.

The Hermes host reads the manifest `version` for display only (`plugins list`, install/update
messages) and imposes no spelling requirement, so no legacy form needs preserving.
`tests/test_manifest.py` enforces the agreement against both `pyproject.toml` and, when the
distribution is installed, `importlib.metadata`.

## Development

See [CONTRIBUTING.md](CONTRIBUTING.md). Release evidence and the catalog hand-off boundary are documented in [docs/release.md](docs/release.md). Security issues should follow [SECURITY.md](SECURITY.md).

## License

MIT
