# Administrative resource boundary

The current product decision is **single-user binding** when `settings.user_id` is configured. For every operation whose registry metadata requires `user_id`, a call carrying a different user is rejected before argument dispatch, secret lookup, credential creation, or Graph client construction. The rejection is deliberately value-free: tenant, client, and user identifiers are never returned by preflight or boundary errors.

This plugin does not infer tenant-wide access from application permissions. Planner operations are the explicit exception to the *user identifier requirement* because their endpoint metadata does not require `user_id`; that does not grant tenant-wide authorization, consent, or execution.

**The Teams one-to-one chat reads are the second exception, and a broader one.** `teams.read_chat_messages` addresses a `chat_id`, which the registry does not tie to the configured `user_id`, so in application mode — with `Chat.Read.All` granted to the app — the operation can read the messages of any chat in the tenant. `teams.list_chats` requires `user_id` and *is* bounded. This is a deliberate scope decision, not an oversight: either keep the Teams capability disabled, run in delegated mode (where the token's own scopes bound what is readable), or accept tenant-wide chat read access. The smoke runbook's evidence rule applies to any such test.

Write operations are executable in the modes their permission record supports, and every write call is approved by the host before dispatch. The user boundary is an authorization check, not an executability switch: it is applied to every operation whose metadata requires `user_id`, whatever mode is configured.

Preflight derives `tenant_id`, `client_id`, and `user_id` requirements from selected operation metadata. Application mode checks the scoped application secret; delegated mode uses Azure Identity device-code OAuth and never reads the application secret. The delegated token cache is OS-protected and unencrypted fallback is refused. Write operations remain subject to the normal approval boundary.
