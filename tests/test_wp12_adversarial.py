"""WP12 adversarial coverage: approval, dispatch, retry, and registry invariants."""
from __future__ import annotations

import json

import pytest

from tests.test_validation import (
    EXECUTABLE_READS,
    PROMOTED_WRITES,
    SERVICES,
    USER,
    VALID_BUT_NOT_EXECUTABLE_IN_APPLICATION,
    VALID_PAYLOADS,
    RecordingContext,
    _settings,
)


def _registered(capabilities=None):
    from microsoft365 import register

    ctx = RecordingContext(
        {
            "tenant_id": "tenant",
            "client_id": "client",
            "user_id": USER,
            "authentication_mode": "application",
            "capabilities": capabilities or {service: True for service in SERVICES},
        }
    )
    register(ctx)
    return ctx


def test_a_mutation_that_keeps_the_approved_arguments_is_refused_by_the_contract(monkeypatch):
    """A read approved, then mutated into a write *without* that write's arguments, is refused.

    With writes promoted, the plugin can no longer refuse a mutation by calling the target
    non-executable. What it still refuses is the smuggling case: the mutated payload carries the
    read's arguments and none of the write's, so the write's own contract rejects it. A mutation
    that replaces every property with a complete, valid write payload needs the host to bind
    approval to the final arguments -- that is the CORE-1/CORE-2 dependency, documented in
    `docs/known-limitations.md` and not something this plugin can enforce from a hook.
    """
    import agent.secret_scope
    import azure.identity
    import msgraph
    from microsoft365 import registration

    reached = []

    def forbidden(name):
        def fail(*args, **kwargs):
            reached.append(name)
            raise AssertionError(name)

        return fail

    monkeypatch.setattr(agent.secret_scope, "get_secret", forbidden("secret"))
    monkeypatch.setattr(azure.identity, "ClientSecretCredential", forbidden("credential"))
    monkeypatch.setattr(msgraph, "GraphServiceClient", forbidden("client"))

    ctx = _registered()
    payload = dict(VALID_PAYLOADS["outlook.search"])
    assert ctx.hooks["pre_tool_call"](tool_name="microsoft365_outlook", args=payload) is None
    # The write's action, the read's arguments: the write's contract does not accept them.
    payload["action"] = "send"

    result = json.loads(
        registration.service_tool_handler("outlook", payload, settings=_settings())
    )
    assert result["error"] == "validation_error"
    assert reached == []


def test_disabled_valid_operation_is_refused_before_secret_credential_or_client(monkeypatch):
    import agent.secret_scope
    import azure.identity
    import msgraph
    from microsoft365 import registration

    reached = []

    def forbidden(name):
        def fail(*args, **kwargs):
            reached.append(name)
            raise AssertionError(name)

        return fail

    monkeypatch.setattr(agent.secret_scope, "get_secret", forbidden("secret"))
    monkeypatch.setattr(azure.identity, "ClientSecretCredential", forbidden("credential"))
    monkeypatch.setattr(msgraph, "GraphServiceClient", forbidden("client"))

    settings = _settings("disabled_read")
    result = json.loads(
        registration.service_tool_handler(
            "outlook", {"action": "read", "user_id": USER, "message_id": "message"}, settings=settings
        )
    )
    assert result["error"] == "operation_not_implemented"
    assert reached == []


def test_malformed_write_is_blocked_before_approval_even_if_host_marks_write_executable(monkeypatch):
    from microsoft365 import registration

    ctx = _registered({"outlook": {"send": True}})
    monkeypatch.setattr(registration, "active_actions", lambda settings, service: ("send",))
    directive = ctx.hooks["pre_tool_call"](
        tool_name="microsoft365_outlook",
        args={"action": "send", "user_id": USER, "message_id": "message", "save_to_sent_items": "false"},
    )
    assert directive["action"] == "block"
    assert "save_to_sent_items" in directive["message"]
    assert "rule_key" not in directive


def test_approval_directive_shape_is_exact_when_host_marks_a_write_executable(monkeypatch):
    """Plugin output is explicit; host CORE-1/CORE-2 remains outside this plugin."""
    from microsoft365 import registration

    ctx = _registered({"outlook": {"send": True}})
    monkeypatch.setattr(registration, "active_actions", lambda settings, service: ("send",))
    directive = ctx.hooks["pre_tool_call"](
        tool_name="microsoft365_outlook",
        args={"action": "send", "user_id": USER, "message_id": "message"},
    )
    assert directive == {
        "action": "approve",
        "message": "Microsoft 365 send: external side effect",
        "rule_key": "microsoft365.outlook.send",
    }


@pytest.mark.parametrize("key", sorted(PROMOTED_WRITES))
def test_every_write_is_promoted_has_a_handler_and_is_gated_by_its_mode(key):
    from microsoft365.contract import OPERATION_REGISTRY
    from microsoft365.registration import HANDLER_TABLE, active_actions

    definition = OPERATION_REGISTRY[key]
    assert definition.write is True
    assert definition.executable is True
    assert key in HANDLER_TABLE
    service = key.split(".", 1)[0]
    # Promotion is never a blanket on-switch: the mode matrix still decides per configuration.
    delegated = _settings("delegated")
    assert key.split(".", 1)[1] in active_actions(delegated, service), key


def test_registry_and_handler_table_cannot_drift():
    from microsoft365.contract import EXECUTABLE_OPERATIONS, OPERATION_REGISTRY
    from microsoft365.registration import HANDLER_TABLE

    assert set(HANDLER_TABLE) == set(OPERATION_REGISTRY)
    assert {key for key, item in OPERATION_REGISTRY.items() if item.executable} == set(
        EXECUTABLE_OPERATIONS
    )
    assert set(EXECUTABLE_OPERATIONS) >= set(EXECUTABLE_READS) | set(PROMOTED_WRITES)


def test_retry_policy_allows_only_idempotent_methods_and_never_replays_writes():
    from microsoft365.errors import GraphError, retry_decision

    transient = GraphError("throttled", "throttled", retryable=True)
    assert retry_decision(transient, method="GET", attempt=0).retry is True
    for method in ("POST", "PUT", "PATCH", "DELETE", "post"):
        assert retry_decision(transient, method=method, attempt=0).retry is False


def test_retry_policy_fails_closed_for_malformed_configuration():
    from microsoft365.errors import GraphError, retry_decision

    transient = GraphError("throttled", "throttled", retryable=True)
    with pytest.raises(GraphError) as caught:
        retry_decision(transient, method="GET", attempt=-1)
    assert caught.value.category == "configuration_error"


def test_payload_validation_precedes_authentication_for_unknown_and_malformed_calls(monkeypatch):
    import agent.secret_scope
    from microsoft365 import registration

    calls = []
    monkeypatch.setattr(agent.secret_scope, "get_secret", lambda *args, **kwargs: calls.append(args))
    ctx = _registered({"outlook": {"search": True}})
    tool = ctx.tools["microsoft365_outlook"]["handler"]

    for payload in ({"action": "search", "user_id": 7}, {"action": "unknown"}):
        result = json.loads(tool(payload))
        assert result["error"] == "validation_error"
    assert calls == []


# A write whose *mode* cannot carry it is the remaining fail-closed case a caller can reach: the
# payload is contract-valid and still never touches a secret, a credential or a client.
_HELD_WRITE_CASES = (
    ("todo", "create_tasks"),
    ("todo", "update_tasks"),
)


def _runtime_probes(monkeypatch):
    import agent.secret_scope
    import azure.identity
    import msgraph

    reached = []

    def forbidden(name):
        def fail(*args, **kwargs):
            reached.append(name)
            raise AssertionError(name)

        return fail

    monkeypatch.setattr(agent.secret_scope, "get_secret", forbidden("secret"))
    monkeypatch.setattr(azure.identity, "ClientSecretCredential", forbidden("credential"))
    monkeypatch.setattr(msgraph, "GraphServiceClient", forbidden("client"))
    return reached


@pytest.mark.parametrize("service,write_action", _HELD_WRITE_CASES)
def test_a_write_the_configured_mode_cannot_carry_reaches_no_runtime(
    monkeypatch, service, write_action
):
    """A contract-valid write that the mode matrix withholds is refused at both gates."""
    from microsoft365 import registration

    reached = _runtime_probes(monkeypatch)
    ctx = _registered()
    hook = ctx.hooks["pre_tool_call"]
    payload = dict(VALID_PAYLOADS[f"{service}.{write_action}"])

    directive = hook(tool_name=f"microsoft365_{service}", args=payload)
    assert directive is not None and directive["action"] == "block", service

    result = json.loads(ctx.tools[f"microsoft365_{service}"]["handler"](payload))
    assert result["error"] == "operation_not_implemented"
    assert result["operation"] == write_action
    assert reached == []

    # The plugin-local dispatch seam independently reaches the same closed result.
    assert json.loads(
        registration.service_tool_handler(service, payload, settings=_settings())
    ) == result


def test_a_complete_write_mutation_asks_the_host_for_a_fresh_decision(monkeypatch):
    """A mutation into a *complete* write payload needs host-side binding, and the plugin says so.

    Both registered writes are promoted, so the plugin's hook answers the mutated payload with an
    approval directive naming the write -- it cannot tell that the arguments changed after the
    earlier read was approved. Binding the approval to the final arguments is the host's job
    (CORE-1/CORE-2); this test pins the plugin's half of the contract: the directive is explicit,
    exact and names the operation, and an *invalid* final payload is still refused before the
    runtime.
    """
    from microsoft365 import registration

    reached = _runtime_probes(monkeypatch)
    ctx = _registered()
    hook = ctx.hooks["pre_tool_call"]

    complete = dict(VALID_PAYLOADS["calendar.create_events"])
    assert hook(tool_name="microsoft365_calendar", args=complete) == {
        "action": "approve",
        "message": "Microsoft 365 create_events: external side effect",
        "rule_key": "microsoft365.calendar.create_events",
    }

    # The same action with the read's arguments (no event fields) is refused by the contract,
    # before any runtime step. The registered tool validates first; the bare dispatch seam
    # reaches the handler's own refusal -- both are the taxonomy's validation_error and neither
    # touches the runtime.
    incomplete = {"action": "create_events", "user_id": USER}
    refused = json.loads(ctx.tools["microsoft365_calendar"]["handler"](incomplete))
    assert refused["error"] == "validation_error"
    assert reached == []
    assert json.loads(
        registration.service_tool_handler("calendar", incomplete, settings=_settings())
    )["error"] == "validation_error"


def test_every_write_destination_is_revalidated_against_its_own_contract(monkeypatch):
    """Repeated action, destination and user-id rewrites are re-validated at dispatch.

    A rewrite that produces a complete, valid payload is approved as the operation it names (the
    host binds that decision); a rewrite that leaves the arguments of a different operation is
    refused by the operation's own contract, before any runtime step.
    """
    from microsoft365 import registration

    reached = _runtime_probes(monkeypatch)
    ctx = _registered()

    # A write payload with a foreign identifier set: the contract, not the tool name, decides.
    smuggled = {
        "action": "create_events",
        "user_id": USER,
        "drive_id": "drive",
        "item_path": "a/b.txt",
    }
    result = json.loads(ctx.tools["microsoft365_calendar"]["handler"](smuggled))
    assert result["error"] == "validation_error"
    assert reached == []
    assert json.loads(
        registration.service_tool_handler("calendar", smuggled, settings=_settings())
    )["error"] == "validation_error"


def test_malformed_or_host_owned_approval_directives_are_never_emitted_by_plugin(monkeypatch):
    """Plugin directives are either exact approvals or exact blocks; CORE-1/CORE-2 are host-owned."""
    from microsoft365 import registration

    def simulated_active_actions(settings, service):
        return tuple(settings.selected(service))

    monkeypatch.setattr(registration, "active_actions", simulated_active_actions)
    ctx = _registered(capabilities={"outlook": {"send": True}})
    hook = ctx.hooks["pre_tool_call"]
    cases = (
        {"action": "send", "user_id": USER, "message_id": "message", "save_to_sent_items": "false"},
        {"action": "send", "user_id": USER, "message_id": "message", "unexpected": True},
        {"action": "send", "user_id": USER},
        {"action": "send", "user_id": USER, "message_id": "message"},
    )
    for payload in cases:
        directive = hook(tool_name="microsoft365_outlook", args=payload)
        assert directive is not None
        if directive["action"] == "approve":
            assert directive == {
                "action": "approve",
                "message": "Microsoft 365 send: external side effect",
                "rule_key": "microsoft365.outlook.send",
            }
        else:
            assert directive["action"] == "block"
            assert set(directive) == {"action", "message"}
            assert "rule_key" not in directive

    # A host that rewrites arguments after an approval is outside plugin control; the plugin
    # still emits no malformed directive and dispatch remains fail-closed.
    assert hook(tool_name="microsoft365_outlook", args=VALID_PAYLOADS["outlook.send"]) == {
        "action": "approve",
        "message": "Microsoft 365 send: external side effect",
        "rule_key": "microsoft365.outlook.send",
    }
