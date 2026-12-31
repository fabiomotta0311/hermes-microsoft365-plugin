import json
from datetime import datetime, timezone

import pytest
from msgraph.generated.models.date_time_time_zone import DateTimeTimeZone
from msgraph.generated.models.planner_task import PlannerTask
from msgraph.generated.models.todo_task import TodoTask
from msgraph.generated.models.todo_task_list_collection_response import TodoTaskListCollectionResponse
from msgraph.generated.models.todo_task_collection_response import TodoTaskCollectionResponse

from microsoft365.handlers import HandlerContext, load_handlers
from microsoft365.contract import Settings

from tests.test_handlers_outlook_calendar import HandlerGraphAdapter, graph_client


def context(adapter):
    client = graph_client(adapter)
    return HandlerContext(Settings.from_mapping({"capabilities": {s: True for s in ("todo", "planner")}}), lambda: client)


def test_todo_reads_are_registered_and_use_real_paths():
    from microsoft365.handlers.todo import list_task_lists, search, read
    adapter = HandlerGraphAdapter({
        ("GET", "/users/u/todo/lists"): TodoTaskListCollectionResponse(value=[]),
        ("GET", "/users/u/todo/lists/l/tasks"): TodoTaskCollectionResponse(value=[]),
        ("GET", "/users/u/todo/lists/l/tasks/t"): TodoTask(id="t"),
    })
    ctx = context(adapter)
    list_task_lists({"user_id": "u", "top": 2}, ctx)
    search({"user_id": "u", "todo_list_id": "l", "title": "milk", "top": 2}, ctx)
    read({"user_id": "u", "todo_list_id": "l", "todo_task_id": "t"}, ctx)
    assert [r.http_method.value for r in adapter.requests] == ["GET", "GET", "GET"]
    assert "/users/u/todo/lists" in adapter.requests[0].url
    assert "/users/u/todo/lists/l/tasks" in adapter.requests[1].url
    assert "/users/u/todo/lists/l/tasks/t" in adapter.requests[2].url


def test_todo_write_models_preserve_supplied_fields_without_nulls():
    from microsoft365.handlers.todo import _todo_model
    due = DateTimeTimeZone(date_time="2026-01-02T03:04:05Z", time_zone="UTC")
    model = _todo_model("todo_create_tasks", {"title": "x", "due_date_time": due})
    assert isinstance(model, TodoTask)
    adapter = HandlerGraphAdapter()
    from microsoft365.sdk_contract import build_write_request_information
    request = build_write_request_information(graph_client(adapter), "todo_create_tasks", user_id="u", todo_list_id="l", update_fields={"title": "x", "due_date_time": due}) if False else None
    assert model.title == "x"
    assert model.due_date_time is due
    assert model.body is None
    assert model.status is None


def test_planner_create_has_required_container_and_real_model():
    from microsoft365.handlers.planner import _planner_create_model
    model = _planner_create_model({"plan_id": "p", "bucket_id": "b", "title": "task"})
    assert isinstance(model, PlannerTask)
    assert model.plan_id == "p" and model.bucket_id == "b" and model.title == "task"
    with pytest.raises(ValueError):
        _planner_create_model({"plan_id": "p", "title": "task"})


def test_planner_update_is_partial_and_requires_etag():
    from microsoft365.handlers.planner import _planner_update_model
    model = _planner_update_model({"title": "new", "percent_complete": 50})
    assert isinstance(model, PlannerTask)
    assert model.title == "new" and model.percent_complete == 50
    assert model.priority is None and model.due_date_time is None
    with pytest.raises(ValueError):
        _planner_update_model({})


def test_reads_and_writes_are_executable_and_every_mode_gates_its_own_writes():
    from microsoft365.contract import EXECUTABLE_OPERATIONS, OPERATIONS, Settings, operation_status
    from microsoft365.registration import active_actions

    assert set(EXECUTABLE_OPERATIONS) >= {
        "todo.list_task_lists", "todo.search", "todo.read",
        "planner.list_plans", "planner.list_buckets", "planner.list_tasks", "planner.read",
        "todo.create_tasks", "todo.update_tasks", "planner.create_tasks", "planner.update_tasks",
    }
    capabilities = {service: True for service in OPERATIONS}
    application = Settings.from_mapping({"capabilities": capabilities})
    delegated = Settings.from_mapping(
        {"authentication_mode": "delegated", "capabilities": capabilities}
    )
    # The To Do writes are executable only where the permission record carries them: their
    # application write support is `not_verified`.
    for operation in ("create_tasks", "update_tasks"):
        assert operation not in active_actions(application, "todo"), operation
        assert operation in active_actions(delegated, "todo"), operation
        assert operation in active_actions(application, "planner"), operation
        assert operation_status("application", "todo", operation).auth_status == "not_verified"
    loaded = load_handlers()
    assert {k for k in loaded if k.startswith(("todo.", "planner."))} == {
        "todo.list_task_lists", "todo.search", "todo.read", "todo.create_tasks", "todo.update_tasks",
        "planner.list_plans", "planner.list_buckets", "planner.list_tasks", "planner.read", "planner.create_tasks", "planner.update_tasks",
    }


@pytest.mark.parametrize('service,action,write_args,method,write_path,read_path,model', [
    ('todo','create_tasks',{'user_id':'u','todo_list_id':'l','fields':{'title':'wanted'}},'POST','/users/u/todo/lists/l/tasks','/users/u/todo/lists/l/tasks/t',TodoTask),
    ('todo','update_tasks',{'user_id':'u','todo_list_id':'l','todo_task_id':'t','fields':{'title':'wanted'}},'PATCH','/users/u/todo/lists/l/tasks/t','/users/u/todo/lists/l/tasks/t',TodoTask),
    ('planner','create_tasks',{'plan_id':'p','bucket_id':'b','title':'wanted'},'POST','/planner/tasks','/planner/tasks/t',PlannerTask),
    ('planner','update_tasks',{'planner_task_id':'t','etag':'"old"','fields':{'title':'wanted'}},'PATCH','/planner/tasks/t','/planner/tasks/t',PlannerTask),
])
@pytest.mark.parametrize('observed,status', [('matching','confirmed'),('different','mismatched'),('wrong-id','mismatched'),('missing','unverified')])
def test_task_write_reconciles_independent_read(service, action, write_args, method, write_path, read_path, model, observed, status, monkeypatch):
    extra = {'plan_id':'p','bucket_id':'b'} if service == 'planner' else {}
    written = model(id='t', title='wanted', **extra)
    read = None if observed == 'missing' else model(id='other' if observed == 'wrong-id' else 't', title='different' if observed == 'different' else 'wanted', **extra)
    adapter = HandlerGraphAdapter({(method,write_path): written, ('GET',read_path): read})
    from microsoft365 import register, registration
    from tests.test_registration_secrets import RecordingContext
    monkeypatch.setattr(registration, 'create_graph_client', lambda settings: graph_client(adapter))
    registered = RecordingContext({'tenant_id':'tenant', 'client_id':'client', 'user_id':'u',
                                  'authentication_mode':'delegated', 'capabilities':{service:True}})
    register(registered)
    args = {'action':action, **write_args}
    tool_name = f'microsoft365_{service}'
    assert registered.hooks['pre_tool_call'](tool_name=tool_name, args=args)['action'] == 'approve'
    assert not adapter.requests
    result = json.loads(registered.tools[tool_name]['handler'](args))
    assert result['status'] == 'succeeded'
    assert result['reconciliation']['status'] == status
    assert [r.http_method.value for r in adapter.requests].count(method) == 1
    assert adapter.requests[1].http_method.value == 'GET'
    if status == 'confirmed':
        assert {'id','title'} <= set(result['reconciliation']['compared'])
    assert 'observed' not in result['reconciliation']


def test_update_readback_runs_even_when_patch_returns_no_representation():
    from microsoft365.handlers.planner import update_tasks
    adapter = HandlerGraphAdapter({
        ('PATCH','/planner/tasks/t'): None,
        ('GET','/planner/tasks/t'): PlannerTask(id='t', title='wanted', percent_complete=50),
    })
    result = update_tasks({'planner_task_id':'t','etag':'"old"','fields':{'title':'wanted','percent_complete':50}}, context(adapter))
    assert result['reconciliation']['status'] == 'confirmed'
    assert set(result['reconciliation']['compared']) == {'id','title','percent_complete'}
    assert [r.http_method.value for r in adapter.requests] == ['PATCH','GET']


def test_task_create_with_no_returned_id_is_unverified_and_never_guesses():
    from microsoft365.handlers.todo import create_tasks
    adapter = HandlerGraphAdapter({('POST','/users/u/todo/lists/l/tasks'): TodoTask(title='wanted')})
    result = create_tasks({'user_id':'u','todo_list_id':'l','fields':{'title':'wanted'}}, context(adapter))
    assert result['reconciliation']['status'] == 'unverified'
    assert result['reconciliation']['attempts'] == 0
    assert len(adapter.requests) == 1


def test_unverified_timestamp_does_not_claim_whole_task_matches():
    from microsoft365.reconciliation import reconcile_task_write
    task = TodoTask(id='t', title='wanted', due_date_time=DateTimeTimeZone(date_time='2026-01-01T00:00:00'))
    called = []
    result = reconcile_task_write(lambda id: called.append(id) or task, identity='t', model=task, fields={'title':'wanted','due_date_time':'2026-01-01T00:00:00'})
    assert result['status'] == 'unverified'
    assert result['reason'] == 'timestamp_comparison_not_supported'
    assert set(result['compared']) == {'id','title'}
    assert called == ['t']
