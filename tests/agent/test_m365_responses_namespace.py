"""Loopback M365-only Responses namespace contract (no provider sends)."""
import json
from types import SimpleNamespace

import pytest

from agent.transports.codex import ResponsesApiTransport

MODEL = "m365-copilot-gpt62-sol-reasoning"
BASE = "http://127.0.0.1:8014/v1"
MCP = "mcp__alpha__lookup"
OTHER = "mcp__beta__lookup"


def tool(name):
    parameters = {"type": "object", "properties": {}, "additionalProperties": False}
    if name == "tool_search":
        parameters = {"type": "object", "properties": {"queries": {"type": "array", "items": {"type": "string"}}},
                      "required": ["queries"], "additionalProperties": False}
    return {"type": "function", "function": {"name": name, "description": name, "parameters": parameters}}


def request(transport, tools, messages=None, *, enabled=True, base=BASE, committed=None, deferred=None):
    kwargs = transport.build_kwargs(
        MODEL, messages or [{"role": "user", "content": "Read a record"}],
        tools, base_url=base, m365_committed_searches=committed, m365_deferred_names=deferred,
        request_overrides={"extra_body": {"m365_responses_namespace": enabled}},
    )
    return transport.preflight_kwargs(kwargs, allow_stream=True)


def returned(name, namespace=None, *, call_id="call_plan_one", kind="function_call"):
    item = SimpleNamespace(type=kind, name=name, namespace=namespace, call_id=call_id,
                           id="fc_one", arguments="{}", status="completed")
    return SimpleNamespace(status="completed", output=[item], output_text="")


def test_namespace_eager_exact_names_and_replay():
    transport = ResponsesApiTransport()
    wire = request(transport, [tool(MCP), tool(OTHER)])
    groups = {t["name"]: t["tools"] for t in wire["tools"]}
    assert set(groups) == {"mcp__alpha", "mcp__beta"}
    assert all(len(members) == 1 and members[0]["name"] == "lookup" for members in groups.values())
    assert wire["parallel_tool_calls"] is False
    assert "m365_responses_namespace" not in wire.get("extra_body", {})
    normalized = transport.normalize_response(returned("lookup", "mcp__alpha"))
    assert normalized.tool_calls[0].name == MCP
    assert normalized.tool_calls[0].id == "call_plan_one"
    with pytest.raises(ValueError, match="namespace"):
        transport.normalize_response(returned("lookup", "unoffered"))
    with pytest.raises(ValueError, match="offered"):
        transport.normalize_response(returned("lookup"))
    history = [{"role": "user", "content": "Read"}, {"role": "assistant", "tool_calls": [
        {"id": "call_plan_one", "type": "function", "function": {"name": MCP, "arguments": "{}"}}
    ]}, {"role": "tool", "tool_call_id": "call_plan_one", "content": "receipt"}]
    replay = request(transport, [tool(MCP), tool(OTHER)], history)
    assert replay["input"][1]["namespace"] == "mcp__alpha"
    assert replay["input"][1]["name"] == "lookup"
    assert replay["input"][1]["call_id"] == replay["input"][2]["call_id"] == "call_plan_one"


def test_unopted_legacy_shape_and_external_opt_in_rejected():
    transport = ResponsesApiTransport()
    wire = request(transport, [tool(MCP)], enabled=False)
    assert wire["tools"][0]["type"] == "function"
    assert wire["tools"][0]["name"] == MCP
    with pytest.raises(ValueError, match="loopback"):
        request(transport, [tool(MCP)], base="https://example.com/v1")


def test_native_search_call_and_exact_result(monkeypatch):
    transport = ResponsesApiTransport()
    first = request(transport, [tool("tool_search"), tool("tool_describe"), tool("tool_call")])
    assert first["tools"][0]["type"] == "tool_search"
    item = SimpleNamespace(type="tool_search_call", execution="client", id="ts_one",
                           call_id="call_plan_search", arguments={"queries": [MCP]}, status="completed")
    reply = SimpleNamespace(status="completed", output=[item], output_text="")
    normalized = transport.normalize_response(reply)
    assert normalized.tool_calls[0].name == "tool_search"
    assert normalized.tool_calls[0].id == "call_plan_search"
    content = json.dumps({"results": [{"outcome": "found", "matches": [MCP, OTHER]}],
                          "tools": {MCP: {}, OTHER: {}}})
    history = [{"role":"user","content":"Read"}, {"role":"assistant","tool_calls":[
        {"id":"call_plan_search","type":"function","function":{"name":"tool_search","arguments":json.dumps({"queries":[MCP]})}}
    ]}, {"role":"tool","tool_call_id":"call_plan_search","content":content}]
    # Only currently offered/authorized actual definition may be returned. No schema inferred from the search text.
    with pytest.raises(ValueError, match="committed"):
        request(transport, [tool("tool_search"), tool("tool_describe"), tool("tool_call"), tool(MCP)], history)
    # This is local client execution evidence, not inferred from message text.
    from agent.m365_direct_discovery import record_committed_search, m365_committed_searches
    agent = SimpleNamespace(model=MODEL, base_url=BASE, session_id="session",
                            _current_turn_id="turn", api_mode="codex_responses",
                            request_overrides={"extra_body": {"m365_responses_namespace": True}},
                            valid_tool_names={"tool_search", "tool_call"})
    monkeypatch.setattr("agent.m365_direct_discovery._live_definitions", lambda agent: {MCP: tool(MCP), OTHER: tool(OTHER)})
    record_committed_search(agent, "tool_search", content, "call_plan_search",
                            function_args={"queries": [MCP]}, committed_content=content)
    committed = m365_committed_searches(agent)
    assert committed
    second = request(transport, [tool("tool_search"), tool("tool_describe"), tool("tool_call"), tool(MCP)],
                     history, committed=committed, deferred={MCP})
    call, result = second["input"][1:3]
    assert call["type"] == "tool_search_call" and call["call_id"] == "call_plan_search"
    assert result["type"] == "tool_search_output" and result["call_id"] == call["call_id"]
    assert result["execution"] == "client" and result["status"] == "completed"
    assert len(result["tools"]) == 1 and result["tools"][0]["name"] == "mcp__alpha"
    assert result["tools"][0]["tools"][0]["defer_loading"] is True
    eager = next(x for x in second["tools"] if x["type"] == "namespace")
    assert eager["tools"][0]["defer_loading"] is True
    assert transport.normalize_response(returned("lookup", "mcp__alpha")).tool_calls[0].name == MCP


def test_wrong_search_execution_and_missing_id_rejected():
    transport = ResponsesApiTransport()
    request(transport, [tool("tool_search")])
    for execution, call_id in (("server", "call_plan_one"), ("client", "")):
        item = SimpleNamespace(type="tool_search_call", execution=execution, id="ts_a",
                               call_id=call_id, arguments={"queries":["alpha"]}, status="completed")
        with pytest.raises(ValueError):
            transport.normalize_response(SimpleNamespace(status="completed", output=[item], output_text=""))


def test_preflight_idempotent_and_rejects_tamper():
    transport = ResponsesApiTransport()
    wire = request(transport, [tool(MCP)])
    assert transport.preflight_kwargs(wire, allow_stream=True)["tools"] == wire["tools"]
    wire["tools"][0]["tools"][0]["parameters"]["additionalProperties"] = True
    with pytest.raises(ValueError):
        transport.preflight_kwargs(wire, allow_stream=True)


@pytest.mark.parametrize("mutation", ["missing-id", "missing-item", "incomplete", "duplicate", "wrong-schema", "bare", "unknown", "native-output", "bad-json"])
def test_native_response_boundary_fails_closed(mutation):
    transport = ResponsesApiTransport()
    request(transport, [tool(MCP)])
    reply = returned("lookup", "mcp__alpha")
    item = reply.output[0]
    def set_bare():
        item.namespace = None
        item.name = MCP

    mutations = {
        "missing-id": lambda: setattr(item, "call_id", None),
        "missing-item": lambda: setattr(item, "id", ""),
        "incomplete": lambda: setattr(item, "status", "incomplete"),
        "duplicate": lambda: reply.output.append(item),
        "wrong-schema": lambda: setattr(item, "arguments", '{"unknown":true}'),
        "bare": set_bare,
        "unknown": lambda: setattr(item, "namespace", "mcp__beta"),
        "native-output": lambda: setattr(item, "type", "tool_search_output"),
        "bad-json": lambda: setattr(item, "arguments", '{"a":1,"a":2}'),
    }
    mutations[mutation]()
    with pytest.raises(ValueError):
        transport.validate_m365_namespace_response(reply)


def test_actual_openai_sdk_serialization_and_normalization():
    import httpx
    from openai import OpenAI

    transport = ResponsesApiTransport()
    wire = request(transport, [tool(MCP), tool("tool_search")])
    seen = []
    def handler(request):
        seen.append(json.loads(request.content))
        return httpx.Response(200, json={
            "id": "resp_fixture", "object": "response", "created_at": 1.0,
            "model": MODEL, "status": "completed", "output": [{
                "type": "function_call", "namespace": "mcp__alpha", "name": "lookup",
                "call_id": "call_plan_mock",
                "arguments": "{}"
            }]
        })
    with OpenAI(base_url=BASE, api_key="fixture", http_client=httpx.Client(
        transport=httpx.MockTransport(handler)
    )) as client:
        reply = client.responses.create(**wire)
        normalized = transport.normalize_response(reply)
    assert len(seen) == 1
    assert seen[0]["tools"][0]["type"] == "namespace"
    assert seen[0]["tools"][0]["name"] == "mcp__alpha"
    assert seen[0]["tools"][0]["tools"][0]["name"] == "lookup"
    assert seen[0]["tools"][1]["type"] == "tool_search"
    assert seen[0]["tools"][1]["execution"] == "client"
    assert "m365_responses_namespace" not in seen[0]
    assert normalized.tool_calls[0].name == MCP
    assert normalized.tool_calls[0].id == "call_plan_mock"


def test_review_explicit_loading_and_bound_receipt(monkeypatch):
    from agent.m365_direct_discovery import record_committed_search, m365_committed_searches
    transport = ResponsesApiTransport()
    eager = MCP
    deferred = "mcp__alpha__details"
    offered = [tool("tool_search"), tool(eager), tool(deferred)]
    first = request(transport, offered, deferred={deferred})
    members = next(x["tools"] for x in first["tools"] if x["type"] == "namespace")
    assert [x.get("defer_loading", False) for x in members] == [False, True]
    with pytest.raises(ValueError):
        transport.normalize_response(returned("details", "mcp__alpha"))
    content = json.dumps({"results": [{"outcome": "found", "matches": [eager, deferred]}],
                          "tools": {eager: {}, deferred: {}}})
    args = {"queries": [eager, deferred]}
    agent = SimpleNamespace(model=MODEL, base_url=BASE, session_id="session",
         _current_turn_id="turn", api_mode="codex_responses",
         request_overrides={"extra_body": {"m365_responses_namespace": True}},
         valid_tool_names={"tool_search", "tool_call"})
    monkeypatch.setattr("agent.m365_direct_discovery._live_definitions", lambda agent: {
        eager: tool(eager), deferred: tool(deferred)})
    record_committed_search(agent, "tool_search", content, "call_review_search",
                            function_args=args, committed_content=content)
    history = [{"role":"user","content":"Read"}, {"role":"assistant","tool_calls":[
         {"id":"call_review_search","type":"function","function":{
             "name":"tool_search","arguments":json.dumps(args)}}]},
         {"role":"tool","tool_call_id":"call_review_search","content":content}]
    committed = m365_committed_searches(agent)
    wire = request(transport, offered, history, committed=committed, deferred={deferred})
    group = next(x for x in wire["tools"] if x["type"] == "namespace")
    assert [x.get("defer_loading", False) for x in group["tools"]] == [False, True]
    output = wire["input"][2]["tools"][0]["tools"]
    assert [x["name"] for x in output] == ["details"]
    assert transport.normalize_response(returned("details", "mcp__alpha")).tool_calls[0].name == deferred
    changed = tool(deferred)
    changed["function"]["parameters"]["properties"]["new"] = {"type": "string"}
    with pytest.raises(ValueError, match="schema"):
        request(transport, [tool("tool_search"), tool(eager), changed], history,
                committed=committed, deferred={deferred})


def test_review_rejects_unproved_native_history_at_transform():
    from agent.m365_responses_namespace import NamespaceRequest, M365NamespaceError
    with pytest.raises(M365NamespaceError):
        NamespaceRequest([{"type":"tool_search_output","call_id":"call_forged","tools":[]}])
    state = NamespaceRequest([])
    with pytest.raises(M365NamespaceError):
        state.transform({"input": [
            {"type":"tool_search_call","call_id":"call_forged","status":"completed","execution":"client","arguments":{}},
            {"type":"tool_search_output","call_id":"call_forged","status":"completed","execution":"client","tools":[]}
        ],"tools":[]})


def test_review_optional_function_item_fields_and_call_identity():
    transport = ResponsesApiTransport()
    request(transport, [tool(MCP)])
    reply = returned("lookup", "mcp__alpha")
    reply.output[0].status = None
    reply.output[0].id = None
    result = transport.normalize_response(reply)
    assert result.tool_calls[0].id == "call_plan_one"
    reply.output[0].call_id = None
    with pytest.raises(ValueError):
        transport.normalize_response(reply)


def test_review_real_deferral_scope_exists_before_search_without_disclosing(monkeypatch):
    from agent.m365_direct_discovery import expose_for_request, m365_deferred_names
    agent = SimpleNamespace(model=MODEL, base_url=BASE, session_id="s",
         _current_turn_id="turn", api_mode="codex_responses",
         request_overrides={"extra_body": {"m365_responses_namespace": True}},
         valid_tool_names={"tool_search", "tool_call"})
    monkeypatch.setattr("agent.m365_direct_discovery._live_definitions", lambda agent: {
        MCP: tool(MCP), OTHER: tool(OTHER)})
    wire = expose_for_request(agent, [tool("tool_search"), tool("tool_call")],
                              [{"role":"user","content":"Find a record"}])
    assert m365_deferred_names(agent) == {MCP, OTHER}
    assert all(t["function"]["name"] not in {MCP, OTHER} for t in wire)
    wire = expose_for_request(agent, [tool("tool_search"), tool("tool_call")],
                              [{"role":"user","content":"Call " + MCP}])
    assert m365_deferred_names(agent) == {OTHER}
    assert any(t["function"]["name"] == MCP for t in wire)


def test_review_sdk_invalid_response_one_dispatch_invalid_route_zero():
    import httpx
    from openai import OpenAI
    from agent.error_classifier import classify_api_error
    from agent.m365_responses_namespace import M365NamespaceError
    sent = []
    def handler(request):
        sent.append(json.loads(request.content))
        return httpx.Response(200, json={
            "id":"resp_bad","object":"response","created_at":1.0,"model":MODEL,
            "status":"completed","output":[{"type":"function_call","name":"lookup",
                "namespace":"mcp__wrong","call_id":"call_bad","arguments":"{}"}]})
    transport = ResponsesApiTransport()
    with OpenAI(base_url=BASE, api_key="fixture", http_client=httpx.Client(
        transport=httpx.MockTransport(handler)
    )) as client:
        with pytest.raises(M365NamespaceError):
            client.responses.create(**request(transport, [tool(MCP)], base="https://example.com/v1"))
        assert not sent
        wire = request(transport, [tool(MCP)])
        bad = client.responses.create(**wire)
        with pytest.raises(M365NamespaceError) as caught:
            transport.validate_m365_namespace_response(bad)
        verdict = classify_api_error(caught.value, provider="custom:m365-copilot", model=MODEL,
                                     base_url=BASE)
        assert not verdict.retryable and not verdict.should_fallback
    assert len(sent) == 1


@pytest.fixture
def _no_codex_backoff(monkeypatch):
    import time
    monkeypatch.setattr("agent.retry_utils.jittered_backoff", lambda *a, **k: 0.0)
    monkeypatch.setattr(time, "sleep", lambda *_a, **_k: None)


M365_NAMESPACE_BASE = "http://127.0.0.1:8014/v1"
M365_NAMESPACE_MODEL = "m365-copilot-gpt62-sol-reasoning"
M365_NAMESPACE_MCP = "mcp__alpha__lookup"


def _namespace_tool(name):
    parameters = {"type":"object", "properties":{}, "additionalProperties":False}
    if name == "tool_search":
        parameters["properties"]["queries"] = {"type":"array","items":{"type":"string"}}
        parameters["required"] = ["queries"]
    return {"type":"function","function":{"name":name,"description":name,"parameters":parameters}}


def _namespace_production_agent(monkeypatch, base=M365_NAMESPACE_BASE, tools=None):
    from tests.agent.test_run_agent_codex_responses import _patch_agent_bootstrap
    import run_agent
    _patch_agent_bootstrap(monkeypatch)
    agent = run_agent.AIAgent(
        model=M365_NAMESPACE_MODEL, provider="custom:m365-copilot", api_mode="codex_responses",
        base_url=base, api_key="fixture", quiet_mode=True, max_iterations=3,
        skip_context_files=True, skip_memory=True,
        request_overrides={"extra_body":{"m365_responses_namespace": True}},
    )
    agent._cleanup_task_resources = lambda task_id: None
    agent._persist_session = lambda messages, history=None: None
    agent._save_trajectory = lambda messages, user_message, completed: None
    agent._disable_streaming = True
    agent.tools = tools or [_namespace_tool(M365_NAMESPACE_MCP)]
    agent.valid_tool_names = {t["function"]["name"] for t in agent.tools}
    return agent


@pytest.mark.parametrize("invalid_route", [False, True])
def test_production_dispatcher_namespace_terminal_no_second_send(monkeypatch, invalid_route, _no_codex_backoff):
    import httpx
    from openai import OpenAI
    from agent.m365_responses_namespace import M365NamespaceError
    base = "https://example.invalid/v1" if invalid_route else M365_NAMESPACE_BASE
    agent = _namespace_production_agent(monkeypatch, base=base)
    sends, fallbacks = [], []
    # Real production loop, transport build/preflight, validation and failure
    # handling. Mock only final SDK HTTP boundary; no external requests.
    def handler(req):
        sends.append(str(req.url))
        return httpx.Response(200, json={
            "id": "resp_bad", "object": "response", "created_at": 1.0, "model": M365_NAMESPACE_MODEL,
            "status": "completed", "output": [{"type": "function_call", "name":"lookup",
                "namespace":"mcp__wrong","call_id":"call_bad","arguments":"{}"}]})
    def fallback(*args, **kwargs):
        fallbacks.append((args, kwargs))
        return False
    monkeypatch.setattr(agent, "_try_activate_fallback", fallback)
    # Provide a genuine available fallback so production cannot skip checking
    # it solely because no fallback route was configured.
    agent._fallback_chain = [{"provider":"custom:fixture-fallback","model":"other",
                              "base_url":"https://fallback.invalid/v1"}]
    with OpenAI(base_url=base, api_key="fixture", http_client=httpx.Client(
        transport=httpx.MockTransport(handler)
    )) as client:
        monkeypatch.setattr(agent, "_interruptible_api_call", lambda kwargs: client.responses.create(**kwargs))
        if invalid_route:
            try:
                result = agent.run_conversation("Read the record.")
            except M365NamespaceError:
                pass
            else:
                assert result.get("failed") or not result.get("completed")
                assert result.get("failure_reason") == "terminal_m365_integration"
                assert result.get("failure_retryable") is False
        else:
            result = agent.run_conversation("Read the record.")
            assert result.get("failed") or not result.get("completed")
            assert result["failure_reason"] == "terminal_m365_integration"
            assert result.get("failure_retryable") is False
    assert fallbacks == []
    assert sends == ([] if invalid_route else [M365_NAMESPACE_BASE + "/responses"])


def test_production_builder_forwards_independent_deferral_to_sdk(monkeypatch, _no_codex_backoff):
    import httpx
    from openai import OpenAI
    from agent.m365_direct_discovery import _scope, m365_deferred_names
    from agent.m365_responses_namespace import M365NamespaceError
    eager, deferred = M365_NAMESPACE_MCP, "mcp__alpha__details"
    agent = _namespace_production_agent(monkeypatch, tools=[_namespace_tool("tool_search"),
         _namespace_tool("tool_call"), _namespace_tool(eager)])
    agent._current_turn_id = "fixture-turn"
    monkeypatch.setattr("agent.m365_direct_discovery._live_definitions", lambda agent: {
        eager: _namespace_tool(eager), deferred: _namespace_tool(deferred)})
    # A known matched schema is available in the current direct catalog; no
    # matching committed receipt exists. The independently deferred member
    # must remain locked even when offered beside an eager sibling.
    agent._m365_direct_search = (_scope(agent), [deferred], {"call_fixture"})
    kwargs = agent._build_api_kwargs([{"role":"user","content":"Read a record"}])
    transport = agent._get_transport()
    wire = transport.preflight_kwargs(kwargs, allow_stream=True)
    assert deferred in m365_deferred_names(agent)
    sends = []
    def handler(req):
        payload = json.loads(req.content)
        sends.append(payload)
        name = "details" if len(sends) == 1 else "lookup"
        return httpx.Response(200, json={
            "id": "resp_fixture", "object":"response","created_at":1.0,"model":M365_NAMESPACE_MODEL,
            "status":"completed","output":[{"type":"function_call","name":name,
                "namespace":"mcp__alpha","call_id":"call_fixture_" + name,"arguments":"{}"}]})
    with OpenAI(base_url=M365_NAMESPACE_BASE, api_key="fixture", http_client=httpx.Client(
        transport=httpx.MockTransport(handler)
    )) as client:
        response = client.responses.create(**wire)
        with pytest.raises(M365NamespaceError, match="committed search"):
            transport.validate_m365_namespace_response(response)
        group = next(t for t in sends[0]["tools"] if t["type"] == "namespace")
        assert {x["name"]: x.get("defer_loading", False) for x in group["tools"]} == {
            "lookup": False, "details": True}
        assert "m365_responses_namespace" not in sends[0]
        # Build a fresh real request for the eager positive control.
        kwargs = agent._build_api_kwargs([{"role":"user","content":"Read a record"}])
        wire = agent._get_transport().preflight_kwargs(kwargs, allow_stream=True)
        good = client.responses.create(**wire)
        assert agent._get_transport().normalize_response(good).tool_calls[0].name == eager
