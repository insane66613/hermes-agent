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
    if mutation == "missing-id":
        item.call_id = None
    elif mutation == "missing-item":
        item.id = ""
    elif mutation == "incomplete":
        item.status = "incomplete"
    elif mutation == "duplicate":
        reply.output.append(item)
    elif mutation == "wrong-schema":
        item.arguments = '{"unknown":true}'
    elif mutation == "bare":
        item.namespace = None
        item.name = MCP
    elif mutation == "unknown":
        item.namespace = "mcp__beta"
    elif mutation == "native-output":
        item.type = "tool_search_output"
    elif mutation == "bad-json":
        item.arguments = '{"a":1,"a":2}'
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
