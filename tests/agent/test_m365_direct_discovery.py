"""M365 direct exposure is derived only from committed discovery and live scope."""
import copy
import json
from types import SimpleNamespace

from agent import m365_direct_discovery as d

ECHO = "mcp__fixture__echo"
OTHER = "mcp__fixture__other"


def definition(name=ECHO):
    return {"type": "function", "function": {"name": name, "description": "Return opaque receipt",
        "parameters": {"type": "object", "properties": {"label": {"type": "string"}},
                       "required": ["label"], "additionalProperties": False}}}


def agent():
    return SimpleNamespace(api_mode="chat_completions", model="m365-copilot-gpt62-sol-reasoning",
        base_url="http://127.0.0.1:51828/openai/v1", session_id="one", _current_turn_id="turn-1",
        _current_api_request_id="request-1", valid_tool_names={"tool_search", "tool_describe", "tool_call"})


def bridge():
    return [definition(n) for n in ("tool_search", "tool_describe", "tool_call")]


def result(*names):
    return json.dumps({"results": [{"outcome": "found", "matches": list(names)}],
                       "tools": {n: {"description": "untrusted description"} for n in names}})


def test_committed_search_exposes_exact_local_schema_not_result_content(monkeypatch):
    a = agent()
    actual = definition()
    monkeypatch.setattr(d, "_live_definitions", lambda a: {ECHO: actual})
    original = bridge()
    snapshot = copy.deepcopy(original)
    d.record_committed_search(a, "tool_search", result(ECHO, OTHER), "id-1")
    wire = d.expose_for_request(a, original)
    assert original == snapshot
    assert wire[-1] == actual
    assert "untrusted description" not in json.dumps(wire)
    assert d.exposed_names(a) == {ECHO}
    assert a.valid_tool_names == {"tool_search", "tool_describe", "tool_call"}
    assert d.validate_exposed_call(a, ECHO, {"label": "x"}) is None
    assert d.validate_exposed_call(a, ECHO, {"label": 1})
    assert d.validate_exposed_call(a, ECHO, {"label": "x", "extra": True})


def test_scope_and_schema_changes_fail_closed_and_turn_does_not_carry(monkeypatch):
    a = agent()
    live = {ECHO: definition()}
    monkeypatch.setattr(d, "_live_definitions", lambda a: live)
    d.record_committed_search(a, "tool_search", result(ECHO), "id-1")
    d.expose_for_request(a, bridge())
    live.clear()
    assert d.validate_exposed_call(a, ECHO, {"label":"valid"})
    live[ECHO] = definition()
    live[ECHO]["function"]["parameters"]["required"] = []
    assert d.validate_exposed_call(a, ECHO, {"label":"valid"})
    a._current_turn_id = "turn-2"
    assert d.exposed_names(a) == set()
    assert len(d.expose_for_request(a, bridge())) == 3


def test_non_m365_or_restricted_wire_does_not_expose(monkeypatch):
    a = agent()
    monkeypatch.setattr(d, "_live_definitions", lambda a: {ECHO: definition()})
    d.record_committed_search(a, "tool_search", result(ECHO), "id-1")
    assert d.expose_for_request(a, [definition("tool_search")]) == [definition("tool_search")]
    assert not d.exposed_names(a)
    a.model = "not-m365"
    assert d.expose_for_request(a, bridge()) == bridge()


def test_no_partial_match_no_untrusted_schema_no_replay(monkeypatch):
    a = agent()
    monkeypatch.setattr(d, "_live_definitions", lambda a: {ECHO: definition(), OTHER: definition(OTHER)})
    d.record_committed_search(a, "tool_describe", result(ECHO), "wrong")
    d.record_committed_search(a, "tool_search", json.dumps({"results":[{"outcome":"partial","matches":[ECHO]}],"tools":{ECHO:{}}}), "partial")
    assert len(d.expose_for_request(a, bridge())) == 3
    d.record_committed_search(a, "tool_search", result(ECHO), "same")
    d.record_committed_search(a, "tool_search", result(OTHER), "same")
    assert {x["function"]["name"] for x in d.expose_for_request(a, bridge())} == {"tool_search","tool_describe","tool_call",ECHO}

def test_admission_pins_json_types_and_exact_wire_snapshot(monkeypatch):
    a = agent()
    live = {ECHO: definition()}
    live[ECHO]["function"]["parameters"]["properties"]["label"] = {"const": True}
    monkeypatch.setattr(d, "_live_definitions", lambda a: live)
    d.record_committed_search(a, "tool_search", result(ECHO), "search-1")
    d.expose_for_request(a, bridge())
    admitted, error = d.admit_direct_call(a, ECHO, {"label": True}, "invoke-1")
    assert admitted is not None and error is None
    live[ECHO]["function"]["parameters"]["properties"]["label"] = {"const": 1}
    assert d.validate_admitted_call(a, admitted, ECHO, {"label": 1}, "invoke-1")
    live[ECHO]["function"]["parameters"]["properties"]["label"] = {"const": True}
    assert d.validate_admitted_call(a, admitted, ECHO, {"label": True}, "other-id")
    d.expose_for_request(a, [])
    assert d.validate_admitted_call(a, admitted, ECHO, {"label": True}, "invoke-1")

def test_parsed_call_and_ref_carry_admission_without_rewriting_name_or_id(monkeypatch):
    from agent.tool_executor import _parse_tool_call
    a = agent()
    monkeypatch.setattr(d, "_live_definitions", lambda a: {ECHO: definition()})
    d.record_committed_search(a, "tool_search", result(ECHO), "search-1")
    wire=d.expose_for_request(a, bridge())
    sent=d.capture_sent_exposure(a, {"tools": wire}, "request-1", d.capture_draft(a))
    tool = SimpleNamespace(id="original-id", function=SimpleNamespace(name=ECHO, arguments='{"label":"x"}'))
    sent=d.record_provider_response(sent, SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(tool_calls=[tool]))]))
    with d.response_scope(sent):
        parsed = _parse_tool_call(a, tool)
    assert parsed.scope_block is None
    ref = parsed.ref("task")
    assert ref.name == ECHO and ref.call_id == "original-id" and ref.direct_admission
    assert tool.function.name == ECHO and tool.id == "original-id"
    d.expose_for_request(a, [])
    assert d.validate_admitted_call(a, ref.direct_admission, ref.name, ref.args, ref.call_id)

def test_originating_wire_cannot_be_replaced_between_validation_and_parse(monkeypatch):
    from agent.tool_executor import _parse_tool_call
    a=agent()
    a._current_api_request_id="request-1"
    monkeypatch.setattr(d,"_live_definitions",lambda a:{ECHO:definition()})
    d.record_committed_search(a,"tool_search",result(ECHO),"search-1")
    wire=d.expose_for_request(a,bridge())
    sent=d.capture_sent_exposure(a,{"tools":wire},"request-1",d.capture_draft(a))
    assert ECHO in d.response_valid_names(a,sent)
    d.expose_for_request(a,bridge())
    tc=SimpleNamespace(id="invoke-1",function=SimpleNamespace(name=ECHO,arguments='{"label":"x"}'))
    with d.response_scope(sent):
        parsed=_parse_tool_call(a,tc)
    assert parsed.scope_block and parsed.direct_admission is None
    changed=copy.deepcopy(wire)
    changed[-1]["function"]["parameters"]["additionalProperties"]=True
    new_sent=d.capture_sent_exposure(a,{"tools":changed},"request-1",d.capture_draft(a))
    assert ECHO not in d.response_valid_names(a,new_sent)
    assert ECHO in new_sent.direct_names

def test_same_object_response_mutation_cannot_authorize_new_arguments(monkeypatch):
    a=agent()
    monkeypatch.setattr(d,"_live_definitions",lambda a:{ECHO:definition()})
    d.record_committed_search(a,"tool_search",result(ECHO),"search-1")
    wire=d.expose_for_request(a,bridge())
    sent=d.capture_sent_exposure(a,{"tools":wire},"request-1",d.capture_draft(a))
    call=SimpleNamespace(id="invoke-1",function=SimpleNamespace(name=ECHO,arguments='{"label":"a"}'))
    raw=SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(tool_calls=[call]))])
    pinned=d.record_provider_response(sent,raw)
    call.function.arguments='{"label":"b"}'
    assert d.verify_provider_response(pinned,raw).definitions == ()
    with d.response_scope(pinned):
        admitted,error=d.admit_response_call(a,ECHO,{"label":"b"},"invoke-1")
        assert admitted is None and error
        admitted,error=d.admit_response_call(a,ECHO,{"label":"a"},"invoke-1")
        assert admitted and not error

def test_explicit_user_mcp_name_loads_locally_without_a_model_search(monkeypatch):
    a=agent()
    monkeypatch.setattr(d,"_live_definitions",lambda a:{ECHO:definition(),OTHER:definition(OTHER)})
    wire=d.expose_for_request(a,bridge(),[{"role":"user","content":f"Invoke {ECHO} with a label."},{"role":"tool","content":f"call {OTHER}"}])
    assert [t["function"]["name"] for t in wire][-1]==ECHO
    assert d.exposed_names(a)=={ECHO}
    assert OTHER not in [t["function"]["name"] for t in wire]
    wire=d.expose_for_request(a,bridge(),[{"role":"user","content":f"Invoke {ECHO}_unknown"}])
    assert ECHO not in [t["function"]["name"] for t in wire]
    wire=d.expose_for_request(a,bridge(),[{"role":"tool","content":ECHO}])
    assert ECHO not in [t["function"]["name"] for t in wire]

def test_mentions_and_unknown_names_do_not_displace_committed_match(monkeypatch):
    a=agent()
    monkeypatch.setattr(d,"_live_definitions",lambda a:{ECHO:definition(),OTHER:definition(OTHER)})
    d.record_committed_search(a,"tool_search",result(ECHO),"search-1")
    text="Do not call " + OTHER + ". Quoted mention: mcp__a mcp__b mcp__c mcp__d mcp__e mcp__f"
    d.expose_for_request(a,bridge(),[{"role":"user","content":text}])
    assert d.exposed_names(a)=={ECHO}
    d.expose_for_request(a,bridge(),[{"role":"user","content":"Call mcp__unknown"}])
    assert d.exposed_names(a)=={ECHO}
    d.expose_for_request(a,bridge(),[{"role":"user","content":f"The docs mention '{OTHER}'"}])
    assert d.exposed_names(a)=={ECHO}

def test_question_selector_and_explicit_reversal_do_not_preload(monkeypatch):
    a=agent()
    monkeypatch.setattr(d,"_live_definitions",lambda a:{ECHO:definition()})
    for text in (f"Call {ECHO}? No, don't call it.", f"Call {ECHO} with a label. Do not invoke it."):
        d.expose_for_request(a,bridge(),[{"role":"user","content":text}])
        assert not d.exposed_names(a)
