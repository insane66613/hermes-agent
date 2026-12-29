"""Per-turn direct MCP discovery exposure for loopback M365 Chat Completions.

The search bridge remains the source of discovery. Only names from a committed
successful local search, intersected with the current session's raw authorised
MCP definitions, can be advertised. No execution, approvals, or pinned tool
snapshots are changed here.
"""
from __future__ import annotations

import copy
import json
from dataclasses import dataclass
from contextlib import contextmanager
from contextvars import ContextVar
from urllib.parse import urlsplit

_MAX_NAMES = 6
_MAX_TOOLS = 20
_MAX_RESULT = 65536
_MAX_SCHEMA = 16000
_MAX_ADDITIONAL = 48000
_BRIDGE = {"tool_search", "tool_call"}


def _scope(agent):
    model = getattr(agent, "model", "")
    base = getattr(agent, "base_url", "")
    session = getattr(agent, "session_id", "")
    turn = getattr(agent, "_current_turn_id", "")
    if not all(isinstance(v, str) and v for v in (model, base, session, turn)):
        return None
    if getattr(agent, "api_mode", None) != "chat_completions":
        return None
    if not model.removeprefix("WEB:").casefold().startswith("m365-copilot-"):
        return None
    try:
        u = urlsplit(base)
        if u.scheme != "http" or u.hostname not in ("127.0.0.1", "::1", "localhost") or not u.port or u.username or u.password or u.query or u.fragment:
            return None
    except ValueError:
        return None
    return (session, turn, model, base)


def _live_definitions(agent):
    from tools import schemas, deferral
    from tools.toolsets import agent_tool_surface
    definitions = agent_tool_surface(agent, schemas.get_tool_definitions(
        enabled_toolsets=getattr(agent, "enabled_toolsets", None),
        disabled_toolsets=getattr(agent, "disabled_toolsets", None),
        quiet_mode=True, skip_tool_search_assembly=True,
    ) or [])
    scoped = deferral.scoped_deferrable_names(definitions)
    result, duplicates = {}, set()
    for definition in definitions:
        name = (definition.get("function") or {}).get("name")
        if not isinstance(name, str) or not name.startswith("mcp__") or name not in scoped:
            continue
        if name in result:
            duplicates.add(name)
        result[name] = definition
    return {k: v for k, v in result.items() if k not in duplicates}


def _contained_schema(value):
    # Reject references rather than risk reference resolution or a changed
    # external schema between advertisement and dispatch.
    if isinstance(value, dict):
        return not {"$ref", "$dynamicRef", "$recursiveRef"}.intersection(value) and all(
            _contained_schema(v) for v in value.values())
    if isinstance(value, list):
        return all(_contained_schema(v) for v in value)
    return True


def _schema_size(definition):
    try:
        fn = definition["function"]
        schema = fn["parameters"]
        from jsonschema.validators import validator_for
        if not isinstance(schema, dict) or schema.get("type") != "object" or not _contained_schema(schema):
            return None
        validator_for(schema).check_schema(schema)
        size = len(json.dumps(definition, ensure_ascii=True, allow_nan=False))
        return size if size <= _MAX_SCHEMA else None
    except Exception:
        return None


def record_committed_search(agent, function_name, result, call_id):
    """Called after a real, successful tool result lands in the session."""
    scope = _scope(agent)
    if (scope is None or function_name != "tool_search" or not call_id
            or not _BRIDGE.issubset(getattr(agent, "valid_tool_names", ()) or ())):
        return
    if not isinstance(result, str) or len(result) > _MAX_RESULT:
        return
    try:
        data = json.loads(result)
        if not isinstance(data, dict) or not isinstance(data.get("tools"), dict):
            return
        groups = data.get("results")
        if not isinstance(groups, list):
            return
        names = []
        for group in groups:
            if not isinstance(group, dict) or group.get("outcome") != "found" or group.get("degraded") or group.get("refused"):
                continue
            matches = group.get("matches")
            if not isinstance(matches, list):
                continue
            for name in matches:
                if isinstance(name, str) and name.startswith("mcp__") and name in data["tools"] and name not in names:
                    names.append(name)
    except (TypeError, ValueError, RecursionError):
        return
    old_scope, old_names, seen = getattr(agent, "_m365_direct_search", (None, [], set()))
    if old_scope != scope:
        old_names, seen = [], set()
    if call_id in seen or len(seen) >= 32:
        return
    agent._m365_direct_search = (scope, list(dict.fromkeys(old_names + names))[:_MAX_NAMES], seen | {call_id})


def expose_for_request(agent, tools):
    """Return per-request tool definitions without mutating session-frozen tools."""
    scope = _scope(agent)
    generation = object()
    agent._m365_direct_wire = (scope, {}, generation)
    if scope is None or not tools:
        return tools
    existing = {(t.get("function") or {}).get("name") for t in tools if isinstance(t, dict)}
    if not _BRIDGE.issubset(existing):
        return tools
    # Clarify that discovery of MCP tools need not be followed by a describe
    # call when the actual discovered tool schema is now visible.
    wire = copy.deepcopy(tools)
    for tool in wire:
        fn = tool.get("function") or {}
        if fn.get("name") == "tool_search":
            fn["description"] = (fn.get("description") or "") + (
                " After a successful exact MCP match, the next request may include its actual fully-qualified "
                "function definition. When that function is offered, invoke it directly using its schema; "
                "tool_describe and tool_call are unnecessary for that directly offered MCP function. "
                "Otherwise use the normal bridge.")
    search_scope, names, _ = getattr(agent, "_m365_direct_search", (None, [], set()))
    if search_scope != scope or not names or len(wire) >= _MAX_TOOLS:
        return wire
    try:
        live = _live_definitions(agent)
    except Exception:
        return wire
    exposed = {}
    total = 0
    for name in names:
        definition = live.get(name)
        if not definition or name in existing:
            continue
        size = _schema_size(definition)
        if size is None or total + size > _MAX_ADDITIONAL or len(wire) >= _MAX_TOOLS:
            continue
        exact = copy.deepcopy(definition)
        wire.append(exact)
        exposed[name] = copy.deepcopy(exact)
        total += size
    agent._m365_direct_wire = (scope, exposed, generation)
    return wire


def _wire_state(agent):
    value = getattr(agent, "_m365_direct_wire", None)
    return value if isinstance(value, tuple) and len(value) == 3 and isinstance(value[1], dict) else (None, {}, None)


def exposed_names(agent):
    scope, wire, _generation = _wire_state(agent)
    return set(wire) if scope is not None and scope == _scope(agent) else set()


def _canonical(definition):
    return json.dumps(definition, ensure_ascii=True, sort_keys=True, separators=(",", ":"), allow_nan=False)


@dataclass(frozen=True)
class DirectAdmission:
    scope: tuple
    generation: object
    name: str
    call_id: str
    definition_json: str
    request_id: str | None = None


def admit_direct_call(agent, name, args, call_id):
    """Capture immutable admission on the parsed call, not the mutable agent."""
    scope, wire, generation = _wire_state(agent)
    if name not in wire:
        return None, None
    if not isinstance(call_id, str) or not call_id:
        return None, "Discovered MCP call has no pairing ID. No tool was invoked."
    try:
        admission = DirectAdmission(scope, generation, name, call_id, _canonical(wire[name]))
    except Exception:
        return None, "Discovered MCP tool could not be admitted. No tool was invoked."
    error = validate_admitted_call(agent, admission, name, args, call_id)
    return (None, error) if error else (admission, None)


def validate_admitted_call(agent, admission, name, args, call_id):
    """Check the exact advertised schema and request snapshot before dispatch."""
    if admission is None:
        return None
    scope, wire, generation = _wire_state(agent)
    if (scope is None or scope != _scope(agent) or scope != admission.scope
            or generation is not admission.generation or name != admission.name
            or call_id != admission.call_id
            or (admission.request_id is not None and admission.request_id != getattr(agent, "_current_api_request_id", None))):
        return "Discovered MCP tool exposure is stale. No tool was invoked."
    try:
        current = _live_definitions(agent).get(name)
        if (name not in wire or _canonical(wire[name]) != admission.definition_json
                or current is None or _canonical(current) != admission.definition_json):
            return "Discovered MCP tool scope or schema changed. No tool was invoked."
        from jsonschema.validators import validator_for
        advertised = json.loads(admission.definition_json)
        schema = advertised["function"]["parameters"]
        if _schema_size(advertised) is None or not isinstance(args, dict) or not validator_for(schema)(schema).is_valid(args):
            return "Discovered MCP tool arguments do not match the exposed schema. No tool was invoked."
    except Exception:
        return "Discovered MCP tool could not be revalidated. No tool was invoked."
    return None


def validate_exposed_call(agent, name, args):
    """Evaluate current exposure for diagnostics; execution uses the pinned admission."""
    _, error = admit_direct_call(agent, name, args, "diagnostic-only")
    return error


@dataclass(frozen=True)
class SentExposure:
    scope: tuple | None
    generation: object
    request_id: str
    direct_names: frozenset[str]
    definitions: tuple[tuple[str, str], ...]

    def deny(self):
        return SentExposure(self.scope, self.generation, self.request_id, self.direct_names, ())


_response_snapshot = ContextVar("m365_direct_response_snapshot", default=None)


@contextmanager
def response_scope(snapshot):
    token = _response_snapshot.set(snapshot)
    try:
        yield
    finally:
        _response_snapshot.reset(token)


def capture_draft(agent):
    scope, wire, generation = _wire_state(agent)
    return scope, generation, tuple((name, _canonical(definition)) for name, definition in wire.items())


def capture_sent_exposure(agent, api_kwargs, request_id, draft):
    """Derive authorization only from actual outbound tools after middleware."""
    scope, generation, definitions = draft
    if scope is None and _scope(agent) is None:
        return None
    declared = dict(definitions)
    direct_names = set(declared)
    sent = {}
    duplicates = set()
    independently_valid = getattr(agent, "valid_tool_names", ()) or ()
    for tool in api_kwargs.get("tools") or ():
        fn = (tool.get("function") or {}) if isinstance(tool, dict) else {}
        name = fn.get("name") if isinstance(fn, dict) else None
        if not isinstance(name, str) or not name.startswith("mcp__"):
            continue
        if name not in independently_valid:
            direct_names.add(name)
        if name in sent:
            duplicates.add(name)
        sent[name] = tool
    matched = []
    if scope == _scope(agent) and request_id and request_id == getattr(agent, "_current_api_request_id", None):
        for name, definition in declared.items():
            if name in sent and name not in duplicates and _canonical(sent[name]) == definition:
                matched.append((name, definition))
    return SentExposure(scope, generation, request_id, frozenset(direct_names), tuple(matched))


def response_valid_names(agent, snapshot):
    baseline = set(getattr(agent, "valid_tool_names", ()) or ())
    if snapshot is None:
        return baseline
    return (baseline - snapshot.direct_names) | {name for name, _ in snapshot.definitions}


def is_response_direct_name(snapshot, name):
    return bool(snapshot and name in snapshot.direct_names)


def admit_response_call(agent, name, args, call_id):
    """Bind a direct call to the actual sent request snapshot at parse time."""
    snapshot = _response_snapshot.get()
    if not is_response_direct_name(snapshot, name):
        if name in exposed_names(agent) and name not in (getattr(agent, "valid_tool_names", ()) or ()):
            return None, "Discovered MCP call has no originating exposure. No tool was invoked."
        return None, None
    definition = dict(snapshot.definitions).get(name)
    if definition is None or not call_id:
        return None, "Discovered MCP call was not admitted by its originating request. No tool was invoked."
    admission = DirectAdmission(snapshot.scope, snapshot.generation, name, call_id, definition, snapshot.request_id)
    error = validate_admitted_call(agent, admission, name, args, call_id)
    return (None, error) if error else (admission, None)
