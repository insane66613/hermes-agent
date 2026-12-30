"""Per-turn direct MCP discovery exposure for loopback M365 Chat Completions.

The search bridge remains the source of discovery. Only names from a committed
successful local search, intersected with the current session's raw authorised
MCP definitions, can be advertised. No execution, approvals, or pinned tool
snapshots are changed here.
"""
from __future__ import annotations

import copy
import json
import re
from dataclasses import dataclass, replace
from contextlib import contextmanager
from contextvars import ContextVar
from urllib.parse import urlsplit

_MAX_NAMES = 6
_MAX_TOOLS = 20
_MAX_RESULT = 65536
_MAX_SCHEMA = 16000
_MAX_ADDITIONAL = 48000
_BRIDGE = {"tool_search", "tool_call"}


M365_RELAY_MARKER = "# M365 client tool relay"
M365_RELAY_LABEL = "M365 relay protocol"
M365_RELAY_VERSION = "client-v1"


def is_m365_client_relay_endpoint(model, base, *, allow_chat_endpoint=False):
    """Match a local M365 route without granting tool authorization."""
    if (not isinstance(model, str) or not isinstance(base, str)
            or not model.removeprefix("WEB:").casefold().startswith("m365-copilot-")):
        return False
    try:
        u = urlsplit(base)
        paths = {"/v1", "/openai/v1"}
        if allow_chat_endpoint:
            paths |= {"/v1/", "/openai/v1/", "/v1/chat/completions", "/openai/v1/chat/completions"}
        path = u.path if allow_chat_endpoint else u.path.rstrip("/")
        return bool(u.scheme == "http" and u.hostname in ("127.0.0.1", "::1", "localhost")
                    and u.port and u.username is None and u.password is None and not u.query and not u.fragment
                    and path in paths)
    except ValueError:
        return False


def uses_m365_client_relay(agent):
    """Identify the local M365 Chat Completions relay; changes guidance only."""
    return (getattr(agent, "api_mode", None) == "chat_completions"
            and is_m365_client_relay_endpoint(getattr(agent, "model", ""), getattr(agent, "base_url", "")))

def uses_m365_responses_namespace(agent):
    overrides = getattr(agent, "request_overrides", None)
    extra = overrides.get("extra_body") if isinstance(overrides, dict) else None
    return (getattr(agent, "api_mode", None) == "codex_responses"
            and isinstance(extra, dict) and extra.get("m365_responses_namespace") is True
            and is_m365_client_relay_endpoint(getattr(agent, "model", ""), getattr(agent, "base_url", "")))


def m365_committed_searches(agent):
    scope, records = getattr(agent, "_m365_responses_search_receipts", (None, {}))
    if uses_m365_responses_namespace(agent) and scope == _scope(agent):
        return copy.deepcopy(records)
    return {}


def m365_relay_version(agent) -> str:
    """Version stamped only in the runtime-owned identity trailer."""
    return M365_RELAY_VERSION if getattr(agent, "valid_tool_names", None) and uses_m365_client_relay(agent) else ""

def _scope(agent):
    model = getattr(agent, "model", "")
    base = getattr(agent, "base_url", "")
    session = getattr(agent, "session_id", "")
    turn = getattr(agent, "_current_turn_id", "")
    if not all(isinstance(v, str) and v for v in (model, base, session, turn)):
        return None
    mode = getattr(agent, "api_mode", None)
    if mode != "chat_completions" and not uses_m365_responses_namespace(agent):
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


def m365_deferred_names(agent):
    scope, names = getattr(agent, "_m365_namespace_loading", (None, ()))
    if uses_m365_responses_namespace(agent) and scope is not None and scope == _scope(agent):
        return frozenset(names)
    return frozenset()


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
    except Exception:  # health: allow BLE001 -- untrusted schema validators may raise plugin-specific exceptions; deny schema without exposing contents
        return None


def record_committed_search(agent, function_name, result, call_id, *, function_args=None, committed_content=None):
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
    if (uses_m365_responses_namespace(agent) and isinstance(function_args, dict)
            and committed_content == result):
        import hashlib

        old_scope, records = getattr(agent, "_m365_responses_search_receipts", (None, {}))
        if old_scope != scope:
            records = {}
        if call_id not in records and len(records) < 32:
            from agent.m365_responses_namespace import definition_digest

            # Capture precisely the independently scoped and schema-validated
            # local definitions at successful commit, not search result text.
            try:
                live = _live_definitions(agent)
                bindings = {name: definition_digest(live[name])
                            for name in names[:_MAX_NAMES]
                            if name in live and _schema_size(live[name]) is not None}
                receipt = (hashlib.sha256(result.encode("utf-8")).hexdigest(), bindings,
                           _canonical(function_args))
            except Exception:  # health: allow BLE001 -- registry and untrusted receipt boundary; retain no authorization on any failure
                return
            agent._m365_responses_search_receipts = (scope, {**records, call_id: receipt})


def _explicit_user_tool_names(messages):
    """Exact identifiers in the latest user request, never a tool result or assistant text."""
    for message in reversed(messages or ()):
        if not isinstance(message, dict) or message.get("role") != "user":
            continue
        content = message.get("content")
        if isinstance(content, list):
            content = "\n".join(part.get("text", "") for part in content
                                if isinstance(part, dict) and part.get("type") in ("text", "input_text")
                                and isinstance(part.get("text"), str))
        if not isinstance(content, str) or len(content) > _MAX_RESULT:
            return []
        # Conservative syntactic selector: a question or explicit reversal uses
        # ordinary discovery. Exposure alone never authorizes an invocation.
        if "?" in content or re.search(r"\b(?:do\s+not|don['’]t|never)\s+(?:call|invoke|use)\b", content, re.IGNORECASE):
            return []
        # An explicit leading Call/Invoke selector, not a mention or quoted name.
        match = re.match(r"(?i:^\s*(?:please\s+)?(?:call|invoke)\s+)(mcp__[A-Za-z0-9_-]{1,200})(?![A-Za-z0-9_-])", content)
        return [match.group(1)] if match else []
    return []


def expose_for_request(agent, tools, messages=None):
    """Return per-request tool definitions without mutating session-frozen tools."""
    scope = _scope(agent)
    generation = object()
    agent._m365_direct_wire = (scope, {}, generation)
    agent._m365_namespace_loading = (scope, frozenset())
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
    # Exact names explicitly requested by the user can be discovered locally;
    # never manufacture a tool_search receipt or implicitly dispatch them.
    requested = _explicit_user_tool_names(messages)
    names = list(dict.fromkeys((names if search_scope == scope else []) + requested))
    namespace_mode = uses_m365_responses_namespace(agent)
    if not namespace_mode and (not names or len(wire) >= _MAX_TOOLS):
        return wire
    try:
        live = _live_definitions(agent)
    except Exception:  # health: allow BLE001 -- registry implementation can fail; retain original advertised tools only
        return wire
    # Independent loading policy exists before any search receipt, while the
    # original bounded disclosure rule still exposes only requested or matched names.
    if namespace_mode:
        agent._m365_namespace_loading = (scope, frozenset(live) - set(requested) - existing)
    if not names or len(wire) >= _MAX_TOOLS:
        return wire
    names = [name for name in names if name in live][:_MAX_NAMES]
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
    except Exception:  # health: allow BLE001 -- invalid or uncopyable schema provenance must deny dispatch without quoting untrusted data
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
    except Exception:  # health: allow BLE001 -- registry and schema-validator boundary; every failure denies tool execution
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
    provider_calls: tuple[tuple[str, str, str], ...] | None = None
    namespace_mode: bool = False

    def deny(self):
        return SentExposure(self.scope, self.generation, self.request_id, self.direct_names, (),
                            namespace_mode=self.namespace_mode)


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
    namespace_mode = uses_m365_responses_namespace(agent)
    for tool in api_kwargs.get("tools") or ():
        if namespace_mode and isinstance(tool, dict) and tool.get("type") == "namespace":
            ns = tool.get("name")
            for member in tool.get("tools") or ():
                if not isinstance(ns, str) or not isinstance(member, dict) or not isinstance(member.get("name"), str):
                    continue
                name = ns + "__" + member["name"]
                if not name.startswith("mcp__"):
                    continue
                if name not in independently_valid:
                    direct_names.add(name)
                if name in sent:
                    duplicates.add(name)
                sent[name] = member
            continue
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
            if name not in sent or name in duplicates:
                continue
            if namespace_mode:
                from agent.m365_responses_namespace import split_name

                _, leaf = split_name(name)
                fn = json.loads(definition)["function"]
                expected = {"type": "function", "name": leaf, "description": fn.get("description", ""),
                            "strict": fn.get("strict") is True, "parameters": fn.get("parameters", {})}
                member = dict(sent[name])
                deferred = member.pop("defer_loading", False)
                if not isinstance(deferred, bool) or _canonical(member) != _canonical(expected):
                    continue
            elif _canonical(sent[name]) != definition:
                continue
            matched.append((name, definition))
    return SentExposure(scope, generation, request_id, frozenset(direct_names), tuple(matched),
                        namespace_mode=namespace_mode)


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
    try:
        origin = (call_id, name, _canonical(args))
    except (TypeError, ValueError, RecursionError):
        return None, "Discovered MCP call arguments cannot be verified. No tool was invoked."
    if (definition is None or not call_id or snapshot.provider_calls is None
            or origin not in snapshot.provider_calls):
        return None, "Discovered MCP call was not admitted by its originating request. No tool was invoked."
    admission = DirectAdmission(snapshot.scope, snapshot.generation, name, call_id, definition, snapshot.request_id)
    error = validate_admitted_call(agent, admission, name, args, call_id)
    return (None, error) if error else (admission, None)


def _get(obj, field, default=None):
    return obj.get(field, default) if isinstance(obj, dict) else getattr(obj, field, default)


def _provider_call_records(snapshot, response):
    """Capture semantic JSON arguments and exact provider IDs, never mutable SDK objects."""
    try:
        if snapshot.namespace_mode:
            # Native Responses supplies namespace+member identities and explicit
            # provider call_id. Never infer a direct exposure from a bare name.
            from agent.m365_responses_namespace import arguments, split_name, _call_id

            output = _get(response, "output") or ()
            if not isinstance(output, (list, tuple)) or len(output) > 64:
                return None
            records, seen = [], set()
            for item in output:
                kind = _get(item, "type")
                if kind not in {"function_call", "tool_search_call"}:
                    continue
                cid = _call_id(_get(item, "call_id"))
                from agent.m365_responses_namespace import completed_item
                if cid in seen or not completed_item(response, item, kind):
                    return None
                seen.add(cid)
                if kind != "function_call":
                    continue
                ns, member = _get(item, "namespace"), _get(item, "name")
                if ns is None:
                    if member in snapshot.direct_names:
                        return None
                    continue
                name = f"{ns}__{member}"
                if split_name(name) != (ns, member):
                    return None
                if name in snapshot.direct_names:
                    records.append((cid, name, _canonical(arguments(_get(item, "arguments")))))
            return tuple(records)
        choices = _get(response, "choices")
        message = _get(choices[0], "message") if choices else response
        calls = _get(message, "tool_calls") or ()
        if not isinstance(calls, (list, tuple)) or len(calls) > 64:
            return None
        records, seen = [], set()
        for call in calls:
            fn = _get(call, "function") or call
            name = _get(fn, "name")
            cid = _get(call, "id")
            if cid in seen:
                return None
            seen.add(cid)
            if name not in snapshot.direct_names:
                continue
            raw = _get(fn, "arguments")
            if isinstance(raw, str):
                if len(raw) > _MAX_RESULT:
                    return None
                raw = json.loads(raw)
            if not isinstance(cid, str) or not cid or not isinstance(raw, dict):
                return None
            records.append((cid, name, _canonical(raw)))
        return tuple(records)
    except Exception:  # health: allow BLE001 -- SDK response properties may raise; malformed provider receipts must not authorize replay
        return None


def record_provider_response(snapshot, response):
    if snapshot is None:
        return None
    records = _provider_call_records(snapshot, response)
    return snapshot.deny() if records is None else replace(snapshot, provider_calls=records)


def verify_provider_response(snapshot, response):
    if snapshot is None:
        return None
    if snapshot.provider_calls is None or _provider_call_records(snapshot, response) != snapshot.provider_calls:
        return snapshot.deny()
    return snapshot

def prepare_request_surface(agent, tools_for_api, messages, resolve_overrides):
    """Apply direct discovery and consume local-only marker before a non-Responses send."""
    if tools_for_api is None:
        tools_for_api = agent.tools
    tools_for_api = expose_for_request(agent, tools_for_api, messages=messages)
    # The one place request_overrides are consumed: static /fast values are already pinned
    # in agent.request_overrides; auto/cold windows layer the fast override per request.
    request_overrides = resolve_overrides(agent)
    if agent.api_mode != "codex_responses":
        from agent.m365_responses_namespace import MARKER, M365NamespaceError
        extra_body = request_overrides.get("extra_body")
        if isinstance(extra_body, dict) and MARKER in extra_body:
            marker = extra_body[MARKER]
            if marker is not False:
                raise M365NamespaceError("M365 Responses namespace requires the Responses transport")
            # Even a disabled local marker is never part of a provider request.
            request_overrides = dict(request_overrides)
            remaining = {key: value for key, value in extra_body.items() if key != MARKER}
            if remaining:
                request_overrides["extra_body"] = remaining
            else:
                request_overrides.pop("extra_body", None)
    return tools_for_api, request_overrides


def adapt_execution_guidance(text: str) -> str:
    # Adapt only our own static persistence block, not user or tool text.
    # The rest of the execution, safety, and readback guidance is retained.
    start = text.index("<tool_persistence>")
    end = text.index("</tool_persistence>", start) + len("</tool_persistence>")
    return text[:start] + (
        "<tool_persistence>\n"
        "- Request a client tool when its result materially improves the answer.\n"
        "- Wait for the matching returned data, then decide whether another request is needed.\n"
        "- If a result is missing or ambiguous, report the uncertainty; do not replay an uncertain action.\n"
        "- Complete the stated task using returned data; verify actual external changes when required.\n"
        "</tool_persistence>"
    ) + text[end:]
