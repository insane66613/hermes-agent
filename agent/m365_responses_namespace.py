"""Explicit, local M365 Responses namespace contract (not a provider fallback).

Translate only authorized client functions. Native search output is an exact,
committed local tool receipt intersected with the actual offered schema catalog.
"""
from __future__ import annotations

import copy
import hashlib
import json
import re
from types import SimpleNamespace

MARKER = "m365_responses_namespace"
_MAX = 65536
_COMPONENT = re.compile(r"[A-Za-z0-9_-]{1,128}\Z")
_CALL_ID = re.compile(r"[A-Za-z0-9_-]{1,64}\Z")
_SEARCH = "tool_search"


class M365NamespaceError(ValueError):
    """Terminal local namespace validation; never re-dispatch affected request."""


def _get(obj, name, default=None):
    return obj.get(name, default) if isinstance(obj, dict) else getattr(obj, name, default)


def _digest(value):
    return hashlib.sha256(value.encode("utf-8")).hexdigest()


def _unique_object(pairs):
    value = {}
    for key, item in pairs:
        if key in value:
            raise M365NamespaceError("Duplicate JSON argument key")
        value[key] = item
    return value


def arguments(raw):
    if isinstance(raw, str):
        if len(raw) > _MAX:
            raise M365NamespaceError("Namespace arguments exceed bound")
        raw = json.loads(raw, object_pairs_hook=_unique_object,
                         parse_constant=lambda _: (_ for _ in ()).throw(M365NamespaceError("Invalid JSON number")))
    if not isinstance(raw, dict):
        raise M365NamespaceError("Namespace call arguments must be a JSON object")
    if len(json.dumps(raw, ensure_ascii=True, allow_nan=False)) > _MAX:
        raise M365NamespaceError("Namespace arguments exceed bound")
    return raw


def _call_id(value):
    if not isinstance(value, str) or not _CALL_ID.fullmatch(value):
        raise M365NamespaceError("Missing or invalid exact namespace call ID")
    return value


def split_name(name):
    if not isinstance(name, str) or not name.startswith("mcp__"):
        return None, name
    parts = name.split("__", 2)
    if len(parts) != 3 or not all(_COMPONENT.fullmatch(p) for p in parts[1:]):
        raise M365NamespaceError("Invalid exact MCP namespace identity")
    return "mcp__" + parts[1], parts[2]


def consume_marker(overrides, model, base):
    """Remove explicit client-only flag without mutating stored config."""
    from agent.m365_direct_discovery import is_m365_client_relay_endpoint

    overrides = dict(overrides or {})
    extra = overrides.get("extra_body")
    if not isinstance(extra, dict) or MARKER not in extra:
        return overrides, False
    extra = dict(extra)
    enabled = extra.pop(MARKER)
    if not isinstance(enabled, bool):
        raise M365NamespaceError("M365 Responses namespace marker must be boolean")
    if extra:
        overrides["extra_body"] = extra
    else:
        overrides.pop("extra_body", None)
    if enabled:
        if not is_m365_client_relay_endpoint(model, base):
            raise M365NamespaceError("M365 Responses namespace requires a loopback M365 route")
        # SDK extra_body merges after all typed-field sanitization. Never let a
        # second body override the exact allowlisted catalog or history.
        permissible = {"m365_client_planner", "m365_max_tool_rounds", "m365_max_tool_calls",
                       "m365_max_identical_calls", "m365_sse_heartbeat"}
        if set(extra) - permissible or set(overrides) & {
            "tools", "input", "tool_choice", "parallel_tool_calls", "previous_response_id",
            "store", "context_management",
        }:
            raise M365NamespaceError("M365 namespace request cannot override authorized tools, history, or routing")
    return overrides, enabled


def definition_digest(definition):
    """Bind full authorized Responses-visible definition with type-aware JSON."""
    fn = definition.get("function")
    if fn is not None:
        definition = {"type": "function", "name": fn["name"],
                      "description": fn.get("description", ""),
                      "strict": fn.get("strict") is True, "parameters": fn.get("parameters", {})}
    return _digest(json.dumps(definition, sort_keys=True, separators=(",", ":"),
                              ensure_ascii=True, allow_nan=False))


def completed_item(response, item, kind):
    """SDK function item id/status are optional; exact call_id is required."""
    if _get(response, "status") != "completed":
        return False
    status = _get(item, "status")
    return status in (None, "completed") if kind == "function_call" else status == "completed"


def _wire_catalog(tools, deferred=frozenset()):
    definitions, groups, wire = {}, {}, []
    for tool in tools or ():
        if not isinstance(tool, dict) or tool.get("type") != "function":
            raise M365NamespaceError("M365 namespace allows only exact client functions")
        name = tool.get("name")
        if not isinstance(name, str) or len(name) > 259 or name in definitions:
            raise M365NamespaceError("Invalid or duplicate offered M365 function identity")
        if not isinstance(tool.get("parameters"), dict):
            raise M365NamespaceError("Invalid offered M365 function schema")
        ns, member = split_name(name)
        if ns is None and not _COMPONENT.fullmatch(name):
            raise M365NamespaceError("Invalid offered flat M365 function")
        if name == _SEARCH:
            wire.append({"type": "tool_search", "execution": "client",
                         "description": tool["description"], "parameters": copy.deepcopy(tool["parameters"])})
        elif ns:
            if len(ns) > 128:
                raise M365NamespaceError("M365 namespace name exceeds bound")
            if ns not in groups:
                groups[ns] = {"type": "namespace", "name": ns, "description": "", "tools": []}
                wire.append(groups[ns])
            item = copy.deepcopy(tool)
            item["name"] = member
            if name in deferred:
                item["defer_loading"] = True
            groups[ns]["tools"].append(item)
        else:
            wire.append(copy.deepcopy(tool))
        definitions[name] = copy.deepcopy(tool)
    if len(definitions) > 20:
        raise M365NamespaceError("M365 namespace catalog exceeds 20 tools")
    return wire, definitions


def _raw_history(messages):
    """Check exact ids before the generic adapter can repair/clamp duplicates."""
    calls, finished = {}, set()
    for message in messages or ():
        if not isinstance(message, dict):
            raise M365NamespaceError("Invalid namespace history message")
        native = {"tool_search_call", "tool_search_output"}
        content = message.get("content")
        if message.get("type") in native or (isinstance(content, list) and any(
                isinstance(part, dict) and part.get("type") in native for part in content)):
            raise M365NamespaceError("Unproved native search history cannot be replayed")
        for call in message.get("tool_calls") or ():
            if not isinstance(call, dict) or call.get("type") in native:
                raise M365NamespaceError("Unproved native search call cannot be replayed")
            cid = _call_id(call.get("id"))
            if call.get("call_id") not in (None, cid) or cid in calls:
                raise M365NamespaceError("Duplicate or changed namespace call ID")
            fn = call.get("function") or {}
            name = fn.get("name")
            if not isinstance(name, str):
                raise M365NamespaceError("Missing exact namespace history function")
            calls[cid] = (name, arguments(fn.get("arguments")))
        if message.get("role") == "tool":
            cid = _call_id(message.get("tool_call_id"))
            if cid not in calls or cid in finished:
                raise M365NamespaceError("Orphaned or duplicate namespace receipt")
            finished.add(cid)
    if set(calls) != finished:
        raise M365NamespaceError("Incomplete namespace call receipt history")
    return calls


class NamespaceRequest:
    """One immutable wire snapshot per transport build, then exact re-preflight."""

    def __init__(self, messages, committed_searches=None, deferred_names=None):
        self.history = _raw_history(messages)
        self.committed_searches = copy.deepcopy(committed_searches or {})
        self.deferred_names = frozenset(deferred_names or ())
        if any(not isinstance(name, str) or split_name(name)[0] is None for name in self.deferred_names):
            raise M365NamespaceError("Invalid independently scoped M365 deferred identity")
        self.unlocked = frozenset()
        self.original = None
        self.wire = None
        self.definitions = {}

    def pin(self, kwargs):
        self.original = copy.deepcopy(kwargs)

    def transform(self, base):
        tools = base.get("tools") or []
        _, definitions = _wire_catalog(tools)
        names = set(definitions)
        calls, results, emitted, search_args = {}, set(), set(), {}
        transformed = []
        for item in base["input"]:
            item = copy.deepcopy(item)
            kind = item.get("type")
            if kind in {"tool_search_call", "tool_search_output"}:
                raise M365NamespaceError("Unproved native search history cannot be replayed")
            if kind == "function_call":
                cid = _call_id(item.get("call_id"))
                name = item.get("name")
                args = arguments(item.get("arguments"))
                if cid in calls or self.history.get(cid) != (name, args) or name not in names:
                    raise M365NamespaceError("Namespace replay call does not match exact currently offered function and arguments")
                if name in self.deferred_names and name not in emitted:
                    raise M365NamespaceError("Deferred namespace call precedes its committed search receipt")
                calls[cid] = name
                if name == _SEARCH:
                    search_args[cid] = args
                    item = {"type": "tool_search_call", "execution": "client", "status": "completed",
                            "call_id": cid, "arguments": args}
                else:
                    ns, member = split_name(name)
                    if ns:
                        item.update(namespace=ns, name=member)
            elif kind == "function_call_output":
                cid = _call_id(item.get("call_id"))
                if cid not in calls or cid in results:
                    raise M365NamespaceError("Namespace replay receipt has no exact call")
                results.add(cid)
                if calls[cid] == _SEARCH:
                    proof = self.committed_searches.get(cid)
                    output = item.get("output")
                    if (not isinstance(output, str) or not proof or proof[0] != _digest(output)
                            or len(proof) != 3 or proof[2] != json.dumps(search_args[cid], sort_keys=True,
                                                                     separators=(",", ":"), ensure_ascii=True,
                                                                     allow_nan=False)):
                        raise M365NamespaceError("Native search replay lacks exact committed local receipt")
                    if not isinstance(proof[1], dict):
                        raise M365NamespaceError("Native search replay lacks committed schema bindings")
                    found = []
                    for name, digest in proof[1].items():
                        if name not in definitions or name not in self.deferred_names:
                            continue
                        definition = definitions[name]
                        if definition_digest(definition) != digest:
                            raise M365NamespaceError("Native search receipt schema changed")
                        found.append(definition)
                    found_names = {tool["name"] for tool in found}
                    wire_found, _ = _wire_catalog(found, found_names)
                    emitted.update(found_names)
                    item = {"type": "tool_search_output", "execution": "client", "status": "completed",
                            "call_id": cid, "tools": wire_found}
            transformed.append(item)
        if set(calls) != results or set(calls) != set(self.history):
            raise M365NamespaceError("Namespace replay lost an exact call or receipt")
        deferred = self.deferred_names.intersection(definitions)
        wire_tools, definitions = _wire_catalog(tools, deferred)
        if deferred and _SEARCH not in definitions:
            raise M365NamespaceError("Deferred namespace tools require authorized native search")
        out = copy.deepcopy(base)
        out["input"] = transformed
        if wire_tools:
            out["tools"] = wire_tools
            out["parallel_tool_calls"] = False
        self.definitions = definitions
        self.unlocked = frozenset(emitted)
        self.wire = copy.deepcopy(out)
        return out

    def repeated(self, value, allow_stream):
        if self.wire is None:
            return None
        # A previously transformed request must remain exactly the authorized
        # snapshot. Only SDK's explicitly allowed stream flag can be added.
        candidate = copy.deepcopy(value)
        if "stream" in candidate and "stream" not in self.wire:
            if not allow_stream or candidate.pop("stream") is not True:
                raise M365NamespaceError("Invalid namespace stream option")
        if candidate != self.wire:
            raise M365NamespaceError("M365 namespace request changed after preflight")
        return copy.deepcopy(value)

    def normalize(self, response):
        output = getattr(response, "output", None)
        if not isinstance(output, list):
            return response
        converted, seen, seen_items = [], set(), set()
        for item in output:
            kind = _get(item, "type")
            if kind not in {"function_call", "tool_search_call"}:
                if kind in {"custom_tool_call", "tool_call", "tool_search_output"}:
                    raise M365NamespaceError("Unsupported M365 namespace tool call")
                converted.append(item)
                continue
            if not completed_item(response, item, kind):
                raise M365NamespaceError("Incomplete namespace tool call")
            cid = _call_id(_get(item, "call_id"))
            if cid in seen or cid in self.history:
                raise M365NamespaceError("Duplicate namespace response call ID")
            seen.add(cid)
            iid = _get(item, "id")
            if iid is not None or kind == "tool_search_call":
                if not isinstance(iid, str) or not _CALL_ID.fullmatch(iid) or iid in seen_items:
                    raise M365NamespaceError("Missing or duplicate namespace response item ID")
                seen_items.add(iid)
            if kind == "tool_search_call":
                if _get(item, "execution") != "client" or _SEARCH not in self.definitions:
                    raise M365NamespaceError("Native search must be explicitly offered for client execution")
                name = _SEARCH
            else:
                member, ns = _get(item, "name"), _get(item, "namespace")
                if ns is not None:
                    name = f"{ns}__{member}"
                    if split_name(name) != (ns, member) or name not in self.definitions:
                        raise M365NamespaceError("Unknown or unoffered namespace function")
                else:
                    name = member
                    if name == _SEARCH or not isinstance(name, str) or name not in self.definitions or split_name(name)[0]:
                        raise M365NamespaceError("Function not offered at that exact namespace identity")
            if name in self.deferred_names and name not in self.unlocked:
                raise M365NamespaceError("Deferred namespace tool has no committed search receipt")
            raw = _get(item, "arguments")
            args = arguments(raw)
            if kind == "tool_search_call" and not isinstance(raw, dict):
                raise M365NamespaceError("Native search arguments must be an object")
            if kind == "tool_search_call" or split_name(name)[0] is not None:
                from agent.m365_direct_discovery import _contained_schema
                from jsonschema.validators import validator_for

                schema = self.definitions[name]["parameters"]
                # Never resolve references from a provider-controlled proposal.
                if not _contained_schema(schema):
                    raise M365NamespaceError("Namespace client schema contains unsupported references")
                validator = validator_for(schema)
                validator.check_schema(schema)
                if not validator(schema).is_valid(args):
                    raise M365NamespaceError("Namespace call arguments violate exact offered schema")
            converted.append(SimpleNamespace(type="function_call", name=name, call_id=cid,
                                             id=_get(item, "id"), status="completed",
                                             arguments=json.dumps(args, ensure_ascii=False, allow_nan=False)))
        proxy = copy.copy(response)
        proxy.output = converted
        return proxy
