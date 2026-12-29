"""M365 server 422 JSON and in-stream error envelopes are not retryable."""
import httpx
import pytest
from openai import APIError, UnprocessableEntityError

from agent.error_classifier import FailoverReason, classify_api_error
from agent.kanban_turn_recovery import should_recover_turn

MODEL = "m365-copilot-gpt62-sol-reasoning"
PROVIDER = "custom:m365-copilot"
URL = "http://127.0.0.1:51828/openai/v1/chat/completions"
REFUSAL = "M365 Copilot chose not to answer this request. Try rephrasing it."
UNCONFIRMED = "Microsoft Copilot disengaged from the turn; upstream teardown is unconfirmed. Do not retry this turn."

def error(code, message, mode):
    request = httpx.Request("POST", URL)
    body = {"message": message, "type": "invalid_request_error", "code": code}
    if mode == "sse_wrapped":
        return APIError(message, request, body={"error": body})
    if mode == "sse_bare":
        return APIError(message, request, body=body)
    if mode == "sse_message_only":
        return APIError(message, request, body=None)
    response = httpx.Response(422, request=request, json={"error": body})
    return UnprocessableEntityError(message, response=response, body={"error": body})

@pytest.mark.parametrize("mode", ["sse_wrapped", "sse_bare", "sse_message_only", "http422"])
@pytest.mark.parametrize("code,message", [("disengaged", REFUSAL), ("disengaged_unconfirmed", UNCONFIRMED)])
def test_m365_declined_turn_never_retries_or_falls_back(code, message, mode, monkeypatch):
    verdict = classify_api_error(error(code, message, mode), provider=PROVIDER, model=MODEL, base_url=URL)
    assert verdict.reason == FailoverReason.content_policy_blocked
    assert verdict.retryable is False
    assert verdict.should_fallback is False
    assert verdict.should_rotate_credential is False
    assert verdict.should_compress is False
    monkeypatch.setenv("HERMES_KANBAN_TURN_RECOVERY", "3")
    assert not should_recover_turn({"failed": True, "failure_retryable": verdict.retryable,
                                    "failure_reason": verdict.reason.value},
                                   attempt=0, task_id="test-worker")

@pytest.mark.parametrize("mode", ["sse_wrapped", "sse_bare", "http422"])
def test_m365_invalid_tool_arguments_are_terminal(mode):
    verdict = classify_api_error(error("invalid_tool_arguments", "arguments.urls: too many items", mode),
                                 provider=PROVIDER, model=MODEL, base_url=URL)
    assert verdict.reason == FailoverReason.terminal_m365_integration
    assert verdict.retryable is False
    assert verdict.should_fallback is False

@pytest.mark.parametrize("code", [
    "turn_timeout", "upstream_teardown_unconfirmed", "turn_unsettled",
    "credential_context_changed", "upstream_error", "thread_outcome_unknown",
])
def test_m365_uncertain_turn_never_retries_or_requeues(code):
    from hermes_cli.turn_exit import turn_exit_code
    verdict = classify_api_error(error(code, "Native outcome requires reconciliation", "sse_wrapped"),
                                 provider=PROVIDER, model=MODEL, base_url=URL)
    assert verdict.reason.value == "provider_outcome_unknown"
    assert verdict.retryable is False
    assert verdict.should_fallback is False
    assert turn_exit_code({"failed": True, "failure_reason": verdict.reason.value,
                           "failure_retryable": False}, kanban_worker=True) == 81


def test_generic_nonretryable_format_keeps_parent_exit_contract():
    from hermes_cli.turn_exit import turn_exit_code
    assert turn_exit_code({"failed": True, "failure_reason": "format_error",
                           "failure_retryable": False}, kanban_worker=True) == 1


def test_other_custom_provider_disengaged_code_not_reinterpreted():
    verdict = classify_api_error(error("disengaged", REFUSAL, "sse_wrapped"),
                                 provider="custom:other", model="other", base_url="https://example.invalid/v1")
    assert verdict.reason != FailoverReason.content_policy_blocked

def test_m365_transient_server_error_still_retryable():
    request = httpx.Request("POST", URL)
    verdict = classify_api_error(APIError("temporary outage", request, body=None),
                                 provider=PROVIDER, model=MODEL, base_url=URL)
    assert verdict.retryable is True

def test_web_extract_explicit_url_batch_contract():
    from tools.web_tools import WEB_EXTRACT_SCHEMA
    schema = WEB_EXTRACT_SCHEMA["parameters"]["properties"]["urls"]
    assert schema["maxItems"] == 5
    assert "at most 5" in schema["description"].lower()
    assert "batch" in WEB_EXTRACT_SCHEMA["description"].lower()

@pytest.mark.parametrize("mode", ["sse_wrapped", "sse_bare", "sse_message_only", "http422"])
@pytest.mark.parametrize("provider", [PROVIDER, "custom:m365-planner", "custom"])
def test_m365_client_plan_error_never_retries_or_falls_back(mode, provider, monkeypatch):
    verdict = classify_api_error(error("invalid_client_plan", "Planner output was not a valid authorized action or answer; no action released.", mode),
                                 provider=provider, model=MODEL, base_url=URL)
    assert verdict.reason == FailoverReason.terminal_m365_integration
    assert verdict.retryable is False
    assert verdict.should_fallback is False
    assert verdict.should_rotate_credential is False
    monkeypatch.setenv("HERMES_KANBAN_TURN_RECOVERY", "3")
    assert not should_recover_turn({"failed": True, "failure_retryable": verdict.retryable,
                                    "failure_reason": verdict.reason.value},
                                   attempt=0, task_id="test-worker")


def test_m365_client_plan_error_not_reinterpreted_for_remote_similarly_named_model():
    verdict = classify_api_error(error("invalid_client_plan", "Planner output invalid", "http422"),
                                 provider="custom:other", model=MODEL, base_url="https://example.invalid/v1")
    assert verdict.reason != FailoverReason.terminal_m365_integration

@pytest.mark.parametrize("url", ["http://127.0.0.1:8080/v1/chat/completions//", "http://127.0.0.1:8080/v1//"])
def test_m365_client_plan_error_rejects_nonexact_local_path(url):
    verdict = classify_api_error(error("invalid_client_plan", "Planner output invalid", "http422"),
                                 provider="custom:local", model=MODEL, base_url=url)
    assert verdict.reason != FailoverReason.terminal_m365_integration
