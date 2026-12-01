"""v0.7 回归：模型只接受默认 temperature 时的重试阶梯。

线上把模型换成 kimi-k2.6 后，仓库里三处固定 temperature 的调用（agent 对话循环、旧版校验、
视觉自检）每一步都被 400 "invalid temperature: only 1 is allowed for this model" 拒掉，
而旧的重试只会去掉 response_format。现在统一按 ai.fallback_body 的顺序降级。"""
from __future__ import annotations

import json

import pytest

from services import ai, streaming, vision

TEMP_MSG = '{"error":{"message":"invalid temperature: only 1 is allowed for this model"}}'
RF_MSG = '{"error":{"message":"response_format is not supported by this model"}}'


class _Resp:
    def __init__(self, status: int, text: str = "", payload=None, stream: bool = False):
        self.status_code = status
        self.text = text
        self._payload = payload
        self.headers = {"content-type": "text/event-stream" if stream else "application/json"}
        self.closed = False

    def json(self):
        return self._payload

    def close(self):
        self.closed = True


def _ok(payload):
    return _Resp(200, payload=payload)


def _fake_post(monkeypatch, module, decide):
    """decide(body) -> _Resp；并记录每次发出的请求体。"""
    bodies = []

    def post(url, headers=None, json=None, stream=None, timeout=None):
        bodies.append(dict(json))
        return decide(json)

    monkeypatch.setattr(module.requests, "post", post)
    return bodies


def _content(text):
    return {"choices": [{"message": {"content": text}}]}


@pytest.fixture(autouse=True)
def _fake_ai_env(monkeypatch):
    """这三处调用都先检查 key；测试里不读任何真实配置。"""
    monkeypatch.setenv("DEEPSEEK_API_KEY", "test-key")
    monkeypatch.setenv("DEEPSEEK_API_BASE", "https://example.invalid/v1")
    monkeypatch.setenv("DEEPSEEK_MODEL", "test-model")


class TestFallbackBodyOrder:
    def test_temperature_error_drops_temperature_first(self):
        dropped = set()
        body = ai.fallback_body({"temperature": 0.2, "response_format": {"type": "json_object"}}, TEMP_MSG, dropped)
        assert "temperature" not in body and body["response_format"] == {"type": "json_object"}
        body = ai.fallback_body({"temperature": 0.2, "response_format": {"type": "json_object"}}, RF_MSG, dropped)
        assert "temperature" not in body and "response_format" not in body
        assert ai.fallback_body({}, "", dropped) is None

    def test_generic_error_drops_response_format_first(self):
        dropped = set()
        body = ai.fallback_body({"temperature": 0.2, "response_format": {"type": "json_object"}}, RF_MSG, dropped)
        assert body["temperature"] == 0.2 and "response_format" not in body


class TestStreamingJson:
    def test_model_rejecting_temperature_still_gets_json(self, monkeypatch):
        def decide(body):
            if "temperature" in body:
                return _Resp(400, TEMP_MSG)
            return _ok(_content('{"ok": true}'))

        bodies = _fake_post(monkeypatch, streaming, decide)
        parsed, raw = streaming.stream_chat_json([{"role": "user", "content": "x"}], temperature=0.2)
        assert parsed == {"ok": True}
        assert len(bodies) == 2
        assert "temperature" not in bodies[1]
        assert bodies[1]["response_format"] == {"type": "json_object"}

    def test_generic_400_keeps_the_old_behaviour(self, monkeypatch):
        def decide(body):
            if "response_format" in body:
                return _Resp(400, RF_MSG)
            return _ok(_content('{"ok": true}'))

        bodies = _fake_post(monkeypatch, streaming, decide)
        parsed, _ = streaming.stream_chat_json([{"role": "user", "content": "x"}])
        assert parsed == {"ok": True}
        assert len(bodies) == 2 and bodies[1]["temperature"] == 0.25 and "response_format" not in bodies[1]

    def test_ladder_ends_with_both_dropped(self, monkeypatch):
        def decide(body):
            if "temperature" in body:
                return _Resp(400, TEMP_MSG)
            if "response_format" in body:
                return _Resp(400, RF_MSG)
            return _ok(_content('{"ok": true}'))

        bodies = _fake_post(monkeypatch, streaming, decide)
        assert streaming.stream_chat_json([{"role": "user", "content": "x"}])[0] == {"ok": True}
        assert len(bodies) == 3
        assert "temperature" not in bodies[2] and "response_format" not in bodies[2]

    def test_gives_up_after_the_ladder(self, monkeypatch):
        bodies = _fake_post(monkeypatch, streaming, lambda body: _Resp(400, TEMP_MSG))
        with pytest.raises(ai.AIServiceError, match="invalid temperature"):
            streaming.stream_chat_json([{"role": "user", "content": "x"}])
        assert len(bodies) == 3

    def test_non_retryable_status_is_not_retried(self, monkeypatch):
        bodies = _fake_post(monkeypatch, streaming, lambda body: _Resp(401, "bad key"))
        with pytest.raises(ai.AIServiceError, match="401"):
            streaming.stream_chat_json([{"role": "user", "content": "x"}])
        assert len(bodies) == 1

    def test_network_error_is_retried_once(self, monkeypatch):
        calls = []

        def post(url, headers=None, json=None, stream=None, timeout=None):
            calls.append(1)
            if len(calls) == 1:
                raise streaming.requests.RequestException("boom")
            return _ok(_content('{"ok": true}'))

        monkeypatch.setattr(streaming.requests, "post", post)
        assert streaming.stream_chat_json([{"role": "user", "content": "x"}])[0] == {"ok": True}
        assert len(calls) == 2


class TestOtherCallers:
    def test_call_deepseek_drops_temperature(self, monkeypatch):
        def decide(body):
            return _Resp(400, TEMP_MSG) if "temperature" in body else _ok({"ok": True})

        bodies = _fake_post(monkeypatch, ai, decide)
        assert ai._call_deepseek([{"role": "user", "content": "x"}]) == {"ok": True}
        assert len(bodies) == 2 and "temperature" not in bodies[1]

    def test_vision_post_chat_drops_temperature(self, monkeypatch):
        monkeypatch.setenv("DEEPSEEK_API_KEY", "k")
        monkeypatch.setenv("DEEPSEEK_API_BASE", "https://example.invalid/v1")
        monkeypatch.setenv("DEEPSEEK_MODEL", "vision-model")

        def decide(body):
            return _Resp(400, TEMP_MSG) if "temperature" in body else _ok(_content('{"issues": []}'))

        bodies = _fake_post(monkeypatch, vision, decide)
        assert vision._post_chat([{"role": "user", "content": "x"}]) == {"issues": []}
        assert len(bodies) == 2 and "temperature" not in bodies[1]
        assert bodies[1]["response_format"] == {"type": "json_object"}

    def test_vision_gives_up_with_last_error(self, monkeypatch):
        monkeypatch.setenv("DEEPSEEK_API_KEY", "k")
        monkeypatch.setenv("DEEPSEEK_API_BASE", "https://example.invalid/v1")
        bodies = _fake_post(monkeypatch, vision, lambda body: _Resp(400, TEMP_MSG))
        with pytest.raises(vision.VisionError, match="invalid temperature"):
            vision._post_chat([{"role": "user", "content": "x"}])
        assert len(bodies) == 3
        assert json.loads(json.dumps(bodies[0]["messages"]))  # 请求体保持可序列化


class TestEnvOverrides:
    """AI_TEMPERATURE / AI_MAX_TOKENS：把挑剔的模型钉在合法取值上（线上 kimi-k2.6 配 AI_TEMPERATURE=1）。"""

    def test_streaming_honours_overrides(self, monkeypatch):
        monkeypatch.setenv("AI_TEMPERATURE", "1")
        monkeypatch.setenv("AI_MAX_TOKENS", "9000")
        bodies = _fake_post(monkeypatch, streaming, lambda body: _ok(_content('{"ok": true}')))
        streaming.stream_chat_json([{"role": "user", "content": "x"}], temperature=0.2, max_tokens=4000)
        assert bodies[0]["temperature"] == 1.0 and bodies[0]["max_tokens"] == 9000

    def test_override_avoids_the_fallback_entirely(self, monkeypatch):
        monkeypatch.setenv("AI_TEMPERATURE", "1")

        def decide(body):
            # 只接受 1：与 kimi-k2.6 的真实行为一致
            return _Resp(400, TEMP_MSG) if body.get("temperature") != 1 else _ok(_content('{"ok": true}'))

        bodies = _fake_post(monkeypatch, streaming, decide)
        assert streaming.stream_chat_json([{"role": "user", "content": "x"}])[0] == {"ok": True}
        assert len(bodies) == 1 and bodies[0]["response_format"] == {"type": "json_object"}

    def test_call_deepseek_and_vision_honour_override(self, monkeypatch):
        monkeypatch.setenv("AI_TEMPERATURE", "0.5")
        monkeypatch.setenv("AI_MAX_TOKENS", "777")
        ai_bodies = _fake_post(monkeypatch, ai, lambda body: _ok({"ok": True}))
        ai._call_deepseek([{"role": "user", "content": "x"}])
        assert ai_bodies[0]["temperature"] == 0.5 and ai_bodies[0]["max_tokens"] == 777
        monkeypatch.setenv("DEEPSEEK_MODEL", "vision-model")
        vision_bodies = _fake_post(monkeypatch, vision, lambda body: _ok(_content('{"issues": []}')))
        vision._post_chat([{"role": "user", "content": "x"}], max_tokens=321)
        assert vision_bodies[0]["temperature"] == 0.5 and vision_bodies[0]["max_tokens"] == 321

    def test_malformed_override_falls_back_to_defaults(self, monkeypatch):
        monkeypatch.setenv("AI_TEMPERATURE", "warm")
        monkeypatch.setenv("AI_MAX_TOKENS", "lots")
        bodies = _fake_post(monkeypatch, streaming, lambda body: _ok(_content('{"ok": true}')))
        streaming.stream_chat_json([{"role": "user", "content": "x"}])
        assert bodies[0]["temperature"] == 0.25 and bodies[0]["max_tokens"] == 4000
        assert ai.env_number("AI_TEMPERATURE", 0.2) == 0.2 and ai.env_number("AI_MAX_TOKENS", 2500) == 2500
