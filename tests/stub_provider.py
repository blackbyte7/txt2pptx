"""A local HTTP server that answers like the Anthropic and OpenAI streaming APIs and records the requests."""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator
from contextlib import contextmanager
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any


class StubProvider:
    def __init__(self) -> None:
        self.requests: list[tuple[str, dict[str, Any]]] = []
        self.answer = "{}"
        self.stop_reason = "end_turn"
        self.status = 200
        self.url = ""

    def reply(self, path: str) -> list[tuple[str | None, Any]]:
        if path.endswith("/messages"):
            return self._anthropic()
        if path.endswith("/chat/completions"):
            return self._chat_completions()
        return self._responses()

    def _anthropic(self) -> list[tuple[str | None, Any]]:
        message = {
            "id": "msg_1", "type": "message", "role": "assistant", "model": "stub", "content": [],
            "stop_reason": None, "stop_sequence": None, "usage": {"input_tokens": 100, "output_tokens": 1},
        }  # fmt: skip
        events: list[dict[str, Any]] = [
            {"type": "message_start", "message": message},
            {"type": "content_block_start", "index": 0, "content_block": {"type": "text", "text": ""}},
        ]
        for start in range(0, len(self.answer), 200):
            delta = {"type": "text_delta", "text": self.answer[start : start + 200]}
            events.append({"type": "content_block_delta", "index": 0, "delta": delta})
        events += [
            {"type": "content_block_stop", "index": 0},
            {
                "type": "message_delta",
                "delta": {"stop_reason": self.stop_reason, "stop_sequence": None},
                "usage": {"input_tokens": 100, "output_tokens": 50},  # cumulative, like the real API
            },
            {"type": "message_stop"},
        ]
        return [(event["type"], event) for event in events]

    def _chat_completions(self) -> list[tuple[str | None, Any]]:
        base = {"id": "c1", "object": "chat.completion.chunk", "created": 1, "model": "stub"}
        finish = "length" if self.stop_reason == "max_tokens" else "stop"
        usage = {"prompt_tokens": 100, "completion_tokens": 50, "total_tokens": 150}
        chunks = [
            {**base, "choices": [{"index": 0, "delta": {"role": "assistant", "content": self.answer}}]},
            {**base, "choices": [{"index": 0, "delta": {}, "finish_reason": finish}]},
            {**base, "choices": [], "usage": usage},
        ]
        return [*((None, chunk) for chunk in chunks), (None, "[DONE]")]

    def _responses(self) -> list[tuple[str | None, Any]]:
        truncated = self.stop_reason == "max_tokens"
        part = {"type": "output_text", "text": self.answer, "annotations": []}
        item = {"type": "message", "id": "m1", "status": "completed", "role": "assistant", "content": [part]}
        response = {
            "id": "resp_1", "object": "response", "created_at": 1, "model": "stub", "output": [],
            "status": "in_progress", "parallel_tool_calls": True, "tool_choice": "auto", "tools": [],
            "error": None, "incomplete_details": None, "instructions": None, "metadata": {},
            "temperature": None, "top_p": None,
        }  # fmt: skip
        done = {
            **response, "output": [item], "status": "incomplete" if truncated else "completed",
            "incomplete_details": {"reason": "max_output_tokens"} if truncated else None,
            "usage": {"input_tokens": 100, "output_tokens": 50, "total_tokens": 150,
                      "input_tokens_details": {"cached_tokens": 0},
                      "output_tokens_details": {"reasoning_tokens": 0}},
        }  # fmt: skip
        where = {"item_id": "m1", "output_index": 0, "content_index": 0}
        empty = {**part, "text": ""}
        events: list[dict[str, Any]] = [
            {"type": "response.created", "response": response},
            {"type": "response.output_item.added", "output_index": 0, "item": {**item, "content": []}},
            {"type": "response.content_part.added", **where, "part": empty},
            {"type": "response.output_text.delta", **where, "delta": self.answer, "logprobs": []},
            {"type": "response.output_text.done", **where, "text": self.answer, "logprobs": []},
            {"type": "response.content_part.done", **where, "part": part},
            {"type": "response.output_item.done", "output_index": 0, "item": item},
            {"type": "response.incomplete" if truncated else "response.completed", "response": done},
        ]
        return [(e["type"], {**e, "sequence_number": i}) for i, e in enumerate(events)]


@contextmanager
def stub_provider() -> Iterator[StubProvider]:
    stub = StubProvider()

    class Handler(BaseHTTPRequestHandler):
        def do_POST(self) -> None:
            body = json.loads(self.rfile.read(int(self.headers["content-length"])))
            stub.requests.append((self.path, body))
            if stub.status != 200:
                data = json.dumps(
                    {"type": "error", "error": {"type": "x", "message": "stub says no"}}
                ).encode()
                self._send(stub.status, "application/json", data)
                return
            lines = []
            for name, payload in stub.reply(self.path):
                text = payload if isinstance(payload, str) else json.dumps(payload)
                lines.append((f"event: {name}\n" if name else "") + f"data: {text}\n\n")
            self._send(200, "text/event-stream", "".join(lines).encode())

        def _send(self, status: int, content_type: str, data: bytes) -> None:
            self.send_response(status)
            self.send_header("content-type", content_type)
            self.send_header("content-length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def log_message(self, *_: Any) -> None:
            pass

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    stub.url = f"http://127.0.0.1:{server.server_port}"
    try:
        yield stub
    finally:
        server.shutdown()
        server.server_close()
