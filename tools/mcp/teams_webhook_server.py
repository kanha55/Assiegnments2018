#!/usr/bin/env python3
"""Minimal MCP server for posting messages to Microsoft Teams webhooks.

The server intentionally depends only on Python's standard library so it can be
used from Cursor's project-local MCP config without installing packages.
"""

from __future__ import annotations

import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, BinaryIO, Dict, Iterable, Optional


SERVER_NAME = "teams-webhook"
SERVER_VERSION = "0.1.0"
PROTOCOL_VERSION = "2024-11-05"
TOOL_NAME = "post_teams_message"


JsonObject = Dict[str, Any]


class JsonRpcTransport:
    """Read and write JSON-RPC messages using MCP stdio framing."""

    def __init__(self, stdin: BinaryIO, stdout: BinaryIO) -> None:
        self.stdin = stdin
        self.stdout = stdout
        self.framing = "line"

    def read_messages(self) -> Iterable[JsonObject]:
        while True:
            line = self.stdin.readline()
            if not line:
                return

            stripped = line.strip()
            if not stripped:
                continue

            if line.lower().startswith(b"content-length:"):
                self.framing = "headers"
                try:
                    body = self._read_header_framed_body(line)
                except ValueError as exc:
                    log(str(exc))
                    continue
            else:
                self.framing = "line"
                body = stripped

            try:
                message = json.loads(body.decode("utf-8"))
            except json.JSONDecodeError as exc:
                log(f"Invalid JSON-RPC message: {exc}")
                continue

            if isinstance(message, dict):
                yield message
            else:
                log("Ignoring non-object JSON-RPC message")

    def write_message(self, message: Optional[JsonObject]) -> None:
        if message is None:
            return

        payload = json.dumps(message, separators=(",", ":")).encode("utf-8")
        if self.framing == "headers":
            self.stdout.write(
                b"Content-Length: "
                + str(len(payload)).encode("ascii")
                + b"\r\n\r\n"
                + payload
            )
        else:
            self.stdout.write(payload + b"\n")
        self.stdout.flush()

    def _read_header_framed_body(self, first_line: bytes) -> bytes:
        content_length = parse_content_length(first_line)
        while True:
            header = self.stdin.readline()
            if not header or header in (b"\r\n", b"\n"):
                break
            if header.lower().startswith(b"content-length:"):
                content_length = parse_content_length(header)

        if content_length <= 0:
            raise ValueError("Missing Content-Length header")

        return self.stdin.read(content_length)


def parse_content_length(header: bytes) -> int:
    try:
        return int(header.split(b":", 1)[1].strip())
    except (IndexError, ValueError) as exc:
        raise ValueError(f"Invalid Content-Length header: {header!r}") from exc


def log(message: str) -> None:
    print(f"[{SERVER_NAME}] {message}", file=sys.stderr, flush=True)


def jsonrpc_result(request_id: Any, result: JsonObject) -> JsonObject:
    return {"jsonrpc": "2.0", "id": request_id, "result": result}


def jsonrpc_error(request_id: Any, code: int, message: str) -> JsonObject:
    return {
        "jsonrpc": "2.0",
        "id": request_id,
        "error": {"code": code, "message": message},
    }


def tool_result(text: str, is_error: bool = False) -> JsonObject:
    return {"content": [{"type": "text", "text": text}], "isError": is_error}


def handle_message(message: JsonObject) -> Optional[JsonObject]:
    method = message.get("method")
    request_id = message.get("id")
    is_notification = "id" not in message

    try:
        if method == "initialize":
            return jsonrpc_result(request_id, initialize_result(message.get("params", {})))
        if method == "ping":
            return jsonrpc_result(request_id, {})
        if method == "tools/list":
            return jsonrpc_result(request_id, {"tools": [teams_tool_definition()]})
        if method == "tools/call":
            return jsonrpc_result(request_id, call_tool(message.get("params", {})))
        if method in {"notifications/initialized", "notifications/cancelled"}:
            return None
        if method == "shutdown":
            return jsonrpc_result(request_id, {})

        if is_notification:
            log(f"Ignoring unsupported notification: {method}")
            return None
        return jsonrpc_error(request_id, -32601, f"Method not found: {method}")
    except Exception as exc:  # Keep protocol errors visible to the MCP client.
        log(f"Unhandled error while processing {method}: {exc}")
        if is_notification:
            return None
        return jsonrpc_error(request_id, -32603, "Internal error")


def initialize_result(params: JsonObject) -> JsonObject:
    requested_protocol = params.get("protocolVersion")
    return {
        "protocolVersion": requested_protocol or PROTOCOL_VERSION,
        "capabilities": {"tools": {}},
        "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
    }


def teams_tool_definition() -> JsonObject:
    return {
        "name": TOOL_NAME,
        "description": "Post a plain-text or Markdown message to a Microsoft Teams webhook.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "text": {
                    "type": "string",
                    "description": "Message body to post to Teams. Teams supports a subset of Markdown.",
                },
                "title": {
                    "type": "string",
                    "description": "Optional bold heading added above the message body.",
                },
            },
            "required": ["text"],
            "additionalProperties": False,
        },
    }


def call_tool(params: JsonObject) -> JsonObject:
    name = params.get("name")
    arguments = params.get("arguments") or {}

    if name != TOOL_NAME:
        return tool_result(f"Unknown tool: {name}", is_error=True)
    if not isinstance(arguments, dict):
        return tool_result("Tool arguments must be an object.", is_error=True)

    text = arguments.get("text")
    title = arguments.get("title")
    if not isinstance(text, str) or not text.strip():
        return tool_result("The 'text' argument is required and must be a non-empty string.", is_error=True)
    if title is not None and not isinstance(title, str):
        return tool_result("The 'title' argument must be a string when provided.", is_error=True)

    webhook_url = get_webhook_url()
    if webhook_url is None:
        return tool_result(
            "TEAMS_WEBHOOK_URL is not set. Configure it in the environment that starts Cursor/MCP.",
            is_error=True,
        )

    valid_url_error = validate_webhook_url(webhook_url)
    if valid_url_error is not None:
        return tool_result(valid_url_error, is_error=True)

    message_text = text.strip()
    if title and title.strip():
        message_text = f"**{title.strip()}**\n\n{message_text}"

    return post_to_teams(webhook_url, {"text": message_text})


def get_webhook_url() -> Optional[str]:
    webhook_url = os.environ.get("TEAMS_WEBHOOK_URL", "").strip()
    if webhook_url:
        return webhook_url

    webhook_url_file = os.environ.get("TEAMS_WEBHOOK_URL_FILE", "").strip()
    if not webhook_url_file:
        return None

    try:
        with open(webhook_url_file, "r", encoding="utf-8") as handle:
            return handle.read().strip() or None
    except OSError as exc:
        log(f"Unable to read TEAMS_WEBHOOK_URL_FILE: {exc}")
        return None


def validate_webhook_url(webhook_url: str) -> Optional[str]:
    parsed = urllib.parse.urlparse(webhook_url)
    if parsed.scheme != "https" or not parsed.netloc:
        return "TEAMS_WEBHOOK_URL must be a valid HTTPS URL."
    return None


def post_to_teams(webhook_url: str, payload: JsonObject) -> JsonObject:
    timeout = get_timeout_seconds()
    data = json.dumps(payload).encode("utf-8")
    request = urllib.request.Request(
        webhook_url,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            status = response.getcode()
            body = response.read(512).decode("utf-8", errors="replace").strip()
    except urllib.error.HTTPError as exc:
        body = exc.read(512).decode("utf-8", errors="replace").strip()
        detail = f": {body}" if body else ""
        return tool_result(f"Teams webhook returned HTTP {exc.code}{detail}", is_error=True)
    except urllib.error.URLError as exc:
        return tool_result(f"Failed to post to Teams webhook: {exc.reason}", is_error=True)
    except TimeoutError:
        return tool_result("Timed out while posting to Teams webhook.", is_error=True)

    if status < 200 or status >= 300:
        detail = f": {body}" if body else ""
        return tool_result(f"Teams webhook returned HTTP {status}{detail}", is_error=True)

    return tool_result("Posted message to Microsoft Teams.")


def get_timeout_seconds() -> float:
    raw_timeout = os.environ.get("TEAMS_WEBHOOK_TIMEOUT_SECONDS", "").strip()
    if not raw_timeout:
        return 10.0

    try:
        timeout = float(raw_timeout)
    except ValueError:
        log("Ignoring invalid TEAMS_WEBHOOK_TIMEOUT_SECONDS value")
        return 10.0

    return max(1.0, min(timeout, 60.0))


def main() -> int:
    transport = JsonRpcTransport(sys.stdin.buffer, sys.stdout.buffer)
    for message in transport.read_messages():
        response = handle_message(message)
        transport.write_message(response)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
