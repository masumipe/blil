"""Hermes Chat — mobile-friendly LLM chat UI backed by the Hermes Agent.

- Login (initial admin/admin, changeable password), HTTP-only session cookie.
- Streaming chat via `hermes chat --oneshot --format stream-json` subprocess.
- Multi-turn: client keeps the Hermes session_id and sends it back (--resume).
- MCP tools (BLIL data + Legal connector) are available inside every turn
  because the turns run through the real Hermes Agent.

Run:  python app.py   (serves on 0.0.0.0:7676)
"""
from __future__ import annotations

import asyncio
import hashlib
import json
import os
import secrets
import tempfile
import time
from pathlib import Path

from fastapi import FastAPI, Request, Response
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse

APP_DIR = Path(__file__).resolve().parent
USERS_FILE = APP_DIR / "users.json"
STATIC_INDEX = APP_DIR / "static" / "index.html"

HERMES_EXE = os.environ.get(
    "HERMES_CHAT_EXE",
    r"C:\Users\Administrator\AppData\Local\hermes\hermes-agent\.hermes\bin\hermes.exe",
)
HERMES_PROVIDER = os.environ.get("HERMES_CHAT_PROVIDER", "lmstudio")
HERMES_TIMEOUT = int(os.environ.get("HERMES_CHAT_TIMEOUT", "600"))
MAX_CONCURRENT = int(os.environ.get("HERMES_CHAT_MAX_CONCURRENT", "3"))
PORT = int(os.environ.get("HERMES_CHAT_PORT", "7676"))

app = FastAPI(title="Hermes Chat", docs_url=None, redoc_url=None)

_sessions: dict[str, dict] = {}  # token -> {"user": str, "expires": float}
SESSION_TTL = 60 * 60 * 24 * 7  # 7 days
_sem = asyncio.Semaphore(MAX_CONCURRENT)


# --------------------------------------------------------------------------- #
# Users / auth
# --------------------------------------------------------------------------- #
def _hash(password: str, salt: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt), 200_000).hex()


def _load_users() -> dict:
    if USERS_FILE.exists():
        try:
            return json.loads(USERS_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    # Seed initial admin/admin
    salt = secrets.token_hex(16)
    users = {"admin": {"salt": salt, "hash": _hash("admin", salt)}}
    USERS_FILE.write_text(json.dumps(users, indent=2), encoding="utf-8")
    return users


def _save_users(users: dict) -> None:
    USERS_FILE.write_text(json.dumps(users, indent=2), encoding="utf-8")


def _current_user(request: Request) -> str | None:
    token = request.cookies.get("chat_session", "")
    rec = _sessions.get(token)
    if not rec:
        return None
    if rec["expires"] < time.time():
        _sessions.pop(token, None)
        return None
    return rec["user"]


def _require_user(request: Request) -> str | None:
    return _current_user(request)


# --------------------------------------------------------------------------- #
# Pages
# --------------------------------------------------------------------------- #
@app.get("/", response_class=HTMLResponse)
async def index() -> str:
    return STATIC_INDEX.read_text(encoding="utf-8")


# --------------------------------------------------------------------------- #
# Auth API
# --------------------------------------------------------------------------- #
@app.post("/api/login")
async def login(request: Request) -> Response:
    body = await request.json()
    username = str(body.get("username", "")).strip().lower()
    password = str(body.get("password", ""))
    users = _load_users()
    rec = users.get(username)
    ok = bool(rec) and _hash(password, rec["salt"]) == rec["hash"]
    if not ok:
        return JSONResponse({"error": "Invalid username or password"}, status_code=401)
    token = secrets.token_urlsafe(32)
    _sessions[token] = {"user": username, "expires": time.time() + SESSION_TTL}
    resp = JSONResponse({"ok": True, "user": username})
    resp.set_cookie(
        "chat_session", token, httponly=True, samesite="lax",
        max_age=SESSION_TTL, path="/",
    )
    return resp


@app.post("/api/logout")
async def logout(request: Request) -> Response:
    token = request.cookies.get("chat_session", "")
    _sessions.pop(token, None)
    resp = JSONResponse({"ok": True})
    resp.delete_cookie("chat_session", path="/")
    return resp


@app.get("/api/me")
async def me(request: Request) -> JSONResponse:
    user = _current_user(request)
    if not user:
        return JSONResponse({"error": "not authenticated"}, status_code=401)
    return JSONResponse({"user": user})


@app.post("/api/change_password")
async def change_password(request: Request) -> Response:
    user = _current_user(request)
    if not user:
        return JSONResponse({"error": "not authenticated"}, status_code=401)
    body = await request.json()
    current = str(body.get("current", ""))
    new = str(body.get("new", ""))
    if len(new) < 4:
        return JSONResponse({"error": "New password must be at least 4 characters"}, status_code=400)
    users = _load_users()
    rec = users.get(user)
    if not rec or _hash(current, rec["salt"]) != rec["hash"]:
        return JSONResponse({"error": "Current password is incorrect"}, status_code=403)
    salt = secrets.token_hex(16)
    rec["salt"] = salt
    rec["hash"] = _hash(new, salt)
    _save_users(users)
    return JSONResponse({"ok": True})


# --------------------------------------------------------------------------- #
# Chat API (SSE stream bridging to the Hermes Agent CLI)
# --------------------------------------------------------------------------- #
def _build_cmd(message: str, conversation_id: str | None, query_file: str) -> list[str]:
    cmd = [
        HERMES_EXE, "chat",
        "--query-file", query_file,
        "-Q", "--oneshot",
        "--provider", HERMES_PROVIDER,
        "--format", "stream-json",
    ]
    if conversation_id:
        cmd += ["--resume", conversation_id]
    return cmd


async def _run_hermes(message: str, conversation_id: str | None):
    """Yield SSE-ready dicts: {'event':..., 'data':...}."""
    fd, query_path = tempfile.mkstemp(suffix=".txt", prefix="hermes_q_")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(message)
        cmd = _build_cmd(message, conversation_id, query_path)

        async with _sem:
            proc = await asyncio.create_subprocess_exec(
                *cmd,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
                cwd=str(APP_DIR),
            )
            queue: asyncio.Queue = asyncio.Queue()

            async def _reader(stream, tag: str):
                try:
                    while True:
                        line = await stream.readline()
                        if not line:
                            break
                        await queue.put((tag, line.decode("utf-8", "replace")))
                finally:
                    await queue.put((tag, None))  # EOF sentinel

            stdout_task = asyncio.create_task(_reader(proc.stdout, "out"))
            stderr_task = asyncio.create_task(_reader(proc.stderr, "err"))
            stderr_tail: list[str] = []
            session_id = conversation_id
            finished = False
            stdout_done = False
            stderr_done = False
            start = time.time()

            try:
                while not finished:
                    try:
                        tag, line = await asyncio.wait_for(queue.get(), timeout=15)
                    except asyncio.TimeoutError:
                        # keepalive while Hermes thinks / loads tools
                        yield {"event": "keepalive", "data": ""}
                        if time.time() - start > HERMES_TIMEOUT:
                            proc.kill()
                            yield {"event": "error", "data": json.dumps({"message": "Timed out waiting for Hermes Agent"})}
                            break
                        continue

                    if line is None:  # EOF on this stream
                        if tag == "out":
                            stdout_done = True
                        else:
                            stderr_done = True
                        if stdout_done and stderr_done:
                            break
                        continue

                    if tag == "err":
                        tail = line.strip()
                        if tail:
                            stderr_tail.append(tail)
                            if len(stderr_tail) > 20:
                                stderr_tail.pop(0)
                        continue

                    line = line.strip()
                    if not line.startswith("{"):
                        continue  # skip banner lines like "Session: ..."
                    try:
                        ev = json.loads(line)
                    except json.JSONDecodeError:
                        continue

                    etype = ev.get("type")
                    if etype == "text":
                        yield {"event": "delta", "data": json.dumps({"text": ev.get("text", "")})}
                    elif etype == "result":
                        session_id = ev.get("session_id") or session_id
                        exit_code = ev.get("exit_code", 0)
                        text = ev.get("text", "")
                        err = ev.get("error")
                        if exit_code != 0 or err:
                            payload = {
                                "message": err or text or "Hermes Agent failed",
                                "stderr": "\n".join(stderr_tail[-5:]),
                            }
                            yield {"event": "error", "data": json.dumps(payload)}
                        elif text:
                            # ensure full text is delivered even if deltas were lost
                            yield {"event": "final", "data": json.dumps({"text": text})}
                        finished = True
                    elif etype in ("tool_start", "tool", "tool_end", "tool_use"):
                        name = ev.get("tool") or ev.get("name") or ""
                        if name:
                            yield {"event": "status", "data": json.dumps({"tool": name})}
            finally:
                if proc.returncode is None:
                    try:
                        proc.kill()
                    except ProcessLookupError:
                        pass
                stdout_task.cancel()
                stderr_task.cancel()

            if not finished and session_id:
                pass
            if finished and session_id:
                yield {"event": "session", "data": json.dumps({"session_id": session_id})}
    finally:
        try:
            os.unlink(query_path)
        except OSError:
            pass


@app.post("/api/chat")
async def chat(request: Request) -> StreamingResponse:
    user = _current_user(request)
    if not user:
        return JSONResponse({"error": "not authenticated"}, status_code=401)
    body = await request.json()
    message = str(body.get("message", "")).strip()
    conversation_id = str(body.get("conversation_id") or "").strip() or None
    if not message:
        return JSONResponse({"error": "empty message"}, status_code=400)

    async def stream():
        # initial hello so the client knows the stream is live
        yield f"event: keepalive\ndata: \n\n"
        async for chunk in _run_hermes(message, conversation_id):
            yield f"event: {chunk['event']}\ndata: {chunk['data']}\n\n"

    return StreamingResponse(stream(), media_type="text/event-stream")


# --------------------------------------------------------------------------- #
if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=PORT, log_level="info")