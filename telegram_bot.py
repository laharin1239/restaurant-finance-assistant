from __future__ import annotations

import json
import logging
import os
import re
import time
from collections import OrderedDict, deque
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from typing import Mapping

from app import answer_question


logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
API_ROOT = "https://api.telegram.org/bot{}"
MAX_MESSAGE_LENGTH = 3_500
RATE_WINDOW_SECONDS = 60
RATE_WINDOW_MESSAGES = 20
MAX_TRACKED_CHATS = 1_000


def telegram_call(token: str, method: str, payload: dict) -> dict:
    request = Request(
        f"{API_ROOT.format(token)}/{method}",
        data=urlencode(payload).encode("utf-8"),
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    try:
        with urlopen(request, timeout=40) as response:
            result = json.loads(response.read().decode("utf-8"))
    except HTTPError as error:
        raise RuntimeError(f"Telegram {method} returned HTTP {error.code}") from error
    if not result.get("ok"):
        raise RuntimeError(f"Telegram {method} failed: {result.get('description', 'unknown API error')}")
    return result


def split_message(text: str, limit: int = MAX_MESSAGE_LENGTH) -> list[str]:
    chunks: list[str] = []
    current = ""
    for line in text.splitlines():
        candidate = f"{current}\n{line}".strip() if current else line
        if len(candidate) <= limit:
            current = candidate
            continue
        if current:
            chunks.append(current)
            current = ""
        while len(line) > limit:
            chunks.append(line[:limit])
            line = line[limit:]
        current = line
    if current:
        chunks.append(current)
    return chunks or [text[:limit]]


def read_configuration(environ: Mapping[str, str] = os.environ) -> tuple[str, set[str], bool]:
    token = environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    if not token:
        raise RuntimeError("Set TELEGRAM_BOT_TOKEN before starting the Telegram bot.")
    allowed_chat_ids = {
        item.strip()
        for item in environ.get("TELEGRAM_ALLOWED_CHAT_IDS", "").split(",")
        if item.strip()
    }
    public_access_value = environ.get("TELEGRAM_PUBLIC_ACCESS", "false").strip().casefold()
    if public_access_value not in {"true", "false", "1", "0", "yes", "no"}:
        raise RuntimeError("TELEGRAM_PUBLIC_ACCESS must be true or false.")
    public_access = public_access_value in {"true", "1", "yes"}
    if not allowed_chat_ids and not public_access:
        raise RuntimeError("Set TELEGRAM_ALLOWED_CHAT_IDS to a comma-separated allowlist before starting the bot.")
    return token, allowed_chat_ids, public_access


class ChatRateLimiter:
    def __init__(self) -> None:
        self._messages: OrderedDict[str, deque[float]] = OrderedDict()

    def allow(self, chat_id: str, now: float | None = None) -> bool:
        current = time.monotonic() if now is None else now
        history = self._messages.pop(chat_id, deque())
        while history and current - history[0] >= RATE_WINDOW_SECONDS:
            history.popleft()
        allowed = len(history) < RATE_WINDOW_MESSAGES
        if allowed:
            history.append(current)
        if history:
            self._messages[chat_id] = history
        while len(self._messages) > MAX_TRACKED_CHATS:
            self._messages.popitem(last=False)
        return allowed


def run_polling(
    token: str,
    allowed_chat_ids: set[str],
    public_access: bool,
    identity: Mapping[str, object] | None = None,
) -> None:
    identity = identity or telegram_call(token, "getMe", {}).get("result", {})
    logging.info(
        "Telegram bot polling started as @%s; mode=%s; allowlist contains %s ID(s).",
        identity.get("username", "unknown"),
        "public demo" if public_access else "private",
        len(allowed_chat_ids),
    )

    offset = 0
    contexts: OrderedDict[str, dict] = OrderedDict()
    limiter = ChatRateLimiter()
    while True:
        try:
            updates = telegram_call(
                token,
                "getUpdates",
                {"offset": offset, "timeout": 30, "allowed_updates": json.dumps(["message"])},
            ).get("result", [])
            for update in updates:
                offset = max(offset, int(update["update_id"]) + 1)
                message = update.get("message", {})
                chat = message.get("chat", {})
                chat_id = str(chat.get("id", ""))
                question = message.get("text", "").strip()
                if not chat_id or not question:
                    continue
                if chat.get("type") != "private":
                    telegram_call(
                        token,
                        "sendMessage",
                        {"chat_id": chat_id, "text": "Please message me in a private chat so I can reply safely."},
                    )
                    continue
                if not public_access and chat_id not in allowed_chat_ids:
                    logging.warning("Rejected a message from a non-allowlisted Telegram chat.")
                    telegram_call(
                        token,
                        "sendMessage",
                        {"chat_id": chat_id, "text": "This bot is private. Ask the owner to authorize your chat first."},
                    )
                    continue
                if not limiter.allow(chat_id):
                    telegram_call(
                        token,
                        "sendMessage",
                        {"chat_id": chat_id, "text": "Please wait a minute before asking more questions."},
                    )
                    continue
                if question.startswith("/start"):
                    response_text = (
                        "Hi! Ask about sales, payouts, vendors, or outlet performance. "
                        "For example: “How much did Zomato pay us in October?”"
                    )
                else:
                    prior_context = contexts.pop(chat_id, {})
                    result = answer_question(question, prior_context)
                    contexts[chat_id] = result.get("context", {})
                    while len(contexts) > MAX_TRACKED_CHATS:
                        contexts.popitem(last=False)
                    response_text = re.sub(r"\*\*(.*?)\*\*", r"\1", result["answer"])
                    if result.get("sources"):
                        response_text += "\n\nSources:\n" + "\n".join(f"• {source}" for source in result["sources"])
                for part in split_message(response_text):
                    telegram_call(token, "sendMessage", {"chat_id": chat_id, "text": part})
        except (HTTPError, URLError, TimeoutError, RuntimeError) as error:
            logging.error("Telegram polling failed: %s", error)
            time.sleep(5)


def main() -> None:
    token, allowed_chat_ids, public_access = read_configuration()
    run_polling(token, allowed_chat_ids, public_access)


if __name__ == "__main__":
    main()
