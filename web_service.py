from __future__ import annotations

import logging
import os
from http.server import ThreadingHTTPServer
from threading import Thread

from app import Handler
from telegram_bot import read_configuration, run_polling, telegram_call


def main() -> None:
    token, allowed_chat_ids, public_access = read_configuration()
    identity = telegram_call(token, "getMe", {}).get("result", {})
    if not identity.get("username"):
        raise RuntimeError("Telegram did not return a bot username; check the configured token.")

    try:
        port = int(os.environ.get("PORT", "8000"))
    except ValueError as error:
        raise RuntimeError("PORT must be a valid TCP port number.") from error
    if not 1 <= port <= 65535:
        raise RuntimeError("PORT must be between 1 and 65535.")

    server = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    bot_thread = Thread(
        target=run_polling,
        args=(token, allowed_chat_ids, public_access, identity),
        name="telegram-long-polling",
        daemon=True,
    )
    bot_thread.start()
    logging.info("Finance web service listening on port %s.", port)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        logging.info("Stopping finance web service")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
