"""Private, sequential translation worker owned by the Translator overlay.

One UTF-8 JSON line per request on inherited stdin. Responses use the same
request-ID tagged files as screenshot_translator.py. No listener or service.
"""
from contextlib import contextmanager
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import screenshot_translator as translator

# Only overlay settings travel on the pipe. Keys come from the parent
# environment, key files or the freshly loaded .env, just as in one-shot mode.
FIELDS = frozenset((
    "JRPG_REQUEST_ID", "JRPG_CAPTURE_MS", "JRPG_CAPTURE_SOURCE", "SETTINGS_DIR",
    "PROVIDER", "MODEL_NAME", "GEMINI_MODEL_NAME", "JRPG_MODEL_TIMEOUT_SECONDS",
    "PROMPT_PROFILE", "PROMPT_FILE", "POSTPROC_MODE", "SHOT_ITALICIZE_GUESSED",
    "SHOT_GUESS_DELIM", "SHOT_COLOR_SPEAKER", "JP2EN_GLOSSARY_PATH",
    "EN2EN_GLOSSARY_PATH", "USE_TERMINOLOGY_OVERRIDES",
))


@contextmanager
def settings(values):
    # The helper and SDKs read environment variables. Undo all per-job edits,
    # including dotenv additions, so a deleted setting or key cannot survive.
    before = os.environ.copy()
    try:
        for name, value in values.items():
            if value:
                os.environ[name] = value
            else:
                os.environ.pop(name, None)
        translator.load_settings_env()
        yield
    finally:
        for name in os.environ.keys() - before.keys():
            del os.environ[name]
        for name, value in before.items():
            if os.environ.get(name) != value:
                os.environ[name] = value


def serve(stream, provider):
    clients = translator.ProviderClients()
    try:
        # Never submit a request or touch the result files during warm-up.
        try:
            with settings({}):
                clients.get(provider, prepare=True)
        except Exception:
            pass  # The real job will report any setup error with its own ID.

        for line in stream:
            # Unknown or truncated frames terminate the worker. The overlay's
            # watchdog owns recovery and must never replay an accepted job.
            job = json.loads(line)
            values, images = job["env"], job["images"]
            if (not isinstance(values, dict) or values.keys() != FIELDS
                    or not all(isinstance(v, str) for v in values.values())
                    or not values["JRPG_REQUEST_ID"] or not isinstance(images, list)
                    or not all(isinstance(p, str) for p in images)):
                raise ValueError("Invalid translation job")
            with settings(values):
                translator.run_translation(images, clients, job["started"], worker=True)
    finally:
        clients.close()


if __name__ == "__main__":
    serve(sys.stdin.buffer, sys.argv[1])
