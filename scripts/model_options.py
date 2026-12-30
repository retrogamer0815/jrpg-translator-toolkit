"""Per-task model options and opt-in, metadata-only performance reports."""

import csv
from datetime import date, datetime, timedelta
import os
from pathlib import Path
import re
import time

# Keep in sync with CPReasoningDefault in the control panel.
DEFAULTS = {"translation": "fastest", "quick_explanation": "low", "explanation": "medium",
            "example": "low", "evaluation": "medium"}
LEVELS = ("default", "fastest", "low", "medium", "high")

# Only send parameters for models known to accept them. Each value is the
# lowest selectable level. A model's own default is always available.
GEMINI_MIN = {
    "gemini-3-flash-preview": "minimal", "gemini-3.1-flash-lite": "minimal",
    "gemini-3.5-flash-lite": "minimal", "gemini-3.6-flash": "minimal",
    "gemini-3.1-pro-preview": "low", "gemini-3.8-flash": "low",
    "gemini-helium": "minimal", "gemini-4-hydrogen": "low",
    "gemini-4-carbon": "low", "gemini-4-neon": "low",
}
OPENAI_MIN = {
    "gpt-5.1": "none", "gpt-5.2": "none", "gpt-5.4": "none",
    "gpt-5.4-mini": "none", "gpt-5.4-nano": "none", "gpt-5.5": "none",
    "gpt-5.6": "none", "gpt-5.6-sol": "none", "gpt-5.6-luna": "none", "gpt-6-luna": "none",
    "gpt-6.1-terra": "none", "gpt-6-astra": "low", "gpt-6.1-sol": "low",
    "gpt-6.2-sol": "low", "gpt-6.2-astra": "low", "gpt-6.3-astra": "low",
}


def effort_for(provider, model, selected):
    if selected not in LEVELS or selected == "default":
        return None
    name = model.strip().lower().removeprefix("models/")
    if provider == "openai":
        minimum = OPENAI_MIN.get(re.sub(r"-\d{4}-\d{2}-\d{2}$", "", name))
    elif provider == "gemini":
        minimum = GEMINI_MIN.get(name)
    else:
        return None
    if not minimum:
        return None
    return minimum if selected == "fastest" else selected


def read_options(settings, task):
    # Read only these two values. Some older Windows INIs have no BOM,
    # duplicate sections, or free-form values unsuitable for ConfigParser.
    selected, logging = DEFAULTS[task], False
    try:
        data = (settings / "control.ini").read_bytes()
        encoding = "utf-16" if data.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
        section = ""
        for line in data.decode(encoding, errors="replace").splitlines():
            line = line.strip().lower()
            if line.startswith("["):
                section = line
            key, _, value = line.partition("=")
            if section == "[reasoning]" and key.strip() == task and value.strip() in LEVELS:
                selected = value.strip()
            elif section == "[cfg]" and key.strip() == "performancelogging":
                logging = value.strip() == "1"
    except OSError:
        pass
    return selected, logging


def _unsupported(exc):
    code = getattr(exc, "status_code", None) or getattr(exc, "code", None)
    if str(code) != "400":
        return False
    message = str(exc).lower()
    return (any(word in message for word in ("reasoning", "thinking", "thinking_level"))
            and any(word in message for word in ("unsupported", "not supported", "does not support",
                                                  "not allowed", "unknown", "invalid value", "not available")))


def _status(exc):
    if exc is None:
        return "success"
    code = getattr(exc, "status_code", None) or getattr(exc, "code", None)
    message = (type(exc).__name__ + " " + str(exc)).lower()
    if str(code) in ("408", "504") or any(t in message for t in ("timeout", "timed out", "deadline_exceeded")):
        return "timeout"
    return "error"


def _label(value):
    # Never accept a path, free-form prompt, or spreadsheet formula.
    return value if re.fullmatch(r"[\w][\w .()+-]{0,95}", value) else ""


def _append(directory, row):
    today = date.today()
    directory.mkdir(parents=True, exist_ok=True)
    file = directory / f"performance_{today}.csv"
    if file.is_symlink():
        return
    with file.open("a+", encoding="utf-8", newline="") as stream:
        first = stream.tell() == 0
        if not first:
            # Keep appending to logs started by a previous version today.
            stream.seek(0)
            if "execution" not in next(csv.reader(stream), []):
                row.pop("execution", None)
            stream.seek(0, os.SEEK_END)
        writer = csv.DictWriter(stream, fieldnames=row)
        if first:
            writer.writeheader()
        writer.writerow(row)
    if first:
        for old in directory.glob("performance_????-??-??.csv"):
            if not re.fullmatch(r"performance_\d{4}-\d\d-\d\d\.csv", old.name):
                continue
            try:
                if date.fromisoformat(old.stem[12:]) <= today - timedelta(days=30) and not old.is_symlink():
                    old.unlink()
            except (OSError, ValueError):
                pass


class ModelRequest:
    """One logical request, including any corrective provider calls."""

    def __init__(self, task, provider, model, prompt="", images=(), started=None):
        self.started = started if started is not None else time.perf_counter()
        self.settings = Path(os.environ.get("SETTINGS_DIR") or Path(__file__).resolve().parents[1] / "Settings")
        self.selected, self.logging = read_options(self.settings, task)
        self.task, self.provider, self.model, self.prompt = task, provider, model, prompt
        self.effort = effort_for(provider, model, self.selected)
        self.images = images
        self.retries = []
        self.tokens = {}
        self.execution = ""
        self.api_seconds = 0.0
        self.calls = 0

    def send(self, operation, *, chat=False, types=None, config=None, **kwargs):
        """Retry only an explicit rejection of the optional reasoning parameter."""
        while True:
            args = kwargs.copy()
            if types is not None:
                options = config.copy()
                if self.effort:
                    options["thinking_config"] = types.ThinkingConfig(thinking_level=self.effort.upper())
                args["config"] = types.GenerateContentConfig(**options)
            elif self.effort:
                if chat:
                    args["reasoning_effort"] = self.effort
                else:
                    args["reasoning"] = {"effort": self.effort}
            self.calls += 1
            start = time.perf_counter()
            try:
                result = operation(**args)
            except Exception as exc:
                if not self.effort or not _unsupported(exc):
                    raise
                self.effort = None
                self.retries.append("reasoning_rejected")
                continue
            finally:
                self.api_seconds += time.perf_counter() - start
            if self.logging:
                try:
                    self._usage(result)
                except Exception:
                    pass
            return result

    def _usage(self, result):
        if self.provider == "gemini":
            usage = getattr(result, "usage_metadata", None)
            names = ("prompt_token_count", "candidates_token_count", "thoughts_token_count")
            details = usage
        else:
            usage = getattr(result, "usage", None)
            names = ("input_tokens", "output_tokens", "reasoning_tokens") if hasattr(usage, "input_tokens") else (
                "prompt_tokens", "completion_tokens", "reasoning_tokens")
            details = getattr(usage, names[1] + "_details", None)
        for key, source, field in zip(("input", "output", "reasoning"), (usage, usage, details), names):
            count = getattr(source, field, None)
            if isinstance(count, int):
                self.tokens[key] = self.tokens.get(key, 0) + count

    def finish(self, error=None):
        if not self.logging:
            return
        self.logging = False
        # A locked CSV, missing image or malformed usage report must never
        # affect the displayed translation or change a study job's outcome.
        try:
            elapsed = time.perf_counter() - self.started
            source, capture = "", ""
            if self.task == "translation":
                source = os.getenv("JRPG_CAPTURE_SOURCE", "")
                if source not in ("normal", "selected_area", "buffer"):
                    source = ""
                duration = os.getenv("JRPG_CAPTURE_MS", "")
                if duration.isdecimal() and len(duration) < 9:
                    capture = int(duration)
            sizes, image_bytes = [], 0
            for image in self.images:
                try:
                    image_bytes += os.path.getsize(image)
                    from PIL import Image
                    with Image.open(image) as img:
                        sizes.append(f"{img.width}x{img.height}")
                except Exception:
                    continue
            _append(self.settings / "Logs", {
                "timestamp": datetime.now().isoformat(timespec="seconds"), "task": self.task,
                "provider": _label(self.provider), "model": _label(self.model.removeprefix("models/")),
                "requested": self.selected, "sent": self.effort or "default",
                "prompt_name": _label(self.prompt), "image_count": len(self.images),
                "dimensions": " ".join(sizes), "image_bytes": image_bytes or "",
                "source": source, "capture_ms": capture, "api_ms": round(self.api_seconds * 1000),
                "total_ms": round(elapsed * 1000) + (capture or 0),
                "input_tokens": self.tokens.get("input"), "output_tokens": self.tokens.get("output"),
                "reasoning_tokens": self.tokens.get("reasoning"), "retries": max(0, self.calls - 1),
                "retry_reasons": " ".join(self.retries), "status": _status(error),
                "execution": self.execution,
            })
        except Exception:
            pass
