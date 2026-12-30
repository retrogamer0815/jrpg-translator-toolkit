#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
JRPG image translator with dual glossaries, Transcript/Translation output,
and speaker-name header normalization (kana→romaji fallback).

Usage:
  python screenshot_translator.py <image1> [<image2> ...]

Environment:
  PROVIDER                (optional) "openai" (default) or "gemini"

  --- OpenAI ---
  OPENAI_API_KEY          (required if PROVIDER=openai)
  MODEL_NAME              (optional, default: "gpt-4o")

  --- Google Gemini ---
  GEMINI_API_KEY          (required if PROVIDER=gemini)
  GEMINI_MODEL_NAME       (optional, default: "gemini-2.5-flash")

  --- Glossaries ---
  JP2EN_GLOSSARY_PATH     (optional, default: resolved from Settings profile)
  EN2EN_GLOSSARY_PATH     (optional, default: resolved from Settings profile)

  --- Prompt override ---
  PROMPT_FILE             (optional) path to a UTF-8 prompt file
  PROMPT_TEXT             (optional) full prompt string (takes precedence over file)
  POSTPROC_MODE           (optional) "tt" (default) | "translation" | "none"
  PROMPT_PROFILE          (optional) name of a prompt in Settings/prompts/<name>.txt
                           or prompts/<name>.txt (overridden by PROMPT_FILE/TEXT)
"""

# --- Imports must come before using os.environ ---
import os
import re
import sys
import base64
import mimetypes
import shutil
import time
import tempfile
import unicodedata
from typing import List, Tuple

_STARTED = time.perf_counter()
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model_options import ModelRequest

# --- .env bootstrap: prefer SETTINGS_DIR\.env, then Settings\.env, then root (BOM-safe) ---
def load_settings_env():
    try:
        from dotenv import load_dotenv, find_dotenv
        from pathlib import Path

        # Project root = parent of /scripts
        _ROOT = Path(__file__).resolve().parents[1]

        # 1) If Control Panel exports SETTINGS_DIR, prefer that
        _SETTINGS_DIR = (os.environ.get("SETTINGS_DIR", "") or "").strip()
        _ENV_FROM_SETTINGS_DIR = (Path(_SETTINGS_DIR) / ".env") if _SETTINGS_DIR else None

        # 2) Fallbacks
        _ENV_SETTINGS = _ROOT / "Settings" / ".env"
        _ENV_ROOT = _ROOT / ".env"

        # Try in priority order
        for _p in (
            _ENV_FROM_SETTINGS_DIR if _ENV_FROM_SETTINGS_DIR and _ENV_FROM_SETTINGS_DIR.exists() else None,
            _ENV_SETTINGS if _ENV_SETTINGS.exists() else None,
            _ENV_ROOT if _ENV_ROOT.exists() else None,
        ):
            if _p:
                load_dotenv(_p, override=False, encoding="utf-8-sig")
                break
        else:
            # Last resort: search from current working dir
            p = find_dotenv(usecwd=True)
            if p:
                load_dotenv(p, override=False, encoding="utf-8-sig")
    except Exception:
        pass


def _get_key(*names, file_var=None):
    """Return first non-empty env var among names; if none, read from file path var."""
    bom = "\ufeff"
    for n in names:
        v = os.getenv(n) or os.getenv(bom + n, "")
        if v:
            v = v.strip().strip('"').strip("'")
            if v:
                return v
    if file_var:
        p = (os.getenv(file_var) or os.getenv(bom + file_var, "")).strip().strip('"').strip("'")
        if p and os.path.isfile(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    v = f.read().strip()
                    if v:
                        return v
            except Exception:
                pass
    return ""


# --- Paths shared with the AHK overlay (same folder audio uses) ---
TEMP_DIR = os.environ.get("TEMP") or tempfile.gettempdir()
OVERLAY_DIR = os.path.join(TEMP_DIR, "JRPG_Overlay")
LAST_JP = os.path.join(OVERLAY_DIR, "last_jp.txt")
LAST_SRC = os.path.join(OVERLAY_DIR, "last_src.txt")
LAST_SRC_DIR = os.path.join(OVERLAY_DIR, "last_source_images")
OCR_TXT = os.path.join(OVERLAY_DIR, "ocr.txt")
OCR_DONE = os.path.join(OVERLAY_DIR, "ocr.done")
os.makedirs(OVERLAY_DIR, exist_ok=True)


def atomic_write_text(path: str, text: str):
    """UTF-8 atomic write so AHK never reads partial content (tolerant of brief locks)."""
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(text)
    for _ in range(10):  # ~500 ms total
        try:
            os.replace(tmp, path)
            break
        except PermissionError:
            time.sleep(0.05)
    else:
        # Fallback (non-atomic) to avoid leaving '.tmp' behind
        with open(path, "w", encoding="utf-8", newline="\r\n") as f:
            f.write(text)
        try:
            os.remove(tmp)
        except Exception:
            pass


def request_completion_token() -> str:
    return (os.environ.get("JRPG_REQUEST_ID") or "").strip() or str(time.time_ns())


def signal_ocr_completion(error: str = "") -> None:
    # Structured status, independent of translation text (which may itself
    # legitimately contain words such as "failed" or "timeout").
    token = request_completion_token()
    try:
        atomic_write_text(os.path.join(OVERLAY_DIR, "translation.status"), token + "\n" + error)
    finally:
        atomic_write_text(OCR_DONE, token)


def friendly_provider_error(provider_name: str, exc: Exception, action: str = "translation") -> str:
    """Return a concise overlay-safe explanation while retaining a useful error code."""
    detail = re.sub(r"\s+", " ", str(exc or "")).strip()
    lower = detail.lower()
    code_match = re.search(r"(?:code['\"\s:=]+|\b)(401|403|408|429|500|502|503|504)\b", detail)
    code = code_match.group(1) if code_match else ""
    heading = f"{provider_name} {action} failed"
    if code:
        heading += f" (error {code})"
    heading += "."

    if code in {"500", "502", "503"} or "unavailable" in lower or "high demand" in lower or "overloaded" in lower:
        guidance = "The selected model is temporarily unavailable or under high demand. Please try again shortly or select another model."
    elif code == "429" or "resource_exhausted" in lower or "rate limit" in lower or "quota" in lower:
        guidance = "The account or model has reached a rate or quota limit. Please wait and try again, or check the provider billing and quota settings."
    elif code in {"401", "403"} or "api key" in lower or "authentication" in lower or "permission_denied" in lower:
        guidance = "Authentication was rejected. Check the selected provider's API key and account permissions."
    elif code in {"408", "504"} or "deadline" in lower or "timed out" in lower or "timeout" in lower:
        guidance = "The request timed out before the model returned a result. Please try again or select another model."
    elif any(token in lower for token in ("connection", "connecterror", "dns", "name resolution", "network", "server disconnected", "certificate", "proxy")):
        guidance = "A network connection to the provider could not be established. Check the internet connection and try again."
    else:
        guidance = "The provider did not return a usable result. Please try again."

    # Keep a short technical detail for support without flooding the overlay.
    if detail and detail not in guidance and len(detail) <= 240:
        return f"{heading}\n\n{guidance}\n\nDetails: {detail}"
    return f"{heading}\n\n{guidance}"


class ProviderClients:
    """One reusable client per provider. Never share messages or results."""

    def __init__(self):
        self._clients = {}

    def _discard(self, provider):
        entry = self._clients.pop(provider, None)
        if entry:
            try:
                entry[1].close()
            except Exception:
                pass

    def close(self):
        for provider in list(self._clients):
            self._discard(provider)

    def get(self, provider, *, prepare=False):
        timeout = max(15.0, min(180.0, float(os.getenv("JRPG_MODEL_TIMEOUT_SECONDS", "75"))))
        if provider == "gemini":
            key = _get_key(
                "GEMINI_API_KEY", "GOOGLE_API_KEY", "GEMINI_LOCAL_KEY", "GOOGLE_LOCAL_KEY",
                file_var="GEMINI_API_KEY_FILE",
            )
        elif provider == "openai":
            key = _get_key(
                "OPENAI_API_KEY", "OPENAI_LOCAL_KEY", "OPENAI_API_KEY_LOCAL", "OPENAI_KEY",
                file_var="OPENAI_API_KEY_FILE",
            )
        else:
            raise ValueError("Unknown translation provider")

        # Some connection options are read by the SDK only at construction.
        options = tuple(os.getenv(k) for k in (
            "OPENAI_BASE_URL", "OPENAI_ORG_ID", "OPENAI_PROJECT_ID",
            "GOOGLE_GEMINI_BASE_URL", "GOOGLE_GENAI_USE_VERTEXAI",
            "HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "NO_PROXY", "SSL_CERT_FILE", "SSL_CERT_DIR",
        ))
        config = (key, timeout, options)
        cached = self._clients.get(provider)
        if cached and cached[0] == config:
            if cached[2]:
                self._clients[provider] = (config, cached[1], False)
            return cached[1], not cached[2]  # First use still includes lazy SDK work.
        self._discard(provider)
        if not key:
            raise ValueError("API key missing. Check Settings > API keys.")

        if provider == "openai":
            from openai import OpenAI
            client = OpenAI(api_key=key, timeout=timeout, max_retries=0)
        else:
            from google import genai
            from google.genai import types
            try:
                client = genai.Client(
                    api_key=key,
                    http_options=types.HttpOptions(timeout=int(timeout * 1000),
                                                   retry_options=types.HttpRetryOptions(attempts=1)),
                )
            except TypeError:
                # Older google-genai packages still have the overlay watchdog.
                client = genai.Client(api_key=key)
        self._clients[provider] = (config, client, prepare)
        return client, False


# ---- Common paths -------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(__file__)
PROJECT_ROOT = os.path.dirname(SCRIPT_DIR)  # one level up from /scripts

def glossary_settings():
    # 1) If env vars are set, they win. If not, leave as None for profile resolution.
    JP2EN_GLOSSARY_PATH = (os.environ.get("JP2EN_GLOSSARY_PATH", "").strip() or None)
    EN2EN_GLOSSARY_PATH = (os.environ.get("EN2EN_GLOSSARY_PATH", "").strip() or None)
    USE_TERMINOLOGY_OVERRIDES = (
        os.environ.get("USE_TERMINOLOGY_OVERRIDES", "1").strip().lower()
        not in {"0", "false", "no", "off"}
    )

    # 2) Always refresh the enable/disable policy from the Control Panel INI.
    #    Glossary paths may be exported by an already-running overlay, but its
    #    inherited environment cannot reflect a toggle changed after it launched.
    try:
        import configparser

        def _find_settings_ini(base_dir: str):
            env_settings_dir = os.environ.get("SETTINGS_DIR", "").strip()
            cands = []
            if env_settings_dir:
                cands.extend([
                    os.path.join(env_settings_dir, "control.ini"),
                    os.path.join(env_settings_dir, "config.ini"),
                ])
            cands.extend([
                os.path.join(base_dir, "Settings", "control.ini"),
                os.path.join(os.path.dirname(base_dir), "Settings", "control.ini"),
                os.path.join(base_dir, "Settings", "config.ini"),
                os.path.join(os.path.dirname(base_dir), "Settings", "config.ini"),
            ])
            for p in cands:
                if os.path.isfile(p):
                    return p
            return None

        cfg_path = _find_settings_ini(SCRIPT_DIR)
        prof_jp = prof_en = "default"

        def _read_profiles_from_ini(_path: str):
            encs = ["utf-8", "utf-8-sig", "utf-16", "utf-16-le", "utf-16-be", "cp1252", "cp932"]
            for enc in encs:
                try:
                    cfg = configparser.ConfigParser()
                    with open(_path, "r", encoding=enc) as fh:
                        cfg.read_file(fh)
                    jp = (cfg.get("cfg", "jp2enGlossaryProfile", fallback="default").strip() or "default")
                    en = (cfg.get("cfg", "en2enGlossaryProfile", fallback="default").strip() or "default")
                    enabled = cfg.getboolean(
                        "cfg", "useTerminologyOverrides", fallback=True
                    )
                    return jp, en, enabled
                except Exception:
                    continue
            return "default", "default", USE_TERMINOLOGY_OVERRIDES

        if cfg_path:
            prof_jp, prof_en, USE_TERMINOLOGY_OVERRIDES = _read_profiles_from_ini(cfg_path)

        if JP2EN_GLOSSARY_PATH is None or EN2EN_GLOSSARY_PATH is None:
            # Prefer Control Panel's exported SETTINGS_DIR if present; otherwise fall back
            env_settings_dir = (os.environ.get("SETTINGS_DIR", "").strip() or None)
            if env_settings_dir:
                settings_dir = env_settings_dir
            else:
                settings_dir = os.path.dirname(cfg_path) if cfg_path else os.path.join(PROJECT_ROOT, "Settings")

            gloss_base = os.path.join(settings_dir, "glossaries")

            cand_jp = os.path.join(gloss_base, prof_jp, "jp2en.txt")
            cand_en = os.path.join(gloss_base, prof_en, "en2en.txt")

            if JP2EN_GLOSSARY_PATH is None:
                JP2EN_GLOSSARY_PATH = cand_jp
            if EN2EN_GLOSSARY_PATH is None:
                EN2EN_GLOSSARY_PATH = cand_en
    except Exception:
        # Never break translation if INI/path handling fails
        pass
    return JP2EN_GLOSSARY_PATH, EN2EN_GLOSSARY_PATH, USE_TERMINOLOGY_OVERRIDES


# ==============================================================================
# Glossaries
# ==============================================================================

def load_glossary(path) -> List[Tuple[str, str]]:
    """Load 'source -> target' pairs.
       - Accept separators: '->', '→', tab, ':', '='
       - Accept encodings: utf-8, utf-8-sig, utf-16, utf-16-le, utf-16-be, cp1252, cp932
       - Ignore blanks and lines starting with '#'
    """
    entries: List[Tuple[str, str]] = []
    if not path or not os.path.isfile(path):
        return entries

    encodings = ["utf-8", "utf-8-sig", "utf-16", "utf-16-le", "utf-16-be", "cp1252", "cp932"]
    text = None
    for enc in encodings:
        try:
            with open(path, "r", encoding=enc) as f:
                text = f.read()
            break
        except Exception:
            continue
    if text is None:
        return entries

    seps = ["->", "→", "\t", ":", "="]
    for raw in text.splitlines():
        line = raw.replace("\ufeff", "").strip()
        if not line or line.startswith("#"):
            continue
        src = dst = None
        for sep in seps:
            if sep in line:
                s, d = line.split(sep, 1)
                src, dst = s.strip(), d.strip()
                break
        if src and dst:
            entries.append((src, dst))
    return entries


def _sentence_case(text: str) -> str:
    lowered = text.lower()
    for index, char in enumerate(lowered):
        if char.isalpha():
            return lowered[:index] + char.upper() + lowered[index + 1:]
    return lowered


def _adapt_glossary_case(src: str, dst: str, matched: str) -> str:
    """Adapt a replacement's case unless the glossary source declares it canonical."""
    source_first_letter = next((char for char in src if char.isalpha()), "")
    if source_first_letter.isupper():
        return dst

    matched_letters = [char for char in matched if char.isalpha()]
    if not matched_letters:
        return dst
    if all(char.isupper() for char in matched_letters):
        return dst.upper()
    if all(char.islower() for char in matched_letters):
        return dst.lower()

    if re.search(r"\s", src):
        words = re.findall(r"[^\W\d_]+", matched, flags=re.UNICODE)
        if words and all(word[0].isupper() and word[1:].islower() for word in words):
            return dst.title()

    if matched_letters[0].isupper() and all(
        char.islower() for char in matched_letters[1:]
    ):
        return _sentence_case(dst)

    return dst


def apply_en_glossary(text: str, en2en: List[Tuple[str, str]]) -> str:
    """Apply case-insensitive EN→EN replacements.

    Capitalized glossary sources use the destination exactly as written. Lowercase
    sources adapt the destination to the matched lowercase, sentence-case,
    title-case, or uppercase text. Single-token plural/possessive suffixes are kept.
    """
    out = text
    for src, dst in en2en:
        if re.search(r"\s", src):
            pattern = re.compile(re.escape(src), flags=re.IGNORECASE)
            out = pattern.sub(
                lambda match: _adapt_glossary_case(src, dst, match.group(0)),
                out,
            )
        else:
            pattern = re.compile(
                rf"\b(?P<core>{re.escape(src)})(?P<suf>s|'s|’s)?\b",
                flags=re.IGNORECASE
            )
            out = pattern.sub(
                lambda match: (
                    _adapt_glossary_case(src, dst, match.group("core"))
                    + (match.group("suf") or "")
                ),
                out,
            )
    return out


def _mark_guessed_pronouns(text: str) -> str:
    import os
    import re

    delim = os.getenv("SHOT_GUESS_DELIM", "`")
    escaped = re.escape(delim)

    if len(delim) == 1:
        pattern = re.compile(rf"{escaped}([^{escaped}\r\n]+){escaped}")
    else:
        pattern = re.compile(rf"{escaped}(.+?){escaped}", flags=re.DOTALL)

    italics_on = (os.getenv("SHOT_ITALICIZE_GUESSED", "1") == "1")

    def repl(m: "re.Match[str]") -> str:
        span = m.group(1)
        return f"⟦i⟧{span}⟦/i⟧" if italics_on else span

    return pattern.sub(repl, text)


def _mark_speaker_name_lines(block: str) -> str:
    """Mark every standalone speaker header that introduces dialogue.

    Speaker headers can occur more than once when several text boxes are sent
    together.  Requiring a following non-empty line keeps a lone bracketed
    quotation at the end of a block from being styled as a name.
    """
    lines = block.splitlines()
    first_nonempty = next(
        (index for index, line in enumerate(lines) if line.strip()),
        None,
    )
    for idx, line in enumerate(lines):
        match = NAME_LINE_RE.match(line.strip())
        if not match:
            continue
        # Additional speakers start a new paragraph.  This avoids styling most
        # standalone quotations inside dialogue as speaker names.
        if idx != first_nonempty and idx > 0 and lines[idx - 1].strip():
            continue
        inner = match.group(1).strip()
        if (
            not inner
            or len(inner) > 80
            or SPEAKER_HEADER_PUNCTUATION_RE.search(inner)
        ):
            continue
        next_nonempty = next(
            (
                following.strip()
                for following in lines[idx + 1:]
                if following.strip()
            ),
            "",
        )
        if not next_nonempty or NAME_LINE_RE.match(next_nonempty):
            continue
        left = line[:len(line) - len(line.lstrip())]
        lines[idx] = f"{left}⟦name⟧{inner}⟦/name⟧"
    return "\n".join(lines)


def _mark_translation_name_line(en_block: str) -> str:
    import os
    if (os.getenv("SHOT_COLOR_SPEAKER", "1") != "1"):
        return en_block
    return _mark_speaker_name_lines(en_block)


def _mark_transcript_name_line(jp_block: str) -> str:
    import os
    if (os.getenv("SHOT_COLOR_SPEAKER", "1") != "1"):
        return jp_block
    return _mark_speaker_name_lines(jp_block)


# ==============================================================================
# Kana → romaji (fallback name romanization)
# ==============================================================================

KATAKANA_ROMAJI = {
    "ア": "a", "イ": "i", "ウ": "u", "エ": "e", "オ": "o",
    "カ": "ka", "キ": "ki", "ク": "ku", "ケ": "ke", "コ": "ko",
    "サ": "sa", "シ": "shi", "ス": "su", "セ": "se", "ソ": "so",
    "タ": "ta", "チ": "chi", "ツ": "tsu", "テ": "te", "ト": "to",
    "ナ": "na", "ニ": "ni", "ヌ": "nu", "ネ": "ne", "ノ": "no",
    "ハ": "ha", "ヒ": "hi", "フ": "fu", "ヘ": "he", "ホ": "ho",
    "マ": "ma", "ミ": "mi", "ム": "mu", "メ": "me", "モ": "mo",
    "ヤ": "ya", "ユ": "yu", "ヨ": "yo",
    "ラ": "ra", "リ": "ri", "ル": "ru", "レ": "re", "ロ": "ro",
    "ワ": "wa", "ヲ": "o", "ン": "n",
    "ガ": "ga", "ギ": "gi", "グ": "gu", "ゲ": "ge", "ゴ": "go",
    "ザ": "za", "ジ": "ji", "ズ": "zu", "ゼ": "ze", "ゾ": "zo",
    "ダ": "da", "ヂ": "ji", "ヅ": "zu", "デ": "de", "ド": "do",
    "バ": "ba", "ビ": "bi", "ブ": "bu", "ベ": "be", "ボ": "bo",
    "パ": "pa", "ピ": "pi", "プ": "pu", "ペ": "pe", "ポ": "po",
    "ヴ": "vu",
    "ァ": "a", "ィ": "i", "ゥ": "u", "ェ": "e", "ォ": "o",
    "ャ": "ya", "ュ": "yu", "ョ": "yo",
    "ー": "-",
}

DIGRAPHS = {
    "キャ": "kya", "キュ": "kyu", "キョ": "kyo",
    "シャ": "sha", "シュ": "shu", "ショ": "sho",
    "ジャ": "ja", "ジュ": "ju", "ジョ": "jo",
    "チャ": "cha", "チュ": "chu", "チョ": "cho",
    "ニャ": "nya", "ニュ": "nyu", "ニョ": "nyo",
    "ヒャ": "hya", "ヒュ": "hyu", "ヒョ": "hyo",
    "ミャ": "mya", "ミュ": "myu", "ミョ": "myo",
    "リャ": "rya", "リュ": "ryu", "リョ": "ryo",
    "ギャ": "gya", "ギュ": "gyu", "ギョ": "gyo",
    "ビャ": "bya", "ビュ": "byu", "ビョ": "byo",
    "ピャ": "pya", "ピュ": "pyu", "ピョ": "pyo",
}


def hira_to_kata(s: str) -> str:
    out = []
    for ch in s:
        code = ord(ch)
        if 0x3041 <= code <= 0x3096:
            out.append(chr(code + 0x60))
        elif ch == "ゔ":
            out.append("ヴ")
        else:
            out.append(ch)
    return "".join(out)


def is_all_kana(s: str) -> bool:
    return re.fullmatch(r"[ぁ-ゖァ-ヶー・]+", s) is not None


def katakana_to_romaji(name: str) -> str:
    parts = name.split("・")
    rom_parts = []
    for segment in parts:
        seg = segment
        i = 0
        rom = ""
        while i < len(seg):
            if i + 2 <= len(seg) and seg[i:i + 2] in DIGRAPHS:
                rom += DIGRAPHS[seg[i:i + 2]]
                i += 2
                continue
            ch = seg[i]
            if ch == "ッ" and i + 1 < len(seg):
                nxt = seg[i + 1:i + 3] if i + 3 <= len(seg) and seg[i + 1:i + 3] in DIGRAPHS else seg[i + 1]
                base = DIGRAPHS.get(nxt) or KATAKANA_ROMAJI.get(nxt, "")
                if base:
                    rom += base[0]
                i += 1
                continue
            if ch == "ー":
                if rom:
                    for v in "aeiou"[::-1]:
                        if rom.endswith(v):
                            rom += v
                            break
                i += 1
                continue
            rom += KATAKANA_ROMAJI.get(ch, "")
            i += 1
        rom_parts.append(rom)
    romaji = " ".join(p.capitalize() for p in rom_parts if p)
    return romaji if romaji else name


def kana_to_romaji(s: str) -> str:
    return katakana_to_romaji(hira_to_kata(s))


# ==============================================================================
# Prompt & messages
# ==============================================================================

SYSTEM_PROMPT = """You are a translator for retro JRPG screenshots. Return PLAIN TEXT ONLY.
Do NOT use Markdown or code fences. Never output ``` or language tags.

Output EXACTLY two sections with these literal headings:

Transcript:
<Japanese transcription here, preserving all punctuation, line breaks, and full-width brackets 「」 as-is. Only text inside the dialogue/message box(es). Do not add or remove characters. If the speaker name is shown as a distinct header line without brackets, wrap it with Japanese corner brackets: 「name」.>

(blank line)

Translation:
<Fluent English translation of the Transcript block. If a speaker/tag line exists, output it on its own line inside corner brackets, e.g., 「Gus from Casta」. Apply the rule XのY → “Y from X”/“Y of X” only when it is a speaker identifier. Ignore everything outside the box. If no box text exists, output exactly: No Japanese text found.>
"""


def load_system_prompt() -> str:
    """
    Priority:
      1) PROMPT_FILE (path to a UTF-8 text file)
      2) PROMPT_TEXT (full prompt as env var)
      3) PROMPT_PROFILE (name looked up under ./Settings/prompts or ./prompts)
      4) ./prompt.txt next to this script
      5) built-in SYSTEM_PROMPT
    """
    p = os.environ.get("PROMPT_FILE", "").strip()
    if p:
        try:
            if os.path.isfile(p):
                with open(p, "r", encoding="utf-8") as fh:
                    return fh.read()
        except Exception:
            pass

    prompt_text = os.environ.get("PROMPT_TEXT", "")
    if prompt_text:
        return prompt_text

    prof = os.environ.get("PROMPT_PROFILE", "").strip()
    if prof:
        for candidate in (
            os.path.join(PROJECT_ROOT, "Settings", "prompts", prof),
            os.path.join(PROJECT_ROOT, "Settings", "prompts", f"{prof}.txt"),
            os.path.join(PROJECT_ROOT, "prompts", prof),
            os.path.join(PROJECT_ROOT, "prompts", f"{prof}.txt"),
        ):
            try:
                if os.path.isfile(candidate):
                    with open(candidate, "r", encoding="utf-8") as fh:
                        return fh.read()
            except Exception:
                pass

    try_path = os.path.join(SCRIPT_DIR, "prompt.txt")
    try:
        if os.path.isfile(try_path):
            with open(try_path, "r", encoding="utf-8") as fh:
                return fh.read()
    except Exception:
        pass

    return SYSTEM_PROMPT


def build_jp2en_prompt(jp2en: List[Tuple[str, str]]) -> str:
    if not jp2en:
        return ""
    lines = [
        "Glossary rules (strict conditional exact matches):",
        "- Use a target value only when its exact Japanese source text appears in the "
        "Japanese text you transcribe from the image(s).",
        "- Do not select a glossary target based on similarity, pronunciation, context, "
        "speaker role, or merely because it is a known name.",
        "- If an exact Japanese source is absent, ignore that entry completely and never "
        "introduce its target because of the glossary.",
        "- For a speaker header, use an entry only when the Japanese speaker header "
        "exactly matches that entry's Japanese source.",
        "JP→target-language entries:",
    ]
    for jp, en in jp2en:
        lines.append(f"- {jp} → {en}")
    return "\n".join(lines)


def file_to_data_url(path: str) -> str:
    mime, _ = mimetypes.guess_type(path)
    if not mime:
        mime = "image/png"
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def make_messages_for_openai(image_paths: List[str], jp2en: List[Tuple[str, str]]) -> List[dict]:
    glossary_block = build_jp2en_prompt(jp2en)
    sys_prompt = load_system_prompt() + ("\n\n" + glossary_block if glossary_block else "")

    content = []
    for p in image_paths:
        abs_p = os.path.abspath(p)
        if not os.path.isfile(abs_p):
            continue
        try:
            content.append({
                "type": "image_url",
                "image_url": {"url": file_to_data_url(abs_p)}
            })
        except Exception as e:
            content.append({"type": "text", "text": f"(Failed to read image: {abs_p} – {e})"})
    if not content:
        content.append({"type": "text", "text": "No image provided."})

    return [
        {"role": "system", "content": sys_prompt},
        {"role": "user", "content": content},
    ]


def gemini_image_parts(paths: List[str]):
    from google.genai import types

    parts = []
    for p in paths:
        abs_p = os.path.abspath(p)
        if not os.path.isfile(abs_p):
            continue
        mime, _ = mimetypes.guess_type(abs_p)
        if not mime:
            mime = "image/png"
        with open(abs_p, "rb") as f:
            parts.append(types.Part.from_bytes(data=f.read(), mime_type=mime))
    return parts


# ==============================================================================
# Output post-processing (sanitize / enforce / name header normalization)
# ==============================================================================

OPEN_BRACKETS = "「『〈《【〔〖〘〚［（[<‹«"
CLOSE_BRACKETS = "」』〉》】〕〗〙〛］）]>›»"
OPEN_CLASS = "[" + re.escape(OPEN_BRACKETS) + "]"
CLOSE_CLASS = "[" + re.escape(CLOSE_BRACKETS) + "]"

NAME_LINE_RE = re.compile(rf"^\s*{OPEN_CLASS}\s*(.+?)\s*{CLOSE_CLASS}\s*$")
INLINE_HEADER_RE = re.compile(rf"^\s*{OPEN_CLASS}\s*(.+?)\s*{CLOSE_CLASS}\s*[:：]?\s*(.+)$")
READING_ANNOTATION_RE = re.compile(r"(?<=[\u3400-\u9fff々〆ヶ])\([ぁ-ゖー]+\)")
SPEAKER_HEADER_PUNCTUATION_RE = re.compile(r"[。.!！、,，；;：:…｡､]")


def strip_generated_kanji_readings(text: str) -> str:
    """Remove prompt-added readings such as 名前(なまえ) for exact source matching."""
    return READING_ANNOTATION_RE.sub("", text or "")


def jp_glossary_match_key(text: str) -> str:
    return unicodedata.normalize("NFKC", strip_generated_kanji_readings(text)).strip()


def target_glossary_match_key(text: str) -> str:
    return unicodedata.normalize("NFKC", text or "").strip().casefold()


def first_name_line(block: str) -> str:
    """Return the first non-empty line's bracketed name, or an empty string."""
    for line in (block or "").replace("\r\n", "\n").split("\n"):
        stripped = line.strip()
        if not stripped:
            continue
        match = NAME_LINE_RE.match(stripped)
        return match.group(1).strip() if match else ""
    return ""


def speaker_names_from_output(model_output: str) -> Tuple[str, str]:
    if not has_transcript_translation_sections(model_output):
        return "", ""
    jp_block, target_block = split_tt(enforce_transcript_translation(model_output))
    return first_name_line(jp_block), first_name_line(target_block)


def find_speaker_glossary_conflict(
    model_output: str,
    jp2en: List[Tuple[str, str]],
) -> Tuple[str, str]:
    """Find a target header reserved for a different Japanese glossary source."""
    if not jp2en:
        return "", ""

    jp_name, target_name = speaker_names_from_output(model_output)
    if not jp_name or not target_name:
        return "", ""

    jp_key = jp_glossary_match_key(jp_name)
    target_key = target_glossary_match_key(target_name)
    sources_for_target = {
        jp_glossary_match_key(source)
        for source, target in jp2en
        if target_glossary_match_key(target) == target_key
    }
    if sources_for_target and jp_key not in sources_for_target:
        return jp_name, target_name
    return "", ""


def filter_jp2en_for_transcript(
    jp2en: List[Tuple[str, str]],
    jp_block: str,
) -> List[Tuple[str, str]]:
    """Keep only entries whose exact Japanese source occurs in the transcript."""
    transcript_key = jp_glossary_match_key(jp_block)
    return [
        (source, target)
        for source, target in jp2en
        if jp_glossary_match_key(source)
        and jp_glossary_match_key(source) in transcript_key
    ]


def target_body_without_speaker_header(target_block: str) -> str:
    """Exclude a header that later receives deterministic name normalization."""
    lines = (target_block or "").replace("\r\n", "\n").split("\n")
    first_index = next(
        (index for index, line in enumerate(lines) if line.strip()),
        None,
    )
    if (
        first_index is not None
        and NAME_LINE_RE.match(lines[first_index].strip())
    ):
        del lines[first_index]
    return "\n".join(lines)


def contains_mixed_japanese_script_word(text: str) -> bool:
    """Detect malformed words such as Dロス without flagging standalone JP quotes."""
    def is_japanese_script(char: str) -> bool:
        codepoint = ord(char)
        return (
            0x3040 <= codepoint <= 0x30FF
            or 0x3400 <= codepoint <= 0x9FFF
        )

    previous = ""
    for char in text or "":
        if (
            previous
            and previous.isalpha()
            and char.isalpha()
            and is_japanese_script(previous) != is_japanese_script(char)
            and (is_japanese_script(previous) or is_japanese_script(char))
        ):
            return True
        previous = char
    return False


def unused_glossary_targets_in_output(
    model_output: str,
    jp2en: List[Tuple[str, str]],
) -> List[Tuple[str, str]]:
    """Find glossary targets used even though their exact JP source is absent."""
    if not jp2en or not has_transcript_translation_sections(model_output):
        return []

    jp_block, target_block = split_tt(
        enforce_transcript_translation(model_output)
    )
    transcript_key = jp_glossary_match_key(jp_block)
    normalized_target = unicodedata.normalize(
        "NFKC", target_body_without_speaker_header(target_block)
    ).casefold()
    conflicts = []
    for source, target in jp2en:
        source_key = jp_glossary_match_key(source)
        target_key = unicodedata.normalize("NFKC", target or "").strip().casefold()
        if not source_key or not target_key or source_key in transcript_key:
            continue
        if re.search(
            rf"(?<!\w){re.escape(target_key)}(?!\w)",
            normalized_target,
        ):
            conflicts.append((source, target))
    return conflicts


def glossary_output_suspicion_score(
    model_output: str,
    jp2en: List[Tuple[str, str]],
) -> int:
    """Score only strong signs that the glossary contaminated a translation."""
    if not has_transcript_translation_sections(model_output):
        return 0
    _jp_block, target_block = split_tt(
        enforce_transcript_translation(model_output)
    )
    target_body = target_body_without_speaker_header(target_block)
    return (
        len(unused_glossary_targets_in_output(model_output, jp2en))
        + int(contains_mixed_japanese_script_word(target_body))
    )


def strip_code_fences(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"^\s*(?:```|''')[^\r\n]*[\r\n]+", "", s)
    s = re.sub(r"[\r\n]*(?:```|''')\s*$", "", s)
    return s


def enforce_transcript_translation(s: str) -> str:
    if not s:
        return "Transcript:\n\nTranslation:\n"
    s = s.strip()
    s = re.sub(r'^\s*<\s*block1(?:-jp)?\s*>\s*', 'Transcript:\n', s, flags=re.I | re.M)
    s = re.sub(r'^\s*<\s*block2(?:-en)?\s*>\s*', '\n\nTranslation:\n', s, flags=re.I | re.M)

    if re.search(r'(?mi)^Transcript:\s*', s) and re.search(r'(?mi)^Translation:\s*', s):
        s = re.sub(
            r'(?is)(^Transcript:\s*.*?)(?:\n{1,3})?^Translation:\s*',
            lambda m: m.group(1).rstrip() + "\n\nTranslation:\n",
            s,
            count=1,
            flags=re.M,
        )
        return s.strip()

    parts = re.split(r'\n\s*\n', s, maxsplit=1)
    if len(parts) == 2:
        jp, en = parts
    else:
        jp, en = s, ""
    return f"Transcript:\n{jp.strip()}\n\nTranslation:\n{en.strip()}"


def split_tt(s: str) -> Tuple[str, str]:
    s = s.replace("\r\n", "\n")
    m = re.search(r'(?is)^Transcript:\s*(.*?)\n\nTranslation:\s*(.*)\s*$', s, flags=re.M)
    if not m:
        s = enforce_transcript_translation(s)
        m = re.search(r'(?is)^Transcript:\s*(.*?)\n\nTranslation:\s*(.*)\s*$', s, flags=re.M)
    jp = (m.group(1) if m else "").strip()
    en = (m.group(2) if m else "").strip()
    return jp, en


def has_transcript_translation_sections(s: str) -> bool:
    return bool(
        re.search(r"(?mi)^Transcript:\s*", s or "")
        and re.search(r"(?mi)^Translation:\s*", s or "")
    )


def extract_translation_output(s: str) -> str:
    """Accept both legacy two-section output and direct translation-only output."""
    text = (s or "").replace("\r\n", "\n").strip()
    if has_transcript_translation_sections(text):
        _jp, translation = split_tt(enforce_transcript_translation(text))
        return translation.strip()
    return re.sub(r"(?i)^\s*Translation:\s*", "", text, count=1).strip()


def cache_last_source_images(paths: List[str]) -> List[str]:
    """Keep private source copies so Explain Last works without a visible transcript."""
    os.makedirs(LAST_SRC_DIR, exist_ok=True)
    cached_paths = []
    staged = []

    for index, source_path in enumerate(paths):
        if not source_path or not os.path.isfile(source_path):
            continue
        extension = os.path.splitext(source_path)[1].lower() or ".png"
        final_path = os.path.join(LAST_SRC_DIR, f"source_{index:02d}{extension}")
        staged_path = final_path + ".tmp"
        shutil.copy2(source_path, staged_path)
        staged.append((staged_path, final_path))

    for name in os.listdir(LAST_SRC_DIR):
        if name.startswith("source_") and not name.endswith(".tmp"):
            try:
                os.remove(os.path.join(LAST_SRC_DIR, name))
            except OSError:
                pass

    for staged_path, final_path in staged:
        os.replace(staged_path, final_path)
        cached_paths.append(final_path)

    atomic_write_text(LAST_SRC, "\r\n".join(cached_paths))
    return cached_paths


def normalize_jp_speaker_line(jp_block: str) -> Tuple[str, str]:
    if not jp_block:
        return jp_block, ""
    lines = [ln.rstrip() for ln in jp_block.replace("\r\n", "\n").split("\n")]
    idx = next((i for i, ln in enumerate(lines) if ln.strip() != ""), None)
    if idx is None:
        return jp_block, ""

    first = lines[idx].strip()
    m = NAME_LINE_RE.match(first)
    if m:
        name = m.group(1).strip()
        lines[idx] = f"「{name}」"
        return "\n".join(lines).strip(), name

    return jp_block.strip(), ""


def exact_jp2en_target(name_jp: str, jp2en: List[Tuple[str, str]]) -> str:
    name_key = jp_glossary_match_key(name_jp)
    for jp, target in jp2en:
        if name_key == jp_glossary_match_key(jp):
            return target
    return ""


def translate_jp_name_to_en(name_jp: str, jp2en: List[Tuple[str, str]]) -> str:
    nm = jp_glossary_match_key(name_jp)
    exact_target = exact_jp2en_target(nm, jp2en)
    if exact_target:
        return exact_target
    if is_all_kana(nm):
        return kana_to_romaji(nm)
    return nm


def normalize_translation_name_line(en_block: str, jp2en: List[Tuple[str, str]], jp_name_hint: str = "") -> str:
    if not en_block:
        return en_block
    lines = [ln.rstrip() for ln in en_block.replace("\r\n", "\n").split("\n")]
    idx = next((i for i, ln in enumerate(lines) if ln.strip() != ""), None)
    if idx is None:
        return en_block

    first = lines[idx].strip()
    m = NAME_LINE_RE.match(first)
    if m:
        # The Japanese transcript is the source of truth for exact glossary mappings.
        # This also corrects a model spelling such as Dain when ダイン → Dyne is defined.
        exact_target = exact_jp2en_target(jp_name_hint, jp2en) if jp_name_hint else ""
        name = m.group(1).strip()
        name_en = exact_target or translate_jp_name_to_en(name, jp2en)
        lines[idx] = f"「{name_en}」"
        return "\n".join(lines).strip()

    if jp_name_hint:
        name_en = translate_jp_name_to_en(jp_name_hint, jp2en)
        lines.insert(idx, f"「{name_en}」")
        return "\n".join(lines).strip()

    return en_block.strip()


def repair_conflicting_speaker_header(
    model_output: str,
    jp2en: List[Tuple[str, str]],
) -> str:
    """Replace a confirmed conflicting target header with a deterministic fallback."""
    if not has_transcript_translation_sections(model_output):
        return model_output

    enforced = enforce_transcript_translation(model_output)
    jp_block, target_block = split_tt(enforced)
    jp_name = first_name_line(jp_block)
    if not jp_name:
        return model_output

    fallback_name = translate_jp_name_to_en(jp_name, jp2en)
    lines = target_block.replace("\r\n", "\n").split("\n")
    idx = next((i for i, line in enumerate(lines) if line.strip()), None)
    if idx is None or not NAME_LINE_RE.match(lines[idx].strip()):
        return model_output

    indentation = lines[idx][:len(lines[idx]) - len(lines[idx].lstrip())]
    lines[idx] = f"{indentation}「{fallback_name}」"
    repaired_target = "\n".join(lines).strip()
    return f"Transcript:\n{jp_block.strip()}\n\nTranslation:\n{repaired_target}"


# ==============================================================================
# Calls to providers
# ==============================================================================

def openai_model_uses_default_temperature(model_name: str) -> bool:
    """Avoid a rejected temperature parameter on reasoning models."""
    m = (model_name or "").strip().lower()
    return m.startswith(("gpt-5", "gpt-6"))


def openai_temperature_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return "temperature" in msg and ("default" in msg or "unsupported" in msg or "not supported" in msg)


def call_openai(image_paths: List[str], jp2en: List[Tuple[str, str]], request, client) -> str:
    messages = make_messages_for_openai(image_paths, jp2en)
    model_name = os.environ.get("MODEL_NAME", "gpt-4o")
    kwargs = {
        "model": model_name,
        "messages": messages,
    }
    if not openai_model_uses_default_temperature(model_name):
        kwargs["temperature"] = 0

    try:
        resp = request.send(client.chat.completions.create, chat=True, **kwargs)
    except Exception as exc:
        if "temperature" in kwargs and openai_temperature_error(exc):
            kwargs.pop("temperature", None)
            request.retries.append("temperature_rejected")
            resp = request.send(client.chat.completions.create, chat=True, **kwargs)
        else:
            raise
    return resp.choices[0].message.content or ""


def gemini_safety_settings(types):
    """Disable Gemini's adjustable content filters for faithful translation."""
    return [
        types.SafetySetting(
            category=category,
            threshold=types.HarmBlockThreshold.OFF,
        )
        for category in (
            types.HarmCategory.HARM_CATEGORY_HARASSMENT,
            types.HarmCategory.HARM_CATEGORY_HATE_SPEECH,
            types.HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT,
            types.HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT,
        )
    ]


def call_gemini(image_paths: List[str], jp2en: List[Tuple[str, str]], request, client) -> str:
    from google.genai import types

    glossary_block = build_jp2en_prompt(jp2en)
    sys_prompt = load_system_prompt() + ("\n\n" + glossary_block if glossary_block else "")

    model_name = (os.environ.get("GEMINI_MODEL_NAME", "gemini-2.5-flash") or "").strip()
    if model_name.startswith("models/"):
        model_name = model_name[len("models/"):]

    image_parts = gemini_image_parts(image_paths)

    if image_parts:
        user_parts = [types.Part.from_text(text="Process the attached image(s) and answer exactly as instructed.")]
        user_parts.extend(image_parts)
    else:
        user_parts = [types.Part.from_text(text="No image provided.")]

    contents = [
        types.Content(
            role="user",
            parts=user_parts
        )
    ]

    resp = request.send(client.models.generate_content, types=types,
        model=model_name,
        contents=contents,
        config=dict(
            system_instruction=sys_prompt,
            temperature=0,
            safety_settings=gemini_safety_settings(types),
        ),
    )

    try:
        text = getattr(resp, "text", None)
        if text:
            return text
    except Exception:
        pass

    try:
        candidates = getattr(resp, "candidates", None) or []
        out_parts = []
        for cand in candidates:
            content = getattr(cand, "content", None)
            if not content:
                continue
            parts = getattr(content, "parts", None) or []
            for part in parts:
                t = getattr(part, "text", None)
                if t:
                    out_parts.append(t)
        if out_parts:
            return "".join(out_parts)
    except Exception:
        pass

    try:
        prompt_feedback = getattr(resp, "prompt_feedback", None)
        if prompt_feedback:
            return f"(Gemini returned no text; prompt_feedback={prompt_feedback})"
    except Exception:
        pass

    return "(Gemini returned no text candidates.)"


def call_translation_provider(
    image_paths: List[str],
    jp2en: List[Tuple[str, str]],
    request, client,
) -> str:
    if request.provider == "gemini":
        return call_gemini(image_paths, jp2en, request, client)
    return call_openai(image_paths, jp2en, request, client)


# ==============================================================================
# Main translation
# ==============================================================================

def translate_images(paths: List[str],
                     jp2en: List[Tuple[str, str]],
                     en2en: List[Tuple[str, str]], request, client) -> str:
    raw = call_translation_provider(paths, jp2en, request, client)

    out = strip_code_fences(raw)
    corrective_retry_used = False
    jp_conflict_name, target_conflict_name = find_speaker_glossary_conflict(out, jp2en)
    if jp_conflict_name and target_conflict_name:
        corrective_retry_used = True
        first_out = out
        first_jp_block, _first_target_block = split_tt(
            enforce_transcript_translation(first_out)
        )
        filtered_jp2en = filter_jp2en_for_transcript(jp2en, first_jp_block)

        try:
            request.retries.append("speaker")
            retry_raw = call_translation_provider(paths, filtered_jp2en, request, client)
            retry_out = strip_code_fences(retry_raw)
            retry_jp_name, retry_target_name = speaker_names_from_output(retry_out)
            # Validate against the entries actually sent on the retry. If a removed
            # glossary target is produced independently, it may be a legitimate
            # translation shared by another Japanese spelling.
            retry_conflict = find_speaker_glossary_conflict(
                retry_out,
                filtered_jp2en,
            )
            same_jp_header = (
                jp_glossary_match_key(retry_jp_name)
                == jp_glossary_match_key(jp_conflict_name)
            )

            if (
                retry_jp_name
                and retry_target_name
                and same_jp_header
                and not any(retry_conflict)
            ):
                out = retry_out
            else:
                repair_base = retry_out if same_jp_header else first_out
                out = repair_conflicting_speaker_header(repair_base, jp2en)
        except Exception:
            # A corrective retry must never turn a usable first response into an
            # application error. Fall back to the exact glossary or local romaji.
            out = repair_conflicting_speaker_header(first_out, jp2en)

    # The speaker check above cannot detect inline corruption such as Dロス, nor
    # an unrelated glossary target inserted into dialogue. Retry these strong
    # signals once with only entries whose exact source appears in the transcript.
    if jp2en and not corrective_retry_used:
        first_suspicion = glossary_output_suspicion_score(out, jp2en)
        if first_suspicion:
            first_out = out
            first_jp_block, _first_target_block = split_tt(
                enforce_transcript_translation(first_out)
            )
            filtered_jp2en = filter_jp2en_for_transcript(
                jp2en, first_jp_block
            )
            try:
                request.retries.append("glossary")
                retry_raw = call_translation_provider(paths, filtered_jp2en, request, client)
                retry_out = strip_code_fences(retry_raw)
                retry_suspicion = glossary_output_suspicion_score(
                    retry_out, filtered_jp2en
                )
                if (
                    has_transcript_translation_sections(retry_out)
                    and retry_suspicion < first_suspicion
                ):
                    out = retry_out
            except Exception:
                # Keep the usable first response if the optional correction fails.
                pass

    try:
        cache_last_source_images(paths)
        if has_transcript_translation_sections(out):
            enforced = enforce_transcript_translation(out)
            _jp_block, _en_block = split_tt(enforced)
            _jp_block_norm, _ = normalize_jp_speaker_line(_jp_block)
            atomic_write_text(LAST_JP, _jp_block_norm.strip())
        else:
            atomic_write_text(LAST_JP, "")
    except Exception:
        pass

    postproc_mode = (
        os.environ.get("POSTPROC_MODE")
        or os.environ.get("SHOT_POSTPROC")
        or "tt"
    ).strip().lower()
    if postproc_mode == "none":
        return out.replace("\r\n", "\n").strip()

    if postproc_mode in ("translation", "en-only", "en"):
        en_block = extract_translation_output(out)
        if en2en:
            en_block = apply_en_glossary(en_block, en2en)
        en_block = _mark_translation_name_line(en_block)
        en_block = _mark_guessed_pronouns(en_block)
        return en_block.replace("\r\n", "\n").strip()

    out = enforce_transcript_translation(out)
    jp_block, en_block = split_tt(out)

    jp_block, jp_name = normalize_jp_speaker_line(jp_block)
    jp_block = _mark_transcript_name_line(jp_block)
    en_block = normalize_translation_name_line(en_block, jp2en, jp_name_hint=jp_name)

    if en2en:
        en_block = apply_en_glossary(en_block, en2en)

    en_block = _mark_translation_name_line(en_block)
    en_block = _mark_guessed_pronouns(en_block)

    final = f"Transcript:\n{jp_block.strip()}\n\nTranslation:\n{en_block.strip()}"
    return final.replace("\r\n", "\n").strip()


# ==============================================================================
# CLI
# ==============================================================================

def run_translation(images, clients, started, *, worker=False):
    """Run one complete request, including the legacy file handoff."""
    provider = os.environ.get("PROVIDER", "openai").strip().lower()
    model = (os.getenv("GEMINI_MODEL_NAME", "gemini-2.5-flash") if provider == "gemini"
             else os.getenv("MODEL_NAME", "gpt-4o"))
    request = ModelRequest("translation", provider, model, os.getenv("PROMPT_PROFILE", ""), images, started)
    request.execution = "worker_first" if worker else "one_shot"
    failure = ""
    try:
        if not images:
            raise ValueError("No source screenshot was supplied. Capture the game region again and retry.")
        client, reused = clients.get(provider)
        if worker and reused:
            request.execution = "worker_warm"
        jp_path, en_path, enabled = glossary_settings()
        jp2en = load_glossary(jp_path) if enabled else []
        en2en = load_glossary(en_path) if enabled else []
        result = translate_images(images, jp2en, en2en, request, client)
        atomic_write_text(OCR_TXT, result)
    except Exception as exc:
        request.finish(exc)
        failure = friendly_provider_error("Gemini" if provider == "gemini" else "OpenAI", exc)
        atomic_write_text(OCR_TXT, failure)
        print(f"Translation process failed: {exc}", file=sys.stderr)
    finally:
        signal_ocr_completion(failure)
        request.finish()
    return not failure


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    load_settings_env()
    clients = ProviderClients()
    try:
        return 0 if run_translation(sys.argv[1:], clients, _STARTED) else 1
    finally:
        clients.close()


if __name__ == "__main__":
    sys.exit(main())
