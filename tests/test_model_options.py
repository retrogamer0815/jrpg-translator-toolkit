"""Offline tests for request parameters, privacy, and the portable Python helpers."""
import csv
from datetime import date, timedelta
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace as NS
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from model_options import ModelRequest, effort_for, read_options
from example_sentence import call_model


class ModelOptions(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        env = patch.dict(os.environ, SETTINGS_DIR=temp.name)
        env.start()
        self.addCleanup(env.stop)
        self.ini = self.root / "control.ini"
        self.logs = self.root / "Logs"

    def rows(self):
        with next(self.logs.glob("performance_*.csv")).open(encoding="utf-8", newline="") as stream:
            return list(csv.DictReader(stream))

    def test_existing_log_keeps_its_original_column_count(self):
        self.ini.write_text("[cfg]\nperformanceLogging=1\n")
        ModelRequest("translation", "gemini", "gemini-3.5-flash-lite").finish()
        file = next(self.logs.glob("performance_*.csv"))
        with file.open(encoding="utf-8", newline="") as stream:
            old_rows = [r[:-1] for r in csv.reader(stream)]
        with file.open("w", encoding="utf-8", newline="") as stream:
            csv.writer(stream).writerows(old_rows)
        ModelRequest("translation", "openai", "gpt-6-luna").finish()
        rows = self.rows()
        self.assertEqual(len(rows), 2)
        self.assertNotIn(None, rows[1])
        self.assertEqual(rows[1]["provider"], "openai")

    def test_defaults_opt_in_and_windows_ini(self):
        for task, default in [("translation", "fastest"), ("quick_explanation", "low"),
                              ("explanation", "medium"), ("example", "low"), ("evaluation", "medium")]:
            self.assertEqual(read_options(self.root, task), (default, False))
        self.ini.write_text("[cfg]\ndebugMode=1\n[reasoning]\ntranslation=nonsense")
        ModelRequest("translation", "openai", "gpt-6-luna").finish()
        self.assertFalse(self.logs.exists())
        self.ini.write_text("[cfg]\nperformanceLogging=1\n[reasoning]\ntranslation=default\nexample=HIGH", encoding="utf-16")
        self.assertEqual(read_options(self.root, "translation"), ("default", True))
        self.assertEqual(read_options(self.root, "example"), ("high", True))
        self.assertEqual(read_options(self.root, "evaluation"), ("medium", True))

    def test_minimum_and_unknown_models(self):
        for provider, model, expected in [
            ("openai", "gpt-6-luna", "none"), ("openai", "gpt-6-luna-2026-10-10", "none"),
            ("openai", "gpt-6-astra", "low"), ("openai", "gpt-4o", None),
            ("gemini", "models/gemini-3.5-flash-lite", "minimal"), ("gemini", "gemini-3.8-flash", "low"),
            ("gemini", "gemini-3.8-flash-image", None), ("openai", "gpt-6-luna-custom", None),
        ]:
            self.assertEqual(effort_for(provider, model, "fastest"), expected)
            self.assertEqual(effort_for(provider, model, "high"), "high" if expected else None)
            self.assertIsNone(effort_for(provider, model, "default"))

    def test_optional_reasoning_fallback_once_and_no_timeout_retry(self):
        self.ini.write_text("[cfg]\nperformanceLogging=1")
        error = Exception("unsupported parameter reasoning_effort")
        error.status_code = 400
        api = Mock(side_effect=[error, NS()])
        request = ModelRequest("translation", "openai", "gpt-6-luna")
        request.send(api, chat=True, messages=[])
        self.assertEqual(api.call_args_list[0].kwargs["reasoning_effort"], "none")
        self.assertEqual(api.call_args_list[1].kwargs, {"messages": []})
        request.finish()
        row = self.rows()[0]
        self.assertEqual((row["sent"], row["retry_reasons"], row["retries"]), ("default", "reasoning_rejected", "1"))
        for code in (400, 429, 504):
            failure = Exception("invalid image" if code == 400 else "reasoning unsupported")
            failure.code = code
            api = Mock(side_effect=failure)
            with self.assertRaises(Exception):
                ModelRequest("translation", "openai", "gpt-6-luna").send(api)
            api.assert_called_once()

    def test_gemini_config_and_aggregate_token_counts(self):
        self.ini.write_text("[cfg]\nperformanceLogging=1\n[reasoning]\nquick_explanation=high")
        types = NS(ThinkingConfig=NS, GenerateContentConfig=NS)
        api = Mock(return_value=NS(usage_metadata=NS(prompt_token_count=100, candidates_token_count=12,
                                                     thoughts_token_count=0)))
        req = ModelRequest("quick_explanation", "gemini", "gemini-3.8-flash", "default_en")
        for _ in range(2):
            req.send(api, types=types, config={"temperature": 0.2})
        req.finish()
        cfg = api.call_args.kwargs["config"]
        self.assertEqual((cfg.temperature, cfg.thinking_config.thinking_level), (0.2, "HIGH"))
        row, = self.rows()
        self.assertEqual((row["input_tokens"], row["output_tokens"], row["reasoning_tokens"]), ("200", "24", "0"))
        self.assertEqual(row["prompt_name"], "default_en")

    def test_anki_request_types_and_privacy(self):
        self.ini.write_text("[cfg]\nperformanceLogging=1\n[reasoning]\nexample=high\nevaluation=low")
        api = Mock(return_value=NS(output_text="SECRET reply", usage=NS(input_tokens=42, output_tokens=15,
                                   output_tokens_details=NS(reasoning_tokens=10))))
        client = NS(responses=NS(create=api), close=lambda: None)
        with patch.dict(sys.modules, {"openai": NS(OpenAI=lambda **kwargs: client)}), \
                patch.dict(os.environ, OPENAI_API_KEY="SECRET key"):
            for kind in ("example", "evaluation"):
                call_model("openai", "gpt-6-luna", "SECRET text", request_kind=kind)
        self.assertEqual([x.kwargs["reasoning"]["effort"] for x in api.call_args_list], ["high", "low"])
        ModelRequest("translation", "openai", "gpt-6-luna", "=SECRET()", [str(self.root / "SECRET.png")]).finish(
            TimeoutError("SECRET error"))
        rows = self.rows()
        self.assertEqual([r["task"] for r in rows], ["example", "evaluation", "translation"])
        self.assertEqual(rows[1]["reasoning_tokens"], "10")
        self.assertEqual(rows[2]["status"], "timeout")
        self.assertEqual(rows[2]["reasoning_tokens"], "")
        self.assertNotIn("SECRET", str(rows))
        self.assertNotIn(str(self.root), str(rows))

    def test_retention_and_unwritable_directory(self):
        self.ini.write_text("[cfg]\nperformanceLogging=1")
        self.logs.touch()
        ModelRequest("translation", "openai", "gpt-6-luna").finish()
        self.logs.unlink()
        self.logs.mkdir()
        old = self.logs / f"performance_{date.today() - timedelta(days=31)}.csv"
        keep = [self.logs / "performance_2000-99-00.csv", self.logs / "other_2000-01-01.csv",
                self.logs / f"performance_{date.today() - timedelta(days=29)}.csv"]
        for file in [old, *keep]:
            file.touch()
        ModelRequest("example", "openai", "fixture").finish()
        self.assertFalse(old.exists())
        self.assertTrue(all(f.exists() for f in keep))

    def test_real_translation_entry_point_offline(self):
        from PIL import Image
        image = self.root / "SECRET.png"
        Image.new("RGB", (96, 42)).save(image)
        self.ini.write_text("[cfg]\nperformanceLogging=1")
        driver = self.root / "driver.py"
        driver.write_text(r'''
import json, os, runpy, socket, sys
from pathlib import Path
from types import SimpleNamespace as NS
socket.socket = lambda *a, **k: (_ for _ in ()).throw(AssertionError("network forbidden"))
sys.modules["dotenv"] = NS(load_dotenv=lambda *a, **k: None, find_dotenv=lambda **k: "")
def record(**kwargs):
    Path("params.json").write_text(json.dumps({k:v for k,v in kwargs.items() if k != "messages"}))
    return NS(choices=[NS(message=NS(content="Transcript:\nSECRET\n\nTranslation:\nSuccess"))],
              usage=NS(prompt_tokens=88,completion_tokens=25,completion_tokens_details=NS(reasoning_tokens=3)))
sys.modules["openai"] = NS(OpenAI=lambda **k: NS(chat=NS(completions=NS(create=record))))
script = sys.argv.pop(1)
runpy.run_path(script, run_name="__main__")
''', encoding="utf-8")
        env = {k:v for k,v in os.environ.items() if k.upper() in ("SYSTEMROOT", "PATH", "WINDIR", "SETTINGS_DIR")}
        env.update(TEMP=str(self.root), TMP=str(self.root), PROVIDER="openai", MODEL_NAME="gpt-6-luna",
                   OPENAI_API_KEY="SECRET", PROMPT_TEXT="SECRET", JRPG_CAPTURE_MS="32", JRPG_CAPTURE_SOURCE="selected_area")
        result = subprocess.run([sys.executable, "-B", str(driver), str(ROOT / "scripts/screenshot_translator.py"), str(image)],
                                cwd=self.root, env=env, capture_output=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(json.loads((self.root / "params.json").read_text()), {"model":"gpt-6-luna", "reasoning_effort":"none"})
        row, = self.rows()
        self.assertNotIn("SECRET", str(row))
        self.assertEqual((row["dimensions"], row["source"], row["capture_ms"]), ("96x42", "selected_area", "32"))
        self.assertEqual((row["input_tokens"], row["output_tokens"], row["reasoning_tokens"]), ("88","25","3"))
        self.assertGreaterEqual(int(row["total_ms"]), int(row["api_ms"]) + 32)
