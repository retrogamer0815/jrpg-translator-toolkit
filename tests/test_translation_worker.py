"""Windows integration check for the actual overlay-to-worker dispatch path.

Uses local HTTP fixtures, dummy keys and temporary app data. Run with the
bundled Python and AutoHotkey v2 installed, without starting JRPG Translator.
"""
import csv
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import time
import unittest

ROOT = Path(__file__).resolve().parents[1]
AHK = Path(os.environ.get("ProgramFiles", "C:/Program Files")) / "AutoHotkey/v2/AutoHotkey64.exe"

# Prepended only to the two temporary entry points. Block sockets before
# loading provider libraries, then exercise the actual SDK request builders.
OFFLINE = r'''
import sys, os, time, json
from pathlib import Path

def deny_network(event, args):
    if event in ("socket.connect", "socket.getaddrinfo", "socket.sendto", "socket.bind"):
        raise RuntimeError("Network disabled")
sys.addaudithook(deny_network)
import httpx

def respond(self, request, *args, **kwargs):
    payload = json.loads(request.content)
    gemini = "contents" in payload
    if gemini:
        model = "gemini"
        count = sum("inlineData" in item or "inline_data" in item for item in payload["contents"][0]["parts"])
    else:
        model = payload["model"]
        count = sum(1 for msg in payload["messages"] if isinstance(msg.get("content"),list)
                    for part in msg["content"] if part["type"]=="image_url")
    with open("calls.jsonl","a",encoding="utf-8") as s:
        print(json.dumps([model, count, "ALTERNATE" in str(payload),
                          request.headers.get("authorization") == "Bearer updated-key",
                          payload.get("reasoning_effort")]), file=s)
    if model == "fixture-timeout":
        raise httpx.ReadTimeout("offline timeout",request=request)
    if model == "fixture-crash":
        os._exit(5)
    if model == "fixture-hang":
        time.sleep(20)
    text = "Transcript:\n町へ行こう。\n\nTranslation:\nFixture result"
    if gemini:
        body = {"candidates":[{"content":{"role":"model","parts":[{"text":text}]},"finishReason":"STOP"}]}
    else:
        body = {"id":"fixture","object":"chat.completion","created":1,"model":model,
                "choices":[{"index":0,"message":{"role":"assistant","content":text},"finish_reason":"stop"}]}
    return httpx.Response(200,json=body,request=request)

httpx.Client.send = respond
'''


@unittest.skipUnless(sys.platform == "win32" and AHK.is_file(), "Needs Windows and AHK v2")
class WorkerTest(unittest.TestCase):
    def setUp(self):
        from PIL import Image
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        base = self.base = Path(tmp.name)
        scripts = base / "scripts"
        settings = base / "Settings"
        scripts.mkdir()
        (settings / "prompts").mkdir(parents=True)
        for f in ("screenshot_translator.py", "model_options.py", "translation_worker.py"):
            code = (ROOT / "scripts" / f).read_text(encoding="utf-8-sig")
            (scripts / f).write_text(("" if f == "model_options.py" else OFFLINE) + code, encoding="utf-8")
        (settings / "control.ini").write_text(
            "[cfg]\nperformanceLogging=1\nimgProvider=gemini\nimgModel=gpt-6-luna\n"
            "geminiImgModel=gemini-3.5-flash-lite\nuseTerminologyOverrides=0\n"
            "persistentTranslationWorker=1\n[reasoning]\ntranslation=fastest\n", encoding="utf-16")
        (settings / ".env").write_text("GEMINI_API_KEY=fake\nOPENAI_API_KEY=fake\n", encoding="utf-8")
        (settings / "prompts/other.txt").write_text("ALTERNATE", encoding="utf-8")
        Image.new("RGB", (192, 90), "blue").save(base / "日本語 capture.png")
        overlay = (ROOT / "bin/overlay.ahk").read_text(encoding="utf-8-sig")
        test = (ROOT / "tests/translation_worker_harness.ahk").read_text(encoding="utf-8-sig")
        for fn in ("TranslationWorkerEnabled", "PrewarmTranslationWorker", "StartTranslationWorker",
                   "StopTranslationWorker", "TranslationJsonString", "TranslationWorkerPayload",
                   "TryTranslationWorker", "flushTranslate", "FlushTranslateCore", "RemoveAcceptedCaptures",
                   "ExportGlossaryEnv", "CheckTranslationProcess", "WriteTranslationTerminalResult",
                   "TryReadOverlayFile", "PollOcrFile"):
            test += "\n" + re.search(r"(?ms)^" + fn + r"\([^\n]*\) *\{.*?^\}", overlay)[0] + "\n"
        (base / "test.ahk").write_text(test,encoding="utf-8-sig")
        self.cmd = [str(AHK), "/ErrorStdOut=UTF-8", str(base / "test.ahk"), sys.executable]
        env = {k:v for k,v in os.environ.items() if k.upper() in
               ("SYSTEMROOT","WINDIR","PATH","COMSPEC","SYSTEMDRIVE","PATHEXT")}
        env.update({k:tmp.name for k in ("TEMP","TMP","USERPROFILE","LOCALAPPDATA","APPDATA")})
        self.options = dict(cwd=base, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            creationflags=subprocess.CREATE_NO_WINDOW)

    def test_worker(self):
        result = subprocess.run(self.cmd, timeout=60, **self.options)
        self.assertEqual(result.returncode, 0, result.stdout.decode("utf8",errors="replace"))
        self.assertNotIn(b"Warning:", result.stdout)
        calls = [json.loads(line) for line in (self.base / "calls.jsonl").read_text().splitlines()]
        self.assertEqual(len(calls), 15)
        self.assertEqual([r[1] for r in calls[:3]], [1,1,2])
        self.assertEqual(calls[3], ["gpt-6-luna",1,True,False,"high"])
        self.assertEqual(calls[5], ["gpt-6.2-sol",1,True,True,"high"])
        for case in ("fixture-crash", "fixture-hang", "fixture-timeout"):
            self.assertEqual(sum(r[0]==case for r in calls),1)
        with next((self.base / "Settings/Logs").glob("performance_*.csv")).open(encoding="utf-8") as log:
            rows = list(csv.DictReader(log))
        self.assertEqual(len(rows), len(calls)-2)
        self.assertEqual([r["execution"] for r in rows[1:6]],
                         ["worker_warm","worker_warm","worker_first","worker_warm","worker_first"])
        self.assertEqual([r["execution"] for r in rows[-3:-1]], ["one_shot","one_shot"])
        self.assertEqual((rows[1]["source"],rows[1]["capture_ms"]), ("selected_area","32"))
        self.assertEqual(rows[6]["status"],"timeout")
        self.assertTrue(all(0 <= int(r["total_ms"]) < 15000 for r in rows))
        folder = self.base / "JRPG_Overlay"
        self.assertIn("町へ", (folder/"last_jp.txt").read_text(encoding="utf-8"))
        self.assertEqual(Path((folder/"last_src.txt").read_text(encoding="utf-8").strip()).read_bytes(),
                         (self.base/"日本語 capture.png").read_bytes())

    def test_forced_parent_exit(self):
        import ctypes
        kernel = ctypes.WinDLL("kernel32")
        kernel.OpenProcess.restype = ctypes.c_void_p
        with subprocess.Popen(self.cmd + ["parent-exit"], **self.options) as parent:
            try:
                marker = self.base / "worker-pid.txt"
                deadline = time.monotonic() + 8
                while not (marker.is_file() and marker.stat().st_size) and time.monotonic() < deadline:
                    time.sleep(.05)
                pid = int(marker.read_text())
                handle = ctypes.c_void_p(kernel.OpenProcess(0x100000, False, pid))
                self.assertTrue(handle.value)
                self.addCleanup(kernel.CloseHandle,handle)
                self.assertEqual(kernel.WaitForSingleObject(handle,0),258)
            finally:
                parent.kill()
                parent.wait(timeout=5)
            self.assertEqual(kernel.WaitForSingleObject(handle,5000),0)


if __name__ == "__main__":
    unittest.main()
