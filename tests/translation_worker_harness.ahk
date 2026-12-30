#Requires AutoHotkey v2.0 64-bit
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
; App functions are appended by test_translation_worker.py. Only the UI,
; capture input and HTTP response are replaced. No actual overlay opens.
global ControlIni := A_ScriptDir "\Settings\control.ini"
global pythonExe := A_Args[1], translatorPy := A_ScriptDir "\scripts\screenshot_translator.py"
global __TranslationWorker := 0, __TranslationPid := 0, __TranslationRequestId := ""
global __TranslationStartedAt := 0, __TranslationExitedAt := 0, __TranslationTimeoutMs := 120000
global __CapPickBusy := false, __EXPLAIN_MODE := false, ShotBuf := []
global OcrTxt := A_Temp "\JRPG_Overlay\ocr.txt", OcrDoneTxt := A_Temp "\JRPG_Overlay\ocr.done"
global __LastOcrRaw := "", __LastOcrDoneRaw := "", __OcrText := "", __AudioText := ""
global capturePath := A_ScriptDir "\日本語 capture.png"
OnError((e, *) => (FileAppend(e.Line " " e.Message Chr(10), "**"), ExitApp(1)))
OnExit((*) => StopTranslationWorker())
Main()
ExitApp(0)

Check(condition, message) {
    if !condition
        throw Error(message)
}

WaitDone() {
    global __TranslationRequestId
    started := A_TickCount
    while __TranslationRequestId != "" {
        CheckTranslationProcess()
        PollOcrFile()
        Check(A_TickCount - started < 15000, "Worker failed to return")
        Sleep(15)
    }
}

Translate(source := "normal", count := 1) {
    global capturePath, __TranslationWorker, __TranslationPid, __OcrText
    files := count = 2 ? [capturePath, capturePath] : [capturePath]
    Check(flushTranslate(files, 32, source), "Dispatch failed")
    Check(!flushTranslate(files), "Busy request accepted")
    WaitDone()
    Check(InStr(__OcrText, "Fixture result"), "Unexpected translation")
    Check(!__TranslationPid, "Busy PID not cleared")
}

Main() {
    global ControlIni, capturePath, __TranslationWorker, __TranslationTimeoutMs, __OcrText
    PrewarmTranslationWorker()
    Critical("Off")
    Check(IsObject(__TranslationWorker), "Prewarm failed")
    pid := __TranslationWorker.pid
    FileAppend(pid, "worker-pid.txt")
    if A_Args.Length > 1 {
        Sleep(30000)
        throw Error("Parent was not stopped")
    }
    Translate()
    Translate("selected_area")
    Translate("buffer", 2)
    IniWrite("openai", ControlIni, "cfg", "imgProvider")
    IniWrite("high", ControlIni, "reasoning", "translation")
    IniWrite("other", ControlIni, "cfg", "promptProfile")
    Translate()
    IniWrite("gpt-6.2-sol", ControlIni, "cfg", "imgModel")
    Translate()
    FileDelete("Settings\.env")
    FileAppend("OPENAI_API_KEY=updated-key" Chr(10), "Settings\.env", "UTF-8-RAW")
    Translate()
    Check(__TranslationWorker.pid = pid, "Lost reusable worker")
    IniWrite("fixture-timeout", ControlIni, "cfg", "imgModel")
    Check(flushTranslate([capturePath]), "Timeout dispatch")
    WaitDone()
    Check(InStr(__OcrText, "timed out"), "Provider timeout not reported")
    IniWrite("gpt-6-luna", ControlIni, "cfg", "imgModel")
    Translate()
    Check(__TranslationWorker.pid = pid, "Timeout broke the worker")

    IniWrite("fixture-crash", ControlIni, "cfg", "imgModel")
    Check(flushTranslate([capturePath]), "Crash dispatch")
    WaitDone()
    PollOcrFile()
    Check(InStr(__OcrText, "ended without returning"), "Crash not reported")
    IniWrite("gpt-6-luna", ControlIni, "cfg", "imgModel")
    Translate()
    Check(IsObject(__TranslationWorker) && __TranslationWorker.pid != pid, "Crash recovery failed")
    IniWrite("fixture-hang", ControlIni, "cfg", "imgModel")
    __TranslationTimeoutMs := 600
    Check(flushTranslate([capturePath]), "Watchdog dispatch")
    WaitDone()
    PollOcrFile()
    Check(!IsObject(__TranslationWorker) && InStr(__OcrText, "timed out"), "Watchdog failed")
    __TranslationTimeoutMs := 120000
    IniWrite("gpt-6-luna", ControlIni, "cfg", "imgModel")
    Translate()
    IniWrite("0", ControlIni, "cfg", "persistentTranslationWorker")
    Translate()
    Check(!IsObject(__TranslationWorker), "Worker outlived switch")
    IniWrite("1", ControlIni, "cfg", "persistentTranslationWorker")
    FileMove("scripts\translation_worker.py", "scripts\disabled.py")
    Translate()
    Check(!IsObject(__TranslationWorker), "Missing worker did not fall back")
    FileMove("scripts\disabled.py", "scripts\translation_worker.py")
    Translate()
    Check(IsObject(__TranslationWorker), "Worker did not resume")
    StopTranslationWorker()
}

ResolvePath(p) => p
OverlayApiKeyConfigured(*) => true
OverlayMissingApiKeyText(*) => ""
ShowOverlayStatus(*) => 0
HideOverlayStatus(*) => 0
ScrollOutputToTop(*) => 0
RenderCombined(*) => 0
showText(*) => 0
Dbg(*) => 0
RegisterScreenshotForStartupCleanup(*) => 0
EnsureIniDefault(*) => 0
