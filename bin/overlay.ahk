#Requires AutoHotkey v2.0
#SingleInstance Off
#Warn
#NoTrayIcon
; Translator and Explainer overlay process.
; === Taskbar grouping: shared AppUserModelID ===
DllCall("shell32\SetCurrentProcessExplicitAppUserModelID", "wstr", "JRPGTranslator", "int")
FileEncoding("UTF-8")
global SCRIPT_PID := DllCall("kernel32\GetCurrentProcessId")

; ----- App root detection (so overlay can live in .\bin) -----
global APP_ROOT := ""
; 1) CLI: --root "<path>"
for i, a in A_Args {
    if (a = "--root" && i < A_Args.Length) {
        APP_ROOT := A_Args[i+1]
        break
    }
}
; 2) Environment variable
if (!APP_ROOT)
    APP_ROOT := EnvGet("APP_ROOT")
; 3) If running from .\bin manually, use parent folder; else A_ScriptDir
if (!APP_ROOT) {
    if RegExMatch(A_ScriptDir, 'i)\\bin$') {
        APP_ROOT := SubStr(A_ScriptDir, 1, InStr(A_ScriptDir, "\",, -1)-1)
    } else {
        APP_ROOT := A_ScriptDir
    }
}
APP_ROOT := ExpandEnv(APP_ROOT)

; ===================== Helpers =====================
IsWindowTopmost(hwnd) {
    ; WS_EX_TOPMOST = 0x00000008
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd, "int")
        return false
    ; Native lookup also works for hidden windows and safely returns zero if
    ; the HWND disappears. AHK's active/visible-window lookup can throw here.
    return (DllCall("user32\GetWindowLongW", "ptr", hwnd, "int", -20, "uint") & 0x8) != 0
}

HexToBGR(hex) {
    v  := "0x" hex
    rr := (v >> 16) & 0xFF
    gg := (v >> 8)  & 0xFF
    bb :=  v        & 0xFF
    return (bb << 16) | (gg << 8) | rr
}
MakeBrush(hex) => DllCall("gdi32\CreateSolidBrush", "int", HexToBGR(hex), "ptr")

ARGB_FromHex(hex, alpha := 255) {
    local v := "0x" hex
    local r := (v >> 16) & 0xFF
    local g := (v >> 8)  & 0xFF
    local bl := v        & 0xFF
    return (alpha << 24) | (bl << 16) | (g << 8) | r
}

; ---[ RichEdit helpers ]-------------------------------------------------------
; === Color helpers ===

global __OVERLAY_PRIVATE_FONTS := []

LoadOverlayPrivateFonts() {
    global __OVERLAY_PRIVATE_FONTS
    seenFontPaths := Map()
    for fontDir in [A_ScriptDir "\fonts", A_ScriptDir "\..\fonts"] {
        if !DirExist(fontDir)
            continue
        for fontExt in ["ttf", "otf", "ttc"] {
            Loop Files fontDir "\*." fontExt, "F" {
                fontPath := A_LoopFileFullPath
                fontKey := StrLower(fontPath)
                if seenFontPaths.Has(fontKey)
                    continue
                seenFontPaths[fontKey] := true
                if DllCall("gdi32\AddFontResourceExW", "wstr", fontPath, "uint", 0x10, "ptr", 0, "int") ; FR_PRIVATE
                    __OVERLAY_PRIVATE_FONTS.Push(fontPath)
            }
        }
    }
}

UnloadOverlayPrivateFonts() {
    global __OVERLAY_PRIVATE_FONTS
    if !IsObject(__OVERLAY_PRIVATE_FONTS)
        return
    for fontPath in __OVERLAY_PRIVATE_FONTS
        try DllCall("gdi32\RemoveFontResourceExW", "wstr", fontPath, "uint", 0x10, "ptr", 0, "int")
    __OVERLAY_PRIVATE_FONTS := []
}

; === Color helpers (single source of truth) ===
NormalizeRgb(rgb) {
    ; Accept:
    ;  - numeric types: 0xRRGGBB or decimal
    ;  - "#RRGGBB", "0xRRGGBB", "RRGGBB"
    ;  - pure-digit strings: if length=6 -> treat as hex (e.g. "008040"), else decimal
    if (rgb is Number)
        return (rgb + 0) & 0xFFFFFF

    s := Trim(rgb)
    if (SubStr(s,1,1) = "#")
        s := SubStr(s,2)
    if (SubStr(s,1,2) = "0x" || SubStr(s,1,2) = "0X")
        s := SubStr(s,3)

    ; Pure digits?
    if RegExMatch(s, "^\d+$") {
        ; Exactly 6 digits: assume it's a hex RRGGBB like "008040"
        if (StrLen(s) = 6)
            return ("0x" s) + 0
        ; Otherwise treat as decimal (e.g., "1710822")
        return (s + 0) & 0xFFFFFF
    }

    ; Hex string form "RRGGBB"
    if !RegExMatch(s, "^[0-9A-Fa-f]{6}$")
        throw Error("NormalizeRgb: invalid RGB '" rgb "'")
    return ("0x" s) + 0
}

ColorToBGR(rgb) {
    v := NormalizeRgb(rgb)
    return ((v & 0xFF) << 16) | (v & 0xFF00) | ((v >> 16) & 0xFF)
}

ToHex6(rgb) {
    v := NormalizeRgb(rgb)
    return Format("{:06X}", v)
}

SetRichEditBg(ctrl, rgb) {
    static EM_SETBKGNDCOLOR := 0x0443
    if (!ctrl || !ctrl.Hwnd)
        return
    try bgr := ColorToBGR(rgb)
    catch as e {
        Dbg("SetRichEditBg: invalid rgb '" rgb "' -> " e.Message)
        return
    }
    SendMessage(EM_SETBKGNDCOLOR, 0, bgr, ctrl.Hwnd)
    DllCall("User32\InvalidateRect", "ptr", ctrl.Hwnd, "ptr", 0, "int", true)
    DllCall("User32\UpdateWindow",   "ptr", ctrl.Hwnd)
}

HideOutputCaret(*) {
    global OutputCtl
    if !(IsSet(OutputCtl) && OutputCtl && OutputCtl.Hwnd)
        return

    ; RichEdit can recreate its caret after activation, selection, or theme work.
    ; A thread can own only one caret, so destroying this GUI thread's caret is
    ; safe even when Windows briefly reports focus on a different child control.
    DllCall("user32\HideCaret", "ptr", OutputCtl.Hwnd)
    DllCall("user32\HideCaret", "ptr", 0)
    DllCall("user32\DestroyCaret")
}

DeferredHideOutputCaret(*) {
    HideOutputCaret()
}

QueueHideOutputCaret(*) {
    HideOutputCaret()
    ; Keep this one-shot callback separate from the periodic suppression timer.
    ; Reusing HideOutputCaret here would replace its 25 ms timer period.
    SetTimer(DeferredHideOutputCaret, -1)
}

StartOutputCaretSuppression(*) {
    QueueHideOutputCaret()
    SetTimer(HideOutputCaret, 25)
}

StopOutputCaretSuppression(*) {
    SetTimer(HideOutputCaret, 0)
    SetTimer(DeferredHideOutputCaret, 0)
}

FocusOverlaySink(*) {
    global Overlay, FocusSink
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd
      && IsSet(FocusSink) && FocusSink && FocusSink.Hwnd)
        return

    ; SetFocus can implicitly activate a top-level window. Only redirect focus
    ; when the overlay is already foreground; never claim it from a game.
    if (DllCall("user32\GetForegroundWindow", "ptr") != Overlay.Hwnd)
        return
    DllCall("user32\SetFocus", "ptr", FocusSink.Hwnd)
}

QueueFocusOverlaySink(*) {
    FocusOverlaySink()
    SetTimer(FocusOverlaySink, -1)
}

RefocusOverlaySink(wParam, lParam, msg, hwnd) {
    global Overlay
    if (IsSet(Overlay) && Overlay && hwnd = Overlay.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
    }
}

HideOutputCaretOnFocus(wParam, lParam, msg, hwnd) {
    global OutputCtl
    if (IsSet(OutputCtl) && OutputCtl && hwnd = OutputCtl.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
    }
}

ShowWindowNoActivate(hwnd) {
    if !hwnd
        return false
    static SW_SHOWNOACTIVATE := 4
    static SWP_NOSIZE := 0x0001, SWP_NOMOVE := 0x0002
    static SWP_NOZORDER := 0x0004, SWP_NOACTIVATE := 0x0010
    static SWP_SHOWWINDOW := 0x0040
    DllCall("user32\ShowWindow", "ptr", hwnd, "int", SW_SHOWNOACTIVATE)
    DllCall("user32\SetWindowPos", "ptr", hwnd, "ptr", 0
        , "int", 0, "int", 0, "int", 0, "int", 0
        , "uint", SWP_NOSIZE | SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW)
    return true
}

ApplyConfiguredStartupZOrder(*) {
    global Overlay, IsTop
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd) || IsTop
        return

    ; A newly shown non-topmost window still starts at the front of the normal
    ; Z-order. Keep it running, but place it behind the emulator without focus.
    static HWND_NOTOPMOST := -2, HWND_BOTTOM := 1
    static SWP_NOSIZE := 0x0001, SWP_NOMOVE := 0x0002, SWP_NOACTIVATE := 0x0010
    flags := SWP_NOSIZE | SWP_NOMOVE | SWP_NOACTIVATE
    DllCall("user32\SetWindowPos", "ptr", Overlay.Hwnd, "ptr", HWND_NOTOPMOST
        , "int", 0, "int", 0, "int", 0, "int", 0, "uint", flags)
    DllCall("user32\SetWindowPos", "ptr", Overlay.Hwnd, "ptr", HWND_BOTTOM
        , "int", 0, "int", 0, "int", 0, "int", 0, "uint", flags)
}

BlockOutputMouse(wParam, lParam, msg, hwnd) {
    global OutputCtl
    if (IsSet(OutputCtl) && OutputCtl && hwnd = OutputCtl.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
        return 0
    }
}

OutputMouseActivate(wParam, lParam, msg, hwnd) {
    global OutputCtl
    if (IsSet(OutputCtl) && OutputCtl && hwnd = OutputCtl.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
        return 4 ; MA_NOACTIVATEANDEAT
    }
}

OutputHitTest(wParam, lParam, msg, hwnd) {
    global OutputCtl
    if (IsSet(OutputCtl) && OutputCtl && hwnd = OutputCtl.Hwnd)
        return -1 ; HTTRANSPARENT
}

SetTaskbarIcon(hwnd, icoPath) {
    if (!hwnd || !FileExist(icoPath))
        return false
    IMAGE_ICON := 1, LR_LOADFROMFILE := 0x10, LR_DEFAULTSIZE := 0x40
    hBig := DllCall("LoadImage", "ptr", 0, "str", icoPath, "uint", IMAGE_ICON
                  , "int", 0, "int", 0, "uint", LR_LOADFROMFILE|LR_DEFAULTSIZE, "ptr")
    hSmall := DllCall("LoadImage", "ptr", 0, "str", icoPath, "uint", IMAGE_ICON
                   , "int", 16, "int", 16, "uint", LR_LOADFROMFILE, "ptr")
    if (hBig)
        SendMessage(0x0080, 1, hBig, , "ahk_id " hwnd)
    if (hSmall)
        SendMessage(0x0080, 0, hSmall, , "ahk_id " hwnd)
    OnExit((*) => (
        hBig   && DllCall("DestroyIcon","ptr",hBig),
        hSmall && DllCall("DestroyIcon","ptr",hSmall)
    ))
    return true
}

; ---[ GDI brush helper ]-------------------------------------------------------
ReplaceBrush(&hBrush, rgb) {
    if (hBrush)
        DllCall("DeleteObject", "ptr", hBrush)
    ; RGB -> BGR for GDI
    bgr := ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF)
    hBrush := DllCall("CreateSolidBrush", "uint", bgr, "ptr")
}

HideOSRim(hwnd) {
    global OUTER_W, INNER_W, Overlay

    ; ---- constants ----
    static GWL_STYLE    := -16
    static GWL_EXSTYLE  := -20
    static WS_CAPTION      := 0x00C00000
    static WS_THICKFRAME   := 0x00040000
    static SWP_NOSIZE       := 0x0001
    static SWP_NOMOVE       := 0x0002
    static SWP_NOZORDER     := 0x0004
    static SWP_FRAMECHANGED := 0x0020

    ; locals (avoid #Warn shadowing)
    local s, exs
    s   := DllCall("GetWindowLongPtr", "ptr", hwnd, "int", GWL_STYLE,   "ptr")
    exs := DllCall("GetWindowLongPtr", "ptr", hwnd, "int", GWL_EXSTYLE, "ptr")

    if (IsWindows10()) {
        ; --- Windows 10: keep resizable rim, no classic title text
        ; NormalizeUnifiedWindowStyle() already ensures INNER_W is 1 here.
        s := (s | WS_THICKFRAME) & ~WS_CAPTION
        DllCall("SetWindowLongPtr", "ptr", hwnd, "int", GWL_STYLE,   "ptr", s,   "ptr")
        DllCall("SetWindowLongPtr", "ptr", hwnd, "int", GWL_EXSTYLE, "ptr", exs, "ptr")
        ; (No GUI caption/border toggles on Win10)
    } else {
        ; --- Windows 11+: keep WS_THICKFRAME (for resizing), remove caption.
        ; We use DWM attributes to suppress any visible rim.
        if (INNER_W = 0) {
            ; Frameless look, still resizable
            s := (s | WS_THICKFRAME) & ~WS_CAPTION
            if IsSet(Overlay)
                Overlay.Opt("-Caption +Resize")
        } else {
            ; Rim-only look (no title bar), resizable
            s := (s | WS_THICKFRAME) & ~WS_CAPTION
            if IsSet(Overlay)
                Overlay.Opt("-Caption +Resize")
        }
		
        ; --- DWM attributes to hide the white rim / keep visuals clean ---
        try {
            ; DWMWA_NCRENDERING_POLICY = 2 (ENABLED)
            ncrp := 2
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 2, "int*", ncrp, "int", 4)

            ; DWMWA_WINDOW_CORNER_PREFERENCE = 33 (slight/default)
            corner := 1
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 33, "int*", corner, "int", 4)

            ; DWMWA_BORDER_COLOR = 34 (use 0 when fully rimless)
            clr := (OUTER_W = 0 && INNER_W = 0) ? 0 : HexToBGR(BDR_OUT)
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 34, "int*", clr, "int", 4)

            ; DWMWA_CAPTION_COLOR = 35 (match background-ish to avoid glow)
            capClr := HexToBGR(BDR_OUT)
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 35, "int*", capClr, "int", 4)

            ; DWMWA_SYSTEMBACKDROP_TYPE = 38 (0/1 = off)
            noBackdrop := 1
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 38, "int*", noBackdrop, "int", 4)

            ; DWMWA_USE_IMMERSIVE_DARK_MODE = 20 (0 = light) to prevent white rim injection
            dark := 0
            DllCall("dwmapi\DwmSetWindowAttribute", "ptr", hwnd, "int", 20, "int*", dark, "int", 4)
        }
        DllCall("SetWindowLongPtr", "ptr", hwnd, "int", GWL_STYLE,   "ptr", s,   "ptr")
        DllCall("SetWindowLongPtr", "ptr", hwnd, "int", GWL_EXSTYLE, "ptr", exs, "ptr")
    }

    ; Recalculate non-client metrics without moving/resizing
    DllCall("user32\SetWindowPos"
        , "ptr", hwnd, "ptr", 0
        , "int", 0, "int", 0, "int", 0, "int", 0
        , "uint", SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED)
    return
}

IsWindows10() {
    ; Win11 has build >= 22000. Everything below is Win10/older.
    local verParts
    if (SubStr(A_OSVersion, 1, 4) = "10.0") {
        verParts := StrSplit(A_OSVersion, ".")
        return (verParts.Length >= 3 && verParts[3] < 22000)
    }
    return false
}

NormalizeBordersForWin10() {
    global OUTER_W, INNER_W
    ; Win10 safety: never allow INNER_W to be 0 (prevents resize loss)
    if (IsWindows10() && INNER_W = 0) {
        INNER_W := 1
    }
}

NormalizeUnifiedWindowStyle() {
    global BOX_BG, BDR_OUT, BDR_IN, OUTER_W, INNER_W
    ; Border controls are intentionally internal now. Keep the whole client area
    ; one color while retaining the 1px Windows 10 resize safety requirement.
    BDR_OUT := BOX_BG
    BDR_IN := BOX_BG
    OUTER_W := 0
    INNER_W := 0
    NormalizeBordersForWin10()
}

; --- Win11 frameless resize hit-test (keeps Win10 untouched) ---
global __HT_HOOK := false

UpdateFramelessResizeHook() {
    global __HT_HOOK, Overlay, INNER_W
    ; Only enable on Windows 11+ AND when INNER_W == 0 (truly frameless).
    if (!IsWindows10() && IsSet(Overlay) && IsObject(Overlay) && Overlay && INNER_W = 0) {
        if (!__HT_HOOK) {
            OnMessage(0x0084, NCHitTest) ; WM_NCHITTEST
            __HT_HOOK := true
        }
    } else if (__HT_HOOK) {
        ; Remove the hook so normal behavior applies elsewhere.
        OnMessage(0x0084, 0)
        __HT_HOOK := false
    }
}

NCHitTest(wParam, lParam, msg, hwnd) {
    global Overlay, INNER_W
    ; Guard: only for our overlay window, on Win11+, frameless mode.
    if (IsWindows10() || !IsSet(Overlay) || hwnd != Overlay.Hwnd || INNER_W != 0)
        return  ; let default handling run

    ; Get screen coordinates from lParam (signed 16-bit)
    sx := lParam & 0xFFFF
    sy := (lParam >> 16) & 0xFFFF
    if (sx & 0x8000)
        sx := sx - 0x10000
    if (sy & 0x8000)
        sy := sy - 0x10000

    ; Window rect in screen coords
    rc := Buffer(16, 0)
    DllCall("user32\GetWindowRect", "ptr", hwnd, "ptr", rc)
    left   := NumGet(rc, 0, "int")
    top    := NumGet(rc, 4, "int")
    right  := NumGet(rc, 8, "int")
    bottom := NumGet(rc,12, "int")
    w := right - left
    h := bottom - top

    rx := sx - left
    ry := sy - top

    ; Grip thickness: DPI-aware, minimum ~6px at 96 DPI
    dpi := GetWindowDPI(hwnd)
    grip := Max(6, Round(dpi / 16.0))  ; 96/16 = 6

    ; Determine edges
    leftEdge   := (rx < grip)
    rightEdge  := (rx >= w - grip)
    topEdge    := (ry < grip)
    bottomEdge := (ry >= h - grip)

    ; Corners first
    if (topEdge && leftEdge)
        return 13  ; HTTOPLEFT
    if (topEdge && rightEdge)
        return 14  ; HTTOPRIGHT
    if (bottomEdge && leftEdge)
        return 16  ; HTBOTTOMLEFT
    if (bottomEdge && rightEdge)
        return 17  ; HTBOTTOMRIGHT

    ; Sides
    if (topEdge)
        return 12  ; HTTOP
    if (leftEdge)
        return 10  ; HTLEFT
    if (rightEdge)
        return 11  ; HTRIGHT
    if (bottomEdge)
        return 15  ; HTBOTTOM

    ; Otherwise, don't interfere (client area stays normal so text selection works)
    return
}

GetWindowDPI(hwnd) {
    dpi := 96
    try dpi := DllCall("user32\GetDpiForWindow", "ptr", hwnd, "uint")
    return (dpi > 0) ? dpi : 96
}

PickInstalledFont(fonts*) {
    for f in fonts {
        h := DllCall("gdi32\CreateFont","int",0,"int",0,"int",0,"int",0,"int",400
            ,"uint",0,"uint",0,"uint",0,"uint",0,"uint",0,"uint",0,"uint",0,"str",f,"ptr")
        if (h) {
            DllCall("gdi32\DeleteObject","ptr",h)
            return f
        }
    }
    return "Segoe UI"
}
SafeDelete(path) {
    try if FileExist(path)
        FileDelete(path)
}
ExpandEnv(str) {
    if !str
        return ""
    capLen := 32767, buf := Buffer(capLen*2, 0)
    DllCall("Kernel32\ExpandEnvironmentStringsW","str",str,"ptr",buf,"int",capLen,"int")
    return StrGet(buf, "UTF-16")
}
ResolvePath(p) {
    if !p
        return ""
    expanded := ExpandEnv(p)
    if RegExMatch(expanded, 'i)^(?:[A-Z]:\\|\\\\)')
        return expanded
    base := (IsSet(APP_ROOT) && APP_ROOT) ? APP_ROOT : A_ScriptDir
    if RegExMatch(expanded, 'i)^(?:\./|\.\\|\.\./|\.\.\\)')
        return base "\" expanded
    return base "\" expanded
}

OverlayNormalizeApiSecret(value) {
    value := Trim(value)
    if (StrLen(value) >= 2) {
        firstChar := SubStr(value, 1, 1)
        lastChar := SubStr(value, -1)
        if ((firstChar = Chr(34) && lastChar = Chr(34))
          || (firstChar = "'" && lastChar = "'"))
            value := SubStr(value, 2, StrLen(value) - 2)
    }
    return Trim(value)
}

OverlayDotEnvValue(envBody, keyName) {
    if (envBody = "")
        return ""
    if RegExMatch(envBody, "im)^\x{FEFF}?\s*" keyName "\s*=\s*(.*)$", &keyMatch)
        return OverlayNormalizeApiSecret(keyMatch[1])
    return ""
}

OverlayApiKeyConfigured(provider) {
    global APP_ROOT
    provider := StrLower(Trim(provider))
    if (provider = "gemini") {
        keyNames := ["GEMINI_API_KEY", "GOOGLE_API_KEY", "GEMINI_LOCAL_KEY", "GOOGLE_LOCAL_KEY"]
        fileVarName := "GEMINI_API_KEY_FILE"
    } else if (provider = "openai") {
        keyNames := ["OPENAI_API_KEY", "OPENAI_LOCAL_KEY", "OPENAI_API_KEY_LOCAL", "OPENAI_KEY"]
        fileVarName := "OPENAI_API_KEY_FILE"
    } else {
        return true
    }

    envBody := ""
    for candidateEnvPath in [APP_ROOT "\Settings\.env", APP_ROOT "\.env"] {
        if FileExist(candidateEnvPath) {
            try envBody := FileRead(candidateEnvPath, "UTF-8")
            break
        }
    }

    for keyName in keyNames {
        if (OverlayNormalizeApiSecret(EnvGet(keyName)) != ""
          || OverlayDotEnvValue(envBody, keyName) != "")
            return true
    }

    keyFile := OverlayNormalizeApiSecret(EnvGet(fileVarName))
    if (keyFile = "")
        keyFile := OverlayDotEnvValue(envBody, fileVarName)
    if (keyFile != "") {
        keyFile := ResolvePath(keyFile)
        if FileExist(keyFile) {
            try if (Trim(FileRead(keyFile, "UTF-8")) != "")
                return true
        }
    }
    return false
}

OverlayMissingApiKeyText(provider) {
    provider := StrLower(Trim(provider))
    if (provider = "gemini")
        return "Gemini API key missing.`n`nAdd it in the API Keys tab, or set GEMINI_API_KEY (or GOOGLE_API_KEY) in Windows Environment Variables and restart JRPG Translator."
    return "OpenAI API key missing.`n`nAdd it in the API Keys tab, or set OPENAI_API_KEY in Windows Environment Variables and restart JRPG Translator."
}

; --- Private fonts from .\fonts (FR_PRIVATE, process-local) ---------------------
LoadPrivateFonts(){
    static loaded := false
    if (loaded)
        return
        dir := ResolvePath(".\fonts")
    if DirExist(dir) {
        for ext in ["ttf","otf","ttc"] {
            Loop Files, dir "\*." ext, "F" {
                try DllCall("AddFontResourceEx", "str", A_LoopFileFullPath, "uint", 0x10, "ptr", 0)
            }
        }
    }
    loaded := true
}

; ===== Debug helpers (non-invasive) =====
; Read from env: JRPG_DEBUG=0 disables logging; anything else enables it (default ON if unset)
global __DBG_ENABLED := (EnvGet("JRPG_DEBUG") != "0")
global __DBG_LOG := ""   ; set after Settings folder exists

DbgInit() {
    global __DBG_ENABLED, __DBG_LOG
    if !__DBG_ENABLED
        return
    try {
        if FileExist(__DBG_LOG) {
            f := FileOpen(__DBG_LOG, "r")
            if IsObject(f) {
                sz := f.Length, f.Close()
                if (sz > 512000)  ; ~0.5MB rotate
                    FileDelete(__DBG_LOG)
            }
        }
    }
}
Dbg(msg) {
    global __DBG_ENABLED, __DBG_LOG
    if !__DBG_ENABLED
        return
    try {
        ts := FormatTime(, "yyyy-MM-dd HH:mm:ss")
        FileAppend("[" ts "] OVERLAY  " msg "`r`n", __DBG_LOG, "UTF-8")
    }
}
DbgRect(tag, x, y, w, h) => Dbg(tag ": x=" x " y=" y " w=" w " h=" h)
DbgMonitors() {
    info := ""
    cnt := MonitorGetCount()
    Loop cnt {
        MonitorGetWorkArea(A_Index, &l, &t, &r, &b)
        info .= "#" A_Index "=(" l "," t ")-(" r "," b ") "
    }
    return Trim(info)
}

EnsureBoundsOnScreen(bounds, dpi := 96) {
    local isVisible := false
    local visibleMargin := 64
    ; Saved overlay X/Y are physical screen coordinates, while W/H are the
    ; client dimensions accepted by Gui.Show (DIPs). Convert only for the
    ; monitor-intersection test; keep the stored values unchanged.
    local physicalW := Max(Round(bounds["w"] * Max(dpi, 96) / 96), visibleMargin)
    local physicalH := Max(Round(bounds["h"] * Max(dpi, 96) / 96), visibleMargin)
    Loop MonitorGetCount() {
        MonitorGetWorkArea(A_Index, &monL, &monT, &monR, &monB)
        if (bounds["x"] < monR - visibleMargin && bounds["x"] + physicalW > monL + visibleMargin
         && bounds["y"] < monB - visibleMargin && bounds["y"] + physicalH > monT + visibleMargin) {
            isVisible := true
            break
        }
    }
    if !isVisible {
        DbgRect("Clamp(not visible) before", bounds["x"], bounds["y"], bounds["w"], bounds["h"])
        bounds["x"] := 120, bounds["y"] := 120
        DbgRect("Clamp(not visible) after", bounds["x"], bounds["y"], bounds["w"], bounds["h"])
    }
    return bounds
}

ScreenshotCleanupLedgerPath() {
    global APP_ROOT
    return APP_ROOT "\Settings\screenshot_cleanup_pending.txt"
}

CanonicalScreenshotPath(path) {
    resolved := ResolvePath(path)
    if (resolved = "")
        return ""
    required := DllCall("Kernel32\GetFullPathNameW"
        , "str", resolved, "uint", 0, "ptr", 0, "ptr", 0, "uint")
    if !required
        return resolved
    fullPathBuffer := Buffer((required + 1) * 2, 0)
    if !DllCall("Kernel32\GetFullPathNameW"
        , "str", resolved, "uint", required + 1, "ptr", fullPathBuffer, "ptr", 0, "uint")
        return resolved
    return StrGet(fullPathBuffer)
}

RegisterScreenshotForStartupCleanup(path) {
    global APP_ROOT
    canonicalPath := CanonicalScreenshotPath(path)
    if (canonicalPath = "" || !RegExMatch(canonicalPath, 'i)\.png$'))
        return
    ledgerPath := ScreenshotCleanupLedgerPath()
    try {
        ledgerDir := APP_ROOT "\Settings"
        if !DirExist(ledgerDir)
            DirCreate(ledgerDir)
        FileAppend(canonicalPath "`r`n", ledgerPath, "UTF-8")
    }
}

; Ensure an INI key exists; if not, write a default
EnsureIniDefault(iniPath, section, key, default) {
    sentinel := "__MISSING__"
    val := IniRead(iniPath, section, key, sentinel)
    if (val = sentinel)
        IniWrite(default, iniPath, section, key)
}

; === NEW: centralize glossary env export (profile-aware) ===
ExportGlossaryEnv() {
    global ControlIni
    ; Make sure profile keys exist
    EnsureIniDefault(ControlIni, "cfg", "jp2enGlossaryProfile", "default")
    EnsureIniDefault(ControlIni, "cfg", "en2enGlossaryProfile", "default")
    EnsureIniDefault(ControlIni, "cfg", "useTerminologyOverrides", 1)

    jpProf := Trim(IniRead(ControlIni, "cfg", "jp2enGlossaryProfile", "default"))
    if (jpProf = "")
        jpProf := "default"
    enProf := Trim(IniRead(ControlIni, "cfg", "en2enGlossaryProfile", "default"))
    if (enProf = "")
        enProf := "default"
    useTerminologyOverrides := Integer(
        IniRead(ControlIni, "cfg", "useTerminologyOverrides", 1)
    ) ? 1 : 0

jpPath := ResolvePath(".\Settings\glossaries\" jpProf "\jp2en.txt")
enPath := ResolvePath(".\Settings\glossaries\" enProf "\en2en.txt")

    ; Export multiple compatible names so Python/audio pick it up
    m := Map(
        "JP2EN_GLOSSARY_PATH", jpPath,
        "EN2EN_GLOSSARY_PATH", enPath,
        "GLOSSARY_JP2EN",      jpPath,
        "GLOSSARY_EN2EN",      enPath,
        "JRPG_JP2EN_GLOSSARY", jpPath,
        "JRPG_EN2EN_GLOSSARY", enPath,
        "USE_TERMINOLOGY_OVERRIDES", useTerminologyOverrides ? "1" : "0",
        ; policy hint for downstream: apply only to English translation
        "GLOSSARY_SCOPE",      "translation_only"
    )
    for k, v in m
        EnvSet(k, v)
}

ClearOverlayOutputFile(path) {
    ; Never reuse the worker's .tmp file: it may contain an interrupted result
    ; or belong to a translation currently being written. Retry only here, not
    ; on a later timer which might erase a newer result.
    static clearSerial := 0
    operationSerial := ++clearSerial
    tmpPath := path ".clear-" DllCall("GetCurrentProcessId", "uint") "-" operationSerial ".tmp"
    stream := 0
    try {
        stream := FileOpen(tmpPath, "w", "UTF-8")
        if !IsObject(stream)
            return false
        stream.Close()
        Loop 3 {
            try {
                FileMove(tmpPath, path, 1)
                return true
            } catch {
                if (A_Index < 3)
                    Sleep(10)
            }
        }
        return false
    } catch {
        return false
    } finally {
        if IsObject(stream)
            try stream.Close()
        ; Only remove this operation's private scratch file.
        try FileDelete(tmpPath)
    }
}

ClearAudioFile() {
    global AudioTxt
    return ClearOverlayOutputFile(AudioTxt)
}

ClearOcrFile() {
    global OcrTxt
    return ClearOverlayOutputFile(OcrTxt)
}

ClearExplainerFile() {
    global ExplainerTxt, ExplainerDoneTxt
    if !ClearOverlayOutputFile(ExplainerTxt)
        return false
    return ClearOverlayOutputFile(ExplainerDoneTxt)
}

HandleGuiClose(pidToClose, guiObj) {
    ; Save current bounds before exiting so next launch restores correctly
    try {
        SaveOverlayBounds()
    } catch as e {
        ; ignore
    }
    ; Exit gracefully so OnExit/Cleanup can run
    ExitApp()
}

; ================= JRPG Translation Overlay =================

; Settings folder (portable) — always rooted at app root
portableRoot := APP_ROOT "\Settings"
if !DirExist(portableRoot)
    DirCreate(portableRoot)

; --- Explainer overlay mode (optional) ---
global __EXPLAIN_MODE := !!EnvGet("EXPLAIN_MODE")
global __WIN_TITLE  := __EXPLAIN_MODE ? "Explainer" : "Translator"
Dbg("Mode: " (__EXPLAIN_MODE ? "EXPLAINER" : "TRANSLATOR"))

; If a matching overlay already exists, reveal it without taking focus and exit.
__overlayDuplicateTitleMode := A_TitleMatchMode
__overlayDuplicateDetectHidden := A_DetectHiddenWindows
SetTitleMatchMode 3 ; 3 = Match the title exactly
DetectHiddenWindows true
__overlayExistingHwnd := WinExist(__WIN_TITLE)
if __overlayExistingHwnd {
    ShowWindowNoActivate(__overlayExistingHwnd)
    SetTitleMatchMode __overlayDuplicateTitleMode ; Restore the old mode before exiting
    DetectHiddenWindows __overlayDuplicateDetectHidden
    ExitApp
}
SetTitleMatchMode __overlayDuplicateTitleMode ; Restore the old mode if window wasn't found
DetectHiddenWindows __overlayDuplicateDetectHidden

; point debug log into Settings, then init
global __DBG_LOG := portableRoot "\debug.log"
DbgInit()
Dbg("=== START ===")
Dbg("AHK v" A_AhkVersion "  DPIAware: per-monitor (GetDpiForWindow)")
Dbg("Monitors: " MonitorGetCount() "  workareas: " DbgMonitors())
Dbg("EXPLAIN_MODE=" __EXPLAIN_MODE "  title=" __WIN_TITLE)

global ControlIni := portableRoot "\control.ini"
global BoundsIni  := portableRoot . (__EXPLAIN_MODE ? "\overlay_explainer.ini" : "\overlay_translator.ini")
LoadCfg(k, d) => IniRead(ControlIni, (__EXPLAIN_MODE ? "cfg_explainer" : "cfg"), k, d)

LoadCfgInt(k, d, minValue := "", maxValue := "") =>
    ReadIniInt(ControlIni, (__EXPLAIN_MODE ? "cfg_explainer" : "cfg"), k, d, minValue, maxValue)

ReadIniInt(path, section, key, fallback, minValue := "", maxValue := "") {
    ; Missing, blank, unreadable, and malformed settings use the caller's
    ; default without rewriting the INI. Empty defaults mean "no saved bound".
    try {
        raw := Trim(IniRead(path, section, key, fallback))
        if !IsNumber(raw)
            return fallback
        magnitude := Float(raw)
        ; Reject overflow before converting to AutoHotkey's signed integer.
        if (magnitude >= 9.223372036854776e18 || magnitude < -9.223372036854776e18)
            return fallback
        value := Integer(raw)
        if (minValue != "")
            value := Max(value, minValue)
        if (maxValue != "")
            value := Min(value, maxValue)
        return Integer(value)
    } catch {
        return fallback
    }
}

; NOTE: read the same keys Control Panel writes
global BOX_BG    := LoadCfg("boxBg",    "102040")
global BDR_OUT   := LoadCfg("bdrOut",   "F8F8F8")
global BDR_IN    := LoadCfg("bdrIn",    "84A9FF")
global TXT_COLOR := LoadCfg("txtColor", "FFFFFF")
global BOX_PAD   := 16
global OUTER_W   := LoadCfgInt("bdrOutW", 3)
global INNER_W   := LoadCfgInt("bdrInW",  1)
; Ignore legacy border settings: Win11 uses 0/0; Win10 keeps an invisible 0/1.
NormalizeUnifiedWindowStyle()
; Load private fonts so non-installed faces from .\fonts are usable
LoadPrivateFonts()
global FONT_NAME := LoadCfg("fontName", "Segoe UI")
global FONT_SIZE := LoadCfgInt("fontSize", 22, 6, __EXPLAIN_MODE ? 200 : 128)
global FONT_BOLD := LoadCfgInt("fontBold", 0) ? 1 : 0

; --- export glossary envs on startup (screenshot + audio) ---
ExportGlossaryEnv()

pythonExe    := ".\python\python.exe"
translatorPy := ".\scripts\screenshot_translator.py"
; Read from Control Panel’s INI, fall back to default
captureDir := IniRead(ControlIni, "paths", "captureDir", ".\Settings\Screenshots")
; Ensure the ShareX capture folder exists
cap := ResolvePath(captureDir)
if !DirExist(cap)
    DirCreate(cap)
captureDir := cap

; Ensure the ShareX capture folder exists
cap := ResolvePath(captureDir)
if !DirExist(cap)
    DirCreate(cap)
captureDir := cap

; --- Native Capture (GDI+) ----------------------------------------------------
; Persisted selection + limits (same INI as Control Panel "capture" section)
global Cap_Mode    := IniRead(ControlIni, "capture", "mode",  "region")         ; "region" | "window"
global Cap_RectStr := IniRead(ControlIni, "capture", "rect",  "")               ; "x,y,w,h"
global Cap_WinTit  := IniRead(ControlIni, "capture", "winTitle", "")            ; optional convenience
global Cap_MaxKB   := ReadIniInt(ControlIni, "capture", "maxKB", 1400, 100, 10000)

; Parsed rect cache
global Cap_Rect := Map("x", 0, "y", 0, "w", 0, "h", 0)
if (Cap_RectStr != "") {
    initialRectParts := StrSplit(Cap_RectStr, ",")
    if (initialRectParts.Length = 4) {
        Cap_Rect["x"] := Integer(initialRectParts[1])
        Cap_Rect["y"] := Integer(initialRectParts[2])
        Cap_Rect["w"] := Integer(initialRectParts[3])
        Cap_Rect["h"] := Integer(initialRectParts[4])
    }
}

; Runtime state
global __GDI_Ready := false
global __Sel_Active := false
global __Sel_Gui := 0
global __Sel_Kind := ""        ; "region" | "window"
global __Sel_sx := 0, __Sel_sy := 0, __Sel_ex := 0, __Sel_ey := 0
global __SelDragging := false, __SelTimerRunning := false, __SelBand := 0
global __CapPickBusy := false
global __CapPickState := Map("active", false)
global __CapPickHotkeysBound := false
global __CapPickFlagPath := A_Temp "\JRPG_Overlay\controller_adjust.active"
global __WindowHighlightGui := 0

; Every picker entry point uses the same error boundary. In particular, do not
; leave the topmost input canvas up behind an AutoHotkey error dialog.
CapPickRun(action, args*) {
    previousCritical := A_IsCritical
    Critical "On"
    try return action(args*)
    catch as err {
        CapPickEndSession("failed")
        OutputDebug("Capture picker failed: " err.Message " (" err.What ")")
        ToolTip("Capture selection failed. Please try again; check that the settings folder is writable.")
        SetTimer(() => ToolTip(""), -5000)
        return false
    } finally {
        Critical previousCritical
    }
}

CapPickFlag(enable) {
    global __CapPickFlagPath
    flagDir := A_Temp "\JRPG_Overlay"
    if enable {
        try {
            if !DirExist(flagDir)
                DirCreate(flagDir)
            if FileExist(__CapPickFlagPath)
                FileDelete(__CapPickFlagPath)
            FileAppend(ProcessExist(), __CapPickFlagPath, "UTF-8")
        }
    } else if FileExist(__CapPickFlagPath) {
        ownerPid := 0
        try ownerPid := Integer(Trim(FileRead(__CapPickFlagPath, "UTF-8")))
        if (!ownerPid || ownerPid = ProcessExist()) {
            try FileDelete(__CapPickFlagPath)
        }
    }
}

CapPickHotIf(*) {
    global __CapPickState
    return __CapPickState.Has("active") && __CapPickState["active"]
}

CapPickConsume(*) {
}

CapPickRegisterHotkeys() {
    global __CapPickHotkeysBound
    if __CapPickHotkeysBound
        return

    HotIf(CapPickHotIf)
    try Hotkey("$Enter", CapPickConfirm, "On")
    try Hotkey("$NumpadEnter", CapPickConfirm, "On")
    try Hotkey("$Escape", CapPickCancel, "On")
    try Hotkey("*$Left", CapPickArrow.Bind(-18, 0), "On")
    try Hotkey("*$Right", CapPickArrow.Bind(18, 0), "On")
    try Hotkey("*$Up", CapPickArrow.Bind(0, -18), "On")
    try Hotkey("*$Down", CapPickArrow.Bind(0, 18), "On")
    ; Observe picker clicks without ever suppressing them system-wide.
    try Hotkey("~LButton", PickWindowClick, "On")
    try Hotkey("WheelUp", CapPickConsume, "On")
    try Hotkey("WheelDown", CapPickConsume, "On")
    HotIf()
    __CapPickHotkeysBound := true
}

CapPickModifierKey(hotkeyText) {
    keyName := RegExReplace(Trim(hotkeyText), "i)\s+up$")
    if InStr(keyName, " & ") {
        keyParts := StrSplit(keyName, " & ")
        keyName := Trim(keyParts[keyParts.Length])
    }
    return RegExReplace(keyName, "^[~*$<>!^+#]+")
}

CapPickResizeModifierHeld() {
    global __CapPickState
    if !(__CapPickState.Has("resizeModifierKey") && __CapPickState["resizeModifierKey"] != "")
        return false
    isPressed := false
    try isPressed := GetKeyState(__CapPickState["resizeModifierKey"], "P")
    return !!isPressed
}

CapPickArrow(deltaX, deltaY, *) {
    return CapPickRun(CapPickArrowCore, deltaX, deltaY)
}

CapPickArrowCore(deltaX, deltaY) {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"])
        return

    if (state["kind"] = "window") {
        CapPickCycleWindow((deltaX < 0 || deltaY < 0) ? -1 : 1)
        return
    }

    if CapPickResizeModifierHeld()
        CapPickApplyRegionRect(state["x"], state["y"], state["w"] + deltaX, state["h"] + deltaY)
    else
        CapPickApplyRegionRect(state["x"] + deltaX, state["y"] + deltaY, state["w"], state["h"])
}

CapPickConfirm(*) {
    return CapPickRun(CapPickConfirmCore)
}

CapPickConfirmCore() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"])
        return
    if (A_TickCount < state["acceptAfter"])
        return
    if (state["kind"] = "region")
        FinishRegionPickRect(state["x"], state["y"], state["w"], state["h"])
    else
        FinishWindowCandidate()
}

CapPickCancel(*) {
    global __CapPickState
    if !(__CapPickState.Has("active") && __CapPickState["active"])
        return
    CancelCapturePick()
}

CapPickXInputLibrary() {
    static initialized := false, library := ""
    if initialized
        return library
    initialized := true
    for dllName in ["XInput1_4.dll", "XInput1_3.dll", "XInput9_1_0.dll"] {
        module := 0
        try module := DllCall("kernel32\LoadLibraryW", "str", dllName, "ptr")
        if module {
            library := dllName
            break
        }
    }
    return library
}

CapPickNormalizeXInputAxis(value) {
    return (value >= 0) ? value / 32767.0 : value / 32768.0
}

CapPickXInputGetState(userIndex) {
    library := CapPickXInputLibrary()
    if (library = "")
        return false
    stateBuffer := Buffer(16, 0)
    result := 1
    try result := DllCall(library "\XInputGetState"
        , "uint", userIndex, "ptr", stateBuffer.Ptr, "uint")
    if (result != 0)
        return false
    return Map(
        "packet", NumGet(stateBuffer, 0, "uint"),
        "buttons", NumGet(stateBuffer, 4, "ushort"),
        "leftX", CapPickNormalizeXInputAxis(NumGet(stateBuffer, 8, "short")),
        "leftY", CapPickNormalizeXInputAxis(NumGet(stateBuffer, 10, "short")),
        "rightX", CapPickNormalizeXInputAxis(NumGet(stateBuffer, 12, "short")),
        "rightY", CapPickNormalizeXInputAxis(NumGet(stateBuffer, 14, "short"))
    )
}

CapPickJoystickAxis(controllerId, axisName) {
    value := ""
    try value := GetKeyState(controllerId "Joy" axisName)
    if (value = "")
        return ""
    return value + 0.0
}

CapPickControllerRightAxes(controllerName) {
    lowerName := StrLower(controllerName)
    if (InStr(lowerName, "dualsense")
     || InStr(lowerName, "dualshock")
     || InStr(lowerName, "wireless controller"))
        return ["Z", "R"]
    return ["R", "U"]
}

CapPickScanControllers() {
    controllers := []
    Loop 4 {
        userIndex := A_Index - 1
        xinputState := CapPickXInputGetState(userIndex)
        if IsObject(xinputState) {
            controllers.Push(Map(
                "type", "xinput", "id", userIndex,
                "name", "XInput controller " A_Index,
                "baseline", xinputState
            ))
        }
    }

    Loop 16 {
        controllerId := A_Index
        controllerName := ""
        try controllerName := Trim(GetKeyState(controllerId "JoyName"))
        if (controllerName = "")
            continue
        rightAxes := CapPickControllerRightAxes(controllerName)
        baseline := Map()
        for axisName in ["X", "Y", "Z", "R", "U", "V"] {
            value := CapPickJoystickAxis(controllerId, axisName)
            baseline[axisName] := (value = "") ? 50.0 : value
        }
        controllers.Push(Map(
            "type", "legacy", "id", controllerId, "name", controllerName,
            "rightX", rightAxes[1], "rightY", rightAxes[2], "baseline", baseline
        ))
    }
    return controllers
}

CapPickAxis(controller, axisName) {
    value := CapPickJoystickAxis(controller["id"], axisName)
    if (value = "")
        return 0.0
    centered := (value - controller["baseline"][axisName]) / 50.0
    return Max(-1.0, Min(1.0, centered))
}

CapPickReadAxes(controller) {
    if (controller["type"] = "xinput") {
        current := CapPickXInputGetState(controller["id"])
        if !IsObject(current)
            return false
        baseline := controller["baseline"]
        return Map(
            "moveX", Max(-1.0, Min(1.0, current["leftX"] - baseline["leftX"])),
            "moveY", Max(-1.0, Min(1.0, baseline["leftY"] - current["leftY"])),
            "sizeX", Max(-1.0, Min(1.0, current["rightX"] - baseline["rightX"])),
            "sizeY", Max(-1.0, Min(1.0, baseline["rightY"] - current["rightY"])),
            "buttons", current["buttons"]
        )
    }
    return Map(
        "moveX", CapPickAxis(controller, "X"),
        "moveY", CapPickAxis(controller, "Y"),
        "sizeX", CapPickAxis(controller, controller["rightX"]),
        "sizeY", CapPickAxis(controller, controller["rightY"])
    )
}

CapPickDetectController() {
    global __CapPickState
    state := __CapPickState
    bestXInputController := 0, bestXInputScore := 0.0
    bestLegacyController := 0, bestLegacyScore := 0.0
    for controller in state["controllers"] {
        axes := CapPickReadAxes(controller)
        if !IsObject(axes)
            continue
        score := Max(Abs(axes["moveX"]), Abs(axes["moveY"])
            , Abs(axes["sizeX"]), Abs(axes["sizeY"]))
        if (controller["type"] = "xinput") {
            if (score > bestXInputScore) {
                bestXInputScore := score
                bestXInputController := controller
            }
        } else if (score > bestLegacyScore) {
            bestLegacyScore := score
            bestLegacyController := controller
        }
    }

    ; Xbox-compatible pads are commonly exposed through both XInput and the
    ; legacy joystick API. Prefer XInput whenever it reports deliberate input,
    ; because the duplicate legacy device can assign the right stick to a
    ; different axis pair.
    if (IsObject(bestXInputController) && bestXInputScore >= 0.15) {
        bestController := bestXInputController
        bestScore := bestXInputScore
    } else {
        bestController := bestLegacyController
        bestScore := bestLegacyScore
    }
    if (!IsObject(bestController) || bestScore < 0.15)
        return false
    state["controller"] := bestController
    controllerKey := CapPickControllerKey(bestController)
    initialButtons := (state.Has("controllerButtonStates")
        && state["controllerButtonStates"].Has(controllerKey))
        ? state["controllerButtonStates"][controllerKey]
        : CapPickReadControllerButtons(bestController)
    state["confirmWasDown"] := IsObject(initialButtons) ? initialButtons["confirm"] : false
    state["cancelWasDown"] := IsObject(initialButtons) ? initialButtons["cancel"] : false
    CapPickUpdateHud(true)
    return true
}

CapPickVelocity(axisValue, maximumSpeed := 620.0) {
    magnitude := Abs(axisValue), deadZone := 0.16
    if (magnitude <= deadZone)
        return 0.0
    normalized := (magnitude - deadZone) / (1.0 - deadZone)
    speed := 12.0 + (maximumSpeed - 12.0) * normalized * normalized
    precisionPoint := 0.15
    halfTiltPoint := (0.5 - deadZone) / (1.0 - deadZone)
    if (normalized <= precisionPoint)
        boostFactor := 1.0
    else if (normalized <= halfTiltPoint)
        boostFactor := 1.0 + 1.25 * (normalized - precisionPoint) / (halfTiltPoint - precisionPoint)
    else
        boostFactor := 2.25 + 0.75 * (normalized - halfTiltPoint) / (1.0 - halfTiltPoint)
    speed *= boostFactor
    return (axisValue < 0) ? -speed : speed
}

CapPickWholePixels(stateKey, amount) {
    global __CapPickState
    total := __CapPickState[stateKey] + amount
    whole := (total >= 0) ? Floor(total) : Ceil(total)
    __CapPickState[stateKey] := total - whole
    return whole
}

CapPickSignalCompletion(status := "done") {
    global ControlIni
    IniWrite(status, ControlIni, "capture", "pickStatus")
    ; Publish the sequence last so a polling UI never reads the previous status.
    IniWrite(A_TickCount "_" Random(1000, 9999), ControlIni, "capture", "pickSeq")
}

CapPickCreateHud() {
    global __CapPickState
    state := __CapPickState
    hud := Gui("+AlwaysOnTop -Caption +ToolWindow -DPIScale +E0x20 +E0x08000000")
    state["hud"] := hud ; own it before any operation which can fail
    hud.BackColor := "111820"
    hud.SetFont("s11 cFFFFFF", "Segoe UI")
    MonitorGetWorkArea(MonitorGetPrimary(), &workLeft, &workTop, &workRight, &workBottom)
    hudTextWidth := Max(360, Min(1120, workRight - workLeft - 40))
    ; Window titles can wrap onto a fifth line beneath the three instruction
    ; lines, especially at larger display scaling. Reserve that line fully.
    hudTextHeight := (state["kind"] = "window") ? 240 : 148
    state["hudText"] := hud.Add("Text", "xm ym w" hudTextWidth " h" hudTextHeight " Center", "")
    hud.Show("NA AutoSize")
    WinSetTransparent(232, hud.Hwnd)
    state["hud"] := hud
    CapPickUpdateHud(true)
}

CapPickPositionHud() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"]
      && state.Has("hud") && IsObject(state["hud"]))
        return
    try state["hud"].GetPos(,, &hudW, &hudH)
    catch
        return
    MonitorGetWorkArea(MonitorGetPrimary(), &workLeft, &workTop, &workRight, &workBottom)
    hudX := Round(workLeft + (workRight - workLeft - hudW) / 2)
    hudY := workTop + 14
    ; Move without changing z-order. Re-showing this always-on-top HUD during
    ; every picker update competed with the selection highlight and made their
    ; overlapping area flicker.
    try DllCall("user32\SetWindowPos"
        , "ptr", hudHwnd := state["hud"].Hwnd, "ptr", 0
        , "int", hudX, "int", hudY, "int", 0, "int", 0
        , "uint", 0x0015) ; NOSIZE | NOZORDER | NOACTIVATE
}

CapPickPlaceRegionAboveHud() {
    global __CapPickState, __SelBand
    state := __CapPickState
    if !(IsSet(__SelBand) && IsObject(__SelBand)
      && state.Has("hud") && IsObject(state["hud"]))
        return

    bandHwnd := 0, hudHwnd := 0
    try bandHwnd := __SelBand.Hwnd
    try hudHwnd := state["hud"].Hwnd
    if !(bandHwnd && hudHwnd
      && DllCall("user32\IsWindow", "ptr", bandHwnd, "int")
      && DllCall("user32\IsWindow", "ptr", hudHwnd, "int"))
        return

    ; Keep both windows topmost, but establish one fixed order: the selected
    ; capture area stays directly above the instruction HUD. Later moves use
    ; SWP_NOZORDER, so neither window repeatedly promotes itself while dragging.
    try DllCall("user32\SetWindowPos"
        , "ptr", bandHwnd, "ptr", hudHwnd
        , "int", 0, "int", 0, "int", 0, "int", 0
        , "uint", 0x0013) ; NOSIZE | NOMOVE | NOACTIVATE
}

CapPickUpdateHud(force := false) {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"]
      && state.Has("hudText") && IsObject(state["hudText"]))
        return
    now := A_TickCount
    if (!force && state.Has("lastHudTick") && now - state["lastHudTick"] < 80)
        return
    state["lastHudTick"] := now

    controllerLine := "Move either analog stick to select a controller"
    if (state.Has("controller") && IsObject(state["controller"]))
        controllerLine := state["controller"]["name"]
    if (state["kind"] = "region") {
        regionW := state.Has("w") ? state["w"] : 0
        regionH := state.Has("h") ? state["h"] : 0
        temporary := state.Get("translateOnce", false)
        confirmText := temporary ? "translates once" : "saves"
        heading := temporary ? "Translate selected area (one time)" : "Select capture region"
        detail := "Left stick or arrows: move | Right stick or hold Screenshot + Translate + arrows: resize"
            . "`nEnter / controller A " confirmText " | Esc / controller B cancels | " regionW " x " regionH
        try state["hudText"].Text := heading " | " controllerLine "`n" detail
    } else {
        label := state.Has("currentCandidate") && IsObject(state["currentCandidate"])
            ? state["currentCandidate"]["label"] : "No window selected"
        if (StrLen(label) > 80)
            label := SubStr(label, 1, 77) "..."
        try state["hudText"].Text := "Select capture window | " controllerLine
            . "`nLeft/right/up/down cycles windows | Move the mouse to select by pointing"
            . "`nEnter / controller A saves | Esc / controller B cancels"
            . "`nSelected window: " label
    }
    CapPickPositionHud()
}

CapPickStartState(kind) {
    global __CapPickState, ControlIni
    state := __CapPickState
    state.Clear()
    state["active"] := false ; publish only after the entire picker is ready
    state["kind"] := kind
    state["controllers"] := CapPickScanControllers()
    CapPickInitializeButtonStates()
    state["lastScanTick"] := A_TickCount
    state["lastTick"] := A_TickCount
    state["acceptAfter"] := A_TickCount + 400
    state["lastHudTick"] := 0
    state["fractionX"] := 0.0, state["fractionY"] := 0.0
    state["fractionW"] := 0.0, state["fractionH"] := 0.0
    state["confirmWasDown"] := false, state["cancelWasDown"] := false
    state["windowAxisArmed"] := true, state["windowAxisRepeatAt"] := 0
    screenshotHotkey := Trim(IniRead(ControlIni, "hotkeys", "screenshot_translate", "^+t"))
    state["resizeModifierKey"] := CapPickModifierKey(screenshotHotkey)
    CapPickFlag(true)
    CapPickRegisterHotkeys()
    CapPickCreateHud()
}

CapPickEndSession(signalStatus := "") {
    global __CapPickBusy
    ; Restoration must not depend on being able to write the completion INI.
    try CancelAnyPick()
    finally {
        try CapPickFlag(false)
        finally {
            try EndPickHide()
            finally __CapPickBusy := false
        }
    }
    if (signalStatus != "") {
        try CapPickSignalCompletion(signalStatus)
        catch as err
            OutputDebug("Capture picker completion could not be saved: " err.Message)
    }
}

CancelCapturePick() {
    CapPickEndSession("canceled")
    ToolTip("Capture selection canceled")
    SetTimer(() => ToolTip(""), -800)
}

CapPickReadControllerButtons(controller) {
    if (controller["type"] = "xinput") {
        current := CapPickXInputGetState(controller["id"])
        if !IsObject(current)
            return false
        buttons := current["buttons"]
        return Map("confirm", !!(buttons & 0x1000), "cancel", !!(buttons & 0x2000))
    }

    controllerName := controller["name"]
    isPlayStationController := RegExMatch(controllerName
        , "i)(DualSense|DualShock|Wireless Controller|PlayStation)")
    confirmButtonIndex := isPlayStationController ? 2 : 1
    cancelButtonIndex := isPlayStationController ? 3 : 2
    confirmDown := false, cancelDown := false
    try confirmDown := GetKeyState(controller["id"] "Joy" confirmButtonIndex)
    try cancelDown := GetKeyState(controller["id"] "Joy" cancelButtonIndex)
    return Map("confirm", !!confirmDown, "cancel", !!cancelDown)
}

CapPickReadConfirmCancel(controller, axes) {
    return CapPickReadControllerButtons(controller)
}

CapPickControllerKey(controller) {
    return controller["type"] ":" controller["id"]
}

CapPickInitializeButtonStates() {
    global __CapPickState
    state := __CapPickState
    buttonStates := Map()
    for candidateController in state["controllers"] {
        candidateButtons := CapPickReadControllerButtons(candidateController)
        if IsObject(candidateButtons)
            buttonStates[CapPickControllerKey(candidateController)] := candidateButtons
    }
    state["controllerButtonStates"] := buttonStates
}

CapPickHandlePendingControllerButtons() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("controllerButtonStates") && IsObject(state["controllerButtonStates"]))
        state["controllerButtonStates"] := Map()
    buttonStates := state["controllerButtonStates"]

    for candidateController in state["controllers"] {
        candidateKey := CapPickControllerKey(candidateController)
        currentButtons := CapPickReadControllerButtons(candidateController)
        if !IsObject(currentButtons)
            continue
        if !buttonStates.Has(candidateKey) {
            buttonStates[candidateKey] := currentButtons
            continue
        }

        previousButtons := buttonStates[candidateKey]
        buttonStates[candidateKey] := currentButtons
        if (currentButtons["cancel"] && !previousButtons["cancel"]) {
            CapPickCancel()
            return true
        }
        if (A_TickCount >= state["acceptAfter"]
            && currentButtons["confirm"] && !previousButtons["confirm"]) {
            CapPickConfirm()
            return true
        }
    }
    return false
}

CapPickTick(*) {
    return CapPickRun(CapPickTickCore)
}

CapPickTickCore() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"])
        return

    now := A_TickCount
    deltaSeconds := Min(0.05, Max(0.001, (now - state["lastTick"]) / 1000.0))
    state["lastTick"] := now
    if !(state.Has("controller") && IsObject(state["controller"])) {
        if (now - state["lastScanTick"] >= 1000) {
            state["controllers"] := CapPickScanControllers()
            state["lastScanTick"] := now
        }
        if CapPickHandlePendingControllerButtons()
            return
        CapPickDetectController()
        CapPickUpdateHud()
        return
    }

    controller := state["controller"]
    axes := CapPickReadAxes(controller)
    if !IsObject(axes) {
        state.Delete("controller")
        state["controllers"] := CapPickScanControllers()
        state["lastScanTick"] := now
        CapPickUpdateHud(true)
        return
    }

    buttons := CapPickReadConfirmCancel(controller, axes)
    if (buttons["confirm"] && !state["confirmWasDown"] && now >= state["acceptAfter"]) {
        state["confirmWasDown"] := true
        CapPickConfirm()
        return
    }
    if (buttons["cancel"] && !state["cancelWasDown"] && now >= state["acceptAfter"]) {
        state["cancelWasDown"] := true
        CapPickCancel()
        return
    }
    state["confirmWasDown"] := buttons["confirm"]
    state["cancelWasDown"] := buttons["cancel"]

    if (state["kind"] = "window") {
        axis := (Abs(axes["moveX"]) >= Abs(axes["moveY"])) ? axes["moveX"] : axes["moveY"]
        magnitude := Abs(axis)
        if (magnitude <= 0.30) {
            state["windowAxisArmed"] := true
            state["windowAxisRepeatAt"] := 0
        } else if (magnitude >= 0.65) {
            direction := (axis < 0) ? -1 : 1
            if state["windowAxisArmed"] {
                CapPickCycleWindow(direction)
                state["windowAxisArmed"] := false
                state["windowAxisRepeatAt"] := now + 420
            } else if (state["windowAxisRepeatAt"] && now >= state["windowAxisRepeatAt"]) {
                CapPickCycleWindow(direction)
                state["windowAxisRepeatAt"] := now + 180
            }
        }
        return
    }

    moveX := CapPickVelocity(axes["moveX"], 620.0)
    moveY := CapPickVelocity(axes["moveY"], 620.0)
    sizeX := CapPickVelocity(axes["sizeX"], 520.0)
    sizeY := CapPickVelocity(axes["sizeY"], 520.0)
    deltaX := CapPickWholePixels("fractionX", moveX * deltaSeconds)
    deltaY := CapPickWholePixels("fractionY", moveY * deltaSeconds)
    deltaW := CapPickWholePixels("fractionW", sizeX * deltaSeconds)
    deltaH := CapPickWholePixels("fractionH", sizeY * deltaSeconds)
    if (deltaX || deltaY || deltaW || deltaH)
        CapPickApplyRegionRect(state["x"] + deltaX, state["y"] + deltaY
            , state["w"] + deltaW, state["h"] + deltaH)
}

InitGDIPlus() {
    global __GDI_Ready
    if (__GDI_Ready)
        return
    static token := 0
    si := Buffer(A_PtrSize=8 ? 24 : 16, 0)
    NumPut("UInt", 1, si, 0) ; GdiplusVersion = 1 is fine for PNG
    if (DllCall("gdiplus\GdiplusStartup", "Ptr*", &token, "Ptr", si.Ptr, "Ptr", 0) = 0) {
        __GDI_Ready := true
    } else {
        __GDI_Ready := false
        Dbg("GDI+ startup failed")
    }
}

; Return a CLSID Buffer for the requested encoder without enumerating encoders.
; We only need PNG; add JPEG if you ever need it.
GetEncoderClsid(mime, &clsid) {
    clsid := Buffer(16, 0)
    ; PNG: {557CF406-1A04-11D3-9A73-0000F81EF32E}
    if (StrLower(mime) = "image/png") {
        if (DllCall("ole32\CLSIDFromString", "WStr", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid.Ptr) = 0)
            return true
        return false
    }
    ; Optional: JPEG encoder if ever needed
    ; if (StrLower(mime) = "image/jpeg") {
    ;     if (DllCall("ole32\CLSIDFromString", "WStr", "{557CF401-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid.Ptr) = 0)
    ;         return true
    ;     return false
    ; }

    return false
}

; --- Capturing ---------------------------------------------------------------

; Capture screen rect to HBITMAP
CaptureRectToBitmap(x, y, w, h) {
    hDC := DllCall("GetDC", "Ptr", 0, "Ptr")
    mDC := DllCall("CreateCompatibleDC", "Ptr", hDC, "Ptr")
    hbmp := DllCall("CreateCompatibleBitmap", "Ptr", hDC, "Int", w, "Int", h, "Ptr")
    obmp := DllCall("SelectObject", "Ptr", mDC, "Ptr", hbmp, "Ptr")
    DllCall("BitBlt", "Ptr", mDC, "Int", 0, "Int", 0, "Int", w, "Int", h, "Ptr", hDC, "Int", x, "Int", y, "UInt", 0x00CC0020)
    DllCall("SelectObject", "Ptr", mDC, "Ptr", obmp, "Ptr")
    DllCall("DeleteDC", "Ptr", mDC)
    DllCall("ReleaseDC", "Ptr", 0, "Ptr", hDC)
    return hbmp
}

; Capture a window (client area if PrintWindow fails, else full)
CaptureWindowToBitmap(hwnd) {
    ; Try PrintWindow (renders off-screen content for most windows)
    WinGetPos &wx, &wy, &ww, &wh, "ahk_id " hwnd
    if (ww <= 0 || wh <= 0)
        return 0
    hdcWin := DllCall("GetWindowDC", "Ptr", hwnd, "Ptr")
    mDC := DllCall("CreateCompatibleDC", "Ptr", hdcWin, "Ptr")
    hbmp := DllCall("CreateCompatibleBitmap", "Ptr", hdcWin, "Int", ww, "Int", wh, "Ptr")
    obmp := DllCall("SelectObject", "Ptr", mDC, "Ptr", hbmp, "Ptr")
    ok := DllCall("User32\PrintWindow", "Ptr", hwnd, "Ptr", mDC, "UInt", 0x00000002) ; PW_RENDERFULLCONTENT
    if (!ok) {
        ; fallback BitBlt from window DC
        DllCall("BitBlt", "Ptr", mDC, "Int", 0, "Int", 0, "Int", ww, "Int", wh, "Ptr", hdcWin, "Int", 0, "Int", 0, "UInt", 0x00CC0020)
    }
    DllCall("SelectObject", "Ptr", mDC, "Ptr", obmp, "Ptr")
    DllCall("DeleteDC", "Ptr", mDC)
    DllCall("ReleaseDC", "Ptr", hwnd, "Ptr", hdcWin)
    return hbmp
}

; Save HBITMAP → PNG file, optionally scaled down proportionally
; Auto reduces scale until size ≤ targetKB (with a floor so we don't go absurdly tiny)
SaveBitmapPngUnderKB(hbmp, fullW, fullH, outPath, targetKB, &failureReason) {
    failureReason := ""
    InitGDIPlus()
    if (!__GDI_Ready) {
        failureReason := "gdi_unavailable"
        return false
    }
    static pngClsid := 0
    if (!IsObject(pngClsid)) {
        if !GetEncoderClsid("image/png", &enc) {
            failureReason := "encode_failed"
            return false
        }
        pngClsid := enc
    }

    scale := 1.0
    minSide := 240
    smallestBytes := 0
    smallestW := fullW
    smallestH := fullH

    Loop 10 {
        ; Create a GDI+ image from HBITMAP
        ; If scale < 1, draw into a scaled GDI+ bitmap
        createStatus := DllCall("gdiplus\GdipCreateBitmapFromHBITMAP"
            , "Ptr", hbmp, "Ptr", 0, "Ptr*", &src := 0)
        if (createStatus != 0 || !src) {
            failureReason := "encode_failed"
            return false
        }
		        ; --- ensure we scale the full image and never crop ---
        ; Some windows (e.g., Firefox fullscreen video) make PrintWindow/BitBlt
        ; produce a bitmap whose size differs from WinGetPos ww/wh.
        ; Use the actual bitmap dimensions for the source rect.
        DllCall("gdiplus\GdipGetImageWidth",  "Ptr", src, "UInt*", &realW := 0)
        DllCall("gdiplus\GdipGetImageHeight", "Ptr", src, "UInt*", &realH := 0)
        if (realW && realH) {
            fullW := realW
            fullH := realH
        }
        if (scale < 0.999) {
            dstW := Max( Round(fullW * scale), 1 )
            dstH := Max( Round(fullH * scale), 1 )
            ; make a new bitmap at target size
            dstStatus := DllCall("gdiplus\GdipCreateBitmapFromScan0"
                , "Int", dstW, "Int", dstH, "Int", 0, "Int", 0x26200A
                , "Ptr", 0, "Ptr*", &dst := 0)
            if (dstStatus != 0 || !dst) {
                DllCall("gdiplus\GdipDisposeImage", "Ptr", src)
                failureReason := "encode_failed"
                return false
            }
            DllCall("gdiplus\GdipGetImageGraphicsContext", "Ptr", dst, "Ptr*", &g2 := 0)
            DllCall("gdiplus\GdipSetInterpolationMode", "Ptr", g2, "Int", 7)  ; HighQualityBicubic
            DllCall("gdiplus\GdipDrawImageRectRectI", "Ptr", g2, "Ptr", src, "Int", 0, "Int", 0, "Int", dstW, "Int", dstH, "Int", 0, "Int", 0, "Int", fullW, "Int", fullH, "Int", 2, "Ptr", 0, "Ptr", 0, "Ptr", 0)
            DllCall("gdiplus\GdipDeleteGraphics", "Ptr", g2)
            DllCall("gdiplus\GdipDisposeImage", "Ptr", src)
            src := dst, fullW := dstW, fullH := dstH
        }

        tmp := outPath ".tmp"
        saveStatus := DllCall("gdiplus\GdipSaveImageToFile"
            , "Ptr", src, "WStr", tmp, "Ptr", pngClsid.Ptr, "Ptr", 0)
        DllCall("gdiplus\GdipDisposeImage", "Ptr", src)
        if (saveStatus != 0) {
            try FileDelete(tmp)
            failureReason := "encode_failed"
            return false
        }

        sz := FileExist(tmp) ? FileOpen(tmp, "r").Length : -1
        if (sz > 0 && (!smallestBytes || sz < smallestBytes)) {
            smallestBytes := sz
            smallestW := fullW
            smallestH := fullH
        }
        if (sz > 0 && sz <= targetKB * 1024) {
            try FileMove(tmp, outPath, 1)
            if FileExist(outPath)
                return true
            failureReason := "encode_failed"
            return false
        }
        try FileDelete(tmp)

        ; reduce scale for next loop
        if (fullW <= minSide || fullH <= minSide)
            break
        ; heuristic: shrink by ratio vs target, clamped to 0.6–0.9 per step
        factor := Sqrt( (targetKB*1024.0) / Max(sz, 1) )
        factor := Max(0.6, Min(factor, 0.9))
        scale := scale * factor
    }
    smallestKB := smallestBytes > 0 ? Ceil(smallestBytes / 1024.0) : 0
    failureReason := Format("size_limit|{}|{}|{}|{}"
        , targetKB, smallestKB, smallestW, smallestH)
    return false
}

; --- Selection UIs ------------------------------------------------------------

; --- Cancel any in-flight region/window pick: stop timers, destroy visuals ---
CancelAnyPick() {
    global __Sel_Active, __SelDragging, __SelTimerRunning
    global __Sel_Gui, __SelBand, __HoverBorderHwnd, __WindowHighlightGui
    global __CapPickState

    ; Invalidate the session before stopping timers or destroying controls. A
    ; queued timer/hotkey callback can then see that the picker is over and exit.
    __Sel_Active := false
    __SelDragging := false
    __CapPickState["active"] := false

    try SetTimer(DrawBand, 0)
    try SetTimer(PulseHover, 0)
    try SetTimer(CapPickTick, 0)
    try SetTimer(CapPickFailSafe, 0)
    __SelTimerRunning := false

    ; Mouse monitors are registered once, not removed/re-added while their
    ; callbacks are running. Inactive/foreign-window messages pass through.

    hoverBorderHwnd := IsSet(__HoverBorderHwnd) ? __HoverBorderHwnd : 0
    __HoverBorderHwnd := 0
    if hoverBorderHwnd {
        try WinHide "ahk_id " hoverBorderHwnd
    }
    windowHighlightGui := __WindowHighlightGui
    __WindowHighlightGui := 0
    if IsObject(windowHighlightGui) {
        try windowHighlightGui.Destroy()
    }
    selectionBand := IsSet(__SelBand) ? __SelBand : 0
    __SelBand := 0
    if IsObject(selectionBand) {
        try selectionBand.Destroy()
    }
    selectionGui := IsSet(__Sel_Gui) ? __Sel_Gui : 0
    __Sel_Gui := 0
    if IsObject(selectionGui) {
        try selectionGui.Destroy()
    }
    pickerHud := (__CapPickState.Has("hud") && IsObject(__CapPickState["hud"]))
        ? __CapPickState["hud"] : 0
    if __CapPickState.Has("hudText")
        __CapPickState.Delete("hudText")
    if __CapPickState.Has("hud")
        __CapPickState.Delete("hud")
    if IsObject(pickerHud) {
        try pickerHud.Destroy()
    }
}

; Hide Translator/Explainer while user is picking, then restore
global __HidSelf := false
global __HidOther := false

BeginPickHide() {
    global Overlay, __EXPLAIN_MODE, __HidSelf, __HidOther
    __HidSelf := false, __HidOther := false
    ; hide this overlay window
    if DllCall("user32\IsWindowVisible", "ptr", Overlay.Hwnd, "int")
        try (Overlay.Hide(), __HidSelf := true)

    ; hide the other overlay (Explainer if we're Translator, Translator if we're Explainer)
    other := __EXPLAIN_MODE ? "Translator" : "Explainer"
    old := A_TitleMatchMode
    SetTitleMatchMode 3
    if WinExist(other) {
        try WinHide other
    __HidOther := true
    }
    SetTitleMatchMode old

    ; Leave enough time for controller adjustment, but never stay hidden forever.
    SetTimer(CapPickFailSafe, -120000)
}

CapPickFailSafe(*) {
    global __CapPickBusy
    if __CapPickBusy
        CancelCapturePick()
    else
        EndPickHide()
}

EndPickHide(*) {
    global Overlay, __EXPLAIN_MODE, __HidSelf, __HidOther
    if (__HidSelf) {
        try Overlay.Show("NA")
        __HidSelf := false
    }
    if (__HidOther) {
        other := __EXPLAIN_MODE ? "Translator" : "Explainer"
        old := A_TitleMatchMode
        oldPickDhw := A_DetectHiddenWindows
        SetTitleMatchMode 3
        DetectHiddenWindows true
        otherHwnd := WinExist(other)
        if otherHwnd
            try ShowWindowNoActivate(otherHwnd)
        SetTitleMatchMode old
        DetectHiddenWindows oldPickDhw
        __HidOther := false
    }
}

CapPickVirtualBounds(&x, &y, &w, &h) {
    x := SysGet(76)
    y := SysGet(77)
    w := SysGet(78)
    h := SysGet(79)
}

CapPickClampRegionRect(&x, &y, &w, &h) {
    CapPickVirtualBounds(&left, &top, &virtualW, &virtualH)
    right := left + virtualW, bottom := top + virtualH
    w := Max(32, Min(Round(w), virtualW))
    h := Max(32, Min(Round(h), virtualH))
    x := Max(left, Min(Round(x), right - w))
    y := Max(top, Min(Round(y), bottom - h))
}

CapPickApplyRegionRect(x, y, w, h) {
    global __CapPickState, __SelBand
    CapPickClampRegionRect(&x, &y, &w, &h)
    state := __CapPickState
    state["x"] := x, state["y"] := y, state["w"] := w, state["h"] := h
    if IsSet(__SelBand) && IsObject(__SelBand) {
        bandHwnd := 0
        try bandHwnd := __SelBand.Hwnd
        if bandHwnd {
            firstPlacement := !(state.Has("regionZOrderReady") && state["regionZOrderReady"])
            try DllCall("user32\SetWindowPos"
                , "ptr", bandHwnd, "ptr", 0
                , "int", x, "int", y, "int", w, "int", h
                , "uint", 0x0054) ; NOZORDER | NOACTIVATE | SHOWWINDOW
            if firstPlacement {
                CapPickPlaceRegionAboveHud()
                state["regionZOrderReady"] := true
            }
        }
    }
    CapPickUpdateHud()
}

CapPickInitialRegionRect(&x, &y, &w, &h) {
    global ControlIni
    rectText := Trim(IniRead(ControlIni, "capture", "rect", ""))
    savedRectParts := StrSplit(rectText, ",")
    if (savedRectParts.Length = 4) {
        try {
            x := Integer(savedRectParts[1]), y := Integer(savedRectParts[2])
            w := Integer(savedRectParts[3]), h := Integer(savedRectParts[4])
            if (w > 0 && h > 0) {
                CapPickClampRegionRect(&x, &y, &w, &h)
                return
            }
        }
    }
    MonitorGetWorkArea(MonitorGetPrimary(), &left, &top, &right, &bottom)
    workW := right - left, workH := bottom - top
    w := Max(320, Round(workW * 0.55))
    h := Max(180, Round(workH * 0.45))
    x := left + Round((workW - w) / 2)
    y := top + Round((workH - h) / 2)
    CapPickClampRegionRect(&x, &y, &w, &h)
}

; Region selection: mouse drag, analog sticks, or arrows. Controller-style
; activation displays the saved rectangle immediately; a mouse activation
; starts with a clean canvas and reveals the rectangle only while dragging.
StartPickRegion(maxKB := "", showSavedRegion := true, *) {
    return CapPickRun(StartPickRegionCore, maxKB, showSavedRegion)
}

StartPickTranslateRegion(maxKB := "", showSavedRegion := true, *) {
    return CapPickRun(StartPickTranslateRegionCore, maxKB, showSavedRegion)
}

StartPickTranslateRegionCore(maxKB, showSavedRegion) {
    global __CapPickBusy, __TranslationRequestId
    if __CapPickBusy
        return false
    if (__TranslationRequestId != "") {
        CapPickSignalCompletion("busy")
        showText("A translation is already in progress. Please wait, then select an area to translate.")
        return false
    }
    return StartPickRegionCore(maxKB, showSavedRegion, true)
}

StartPickRegionCore(maxKB, showSavedRegion, translateOnce := false) {
    global __Sel_Active, __Sel_Gui, __Sel_Kind, Cap_MaxKB
    global __SelBand, __SelTimerRunning
    global __Sel_sx, __Sel_sy, __Sel_ex, __Sel_ey, __SelDragging
    global __CapPickState, __CapPickBusy

    ; Repeated hotkeys/commands must not replace an in-flight session and lose
    ; the record of which overlays need restoring.
    if __CapPickBusy
        return
    __CapPickBusy := true
    CancelAnyPick()
    __Sel_Kind := "region"
    __Sel_sx := __Sel_sy := __Sel_ex := __Sel_ey := 0

    BeginPickHide()
    if (IsNumber(maxKB))
        Cap_MaxKB := Integer(maxKB)

    CoordMode "Mouse", "Screen"
    CapPickVirtualBounds(&vsx, &vsy, &vsw, &vsh)

    g := Gui("-Caption +AlwaysOnTop +ToolWindow -DPIScale")
    __Sel_Gui := g ; cleanup owns it even if Show/initialization fails
    g.OnEvent("Close", CapPickCancel)
    g.OnEvent("Escape", CapPickCancel)
    g.BackColor := "000000"
    g.Opt("+LastFound")
    WinSetTransparent 8
    g.Show("x" vsx " y" vsy " w" vsw " h" vsh)

    __SelBand := Gui("+AlwaysOnTop -Caption +ToolWindow -DPIScale +E0x20 +E0x08000000")
    __SelBand.BackColor := "00FF88"
    WinSetTransparent 54, __SelBand.Hwnd

    CapPickInitialRegionRect(&initialX, &initialY, &initialW, &initialH)
    CapPickStartState("region")
    __CapPickState["translateOnce"] := translateOnce
    if showSavedRegion {
        CapPickApplyRegionRect(initialX, initialY, initialW, initialH)
    } else {
        ; Keep a valid rectangle ready in case the user switches from the mouse
        ; to arrows or an analog stick, but do not draw the previous selection.
        __CapPickState["x"] := initialX, __CapPickState["y"] := initialY
        __CapPickState["w"] := initialW, __CapPickState["h"] := initialH
        CapPickUpdateHud(true)
    }
    __CapPickState["active"] := true
    __Sel_Active := true
    __SelTimerRunning := true
    CapPickUpdateHud(true)
    SetTimer(DrawBand, 15)
    SetTimer(CapPickTick, 20)
}

RegionMessageIsCurrent(hwnd) {
    global __Sel_Active, __Sel_Gui, __CapPickState
    return __Sel_Active && __CapPickState["active"]
        && __CapPickState["kind"] = "region" && IsObject(__Sel_Gui)
        && hwnd = __Sel_Gui.Hwnd
}

RegionMessagePoint(lParam, hwnd, &x, &y) {
    ; Use the event's coordinates, not the cursor's later position. Signed
    ; client coordinates also support monitors to the left/above the primary.
    packed := Buffer(4)
    NumPut("uint", lParam & 0xFFFFFFFF, packed)
    point := Buffer(8)
    NumPut("int", NumGet(packed, 0, "short"), "int", NumGet(packed, 2, "short"), point)
    if !DllCall("user32\ClientToScreen", "ptr", hwnd, "ptr", point, "int")
        throw Error("The selection window is no longer available.")
    x := NumGet(point, 0, "int"), y := NumGet(point, 4, "int")
}

Region_LButtonDown(wParam := 0, lParam := 0, msg := 0, hwnd := 0) {
    if !RegionMessageIsCurrent(hwnd)
        return
    CapPickRun(RegionBeginDrag, lParam, hwnd)
    return 0
}

RegionBeginDrag(lParam, hwnd) {
    global __Sel_Active, __SelDragging, __Sel_sx, __Sel_sy, __CapPickState
    RegionMessagePoint(lParam, hwnd, &__Sel_sx, &__Sel_sy)
    __CapPickState["inputMode"] := "mouse"
    __SelDragging := true ; publish only after both start coordinates exist
}

Region_LButtonUp(wParam := 0, lParam := 0, msg := 0, hwnd := 0) {
    global __SelDragging
    if !RegionMessageIsCurrent(hwnd) || !__SelDragging
        return
    CapPickRun(RegionEndDrag, lParam, hwnd)
    return 0
}

RegionEndDrag(lParam, hwnd) {
    global __Sel_Active, __SelDragging, __Sel_sx, __Sel_sy, __Sel_ex, __Sel_ey
    __SelDragging := false
    RegionMessagePoint(lParam, hwnd, &__Sel_ex, &__Sel_ey)
    FinishRegionPick(__Sel_sx, __Sel_sy, __Sel_ex, __Sel_ey)
    return 0
}

DrawBand(*) {
    return CapPickRun(DrawBandCore)
}

DrawBandCore() {
    global __Sel_Active, __SelDragging, __SelBand, __Sel_sx, __Sel_sy
    if (!__Sel_Active || !__SelDragging)
        return
    CoordMode "Mouse", "Screen"
    MouseGetPos &mx, &my
    x := Min(__Sel_sx, mx), y := Min(__Sel_sy, my)
    w := Max(Abs(mx - __Sel_sx), 2), h := Max(Abs(my - __Sel_sy), 2)
    CapPickApplyRegionRect(x, y, w, h)
}

DestroySelOverlay() {
    CapPickEndSession("canceled")
}

FinishRegionPick(sx, sy, ex, ey) {
    x := Min(sx, ex), y := Min(sy, ey), w := Abs(ex - sx), h := Abs(ey - sy)
    if (w < 4 || h < 4) {
        ToolTip("Selection too small"), SetTimer(() => ToolTip(""), -800)
        return
    }
    FinishRegionPickRect(x, y, w, h)
}

FinishRegionPickRect(x, y, w, h) {
    global Cap_Mode, Cap_Rect, Cap_RectStr, ControlIni, __Sel_Active, __CapPickState
    if !__CapPickState["active"]
        return
    __Sel_Active := false
    __CapPickState["active"] := false ; commit at most once
    CapPickClampRegionRect(&x, &y, &w, &h)
    if __CapPickState.Get("translateOnce", false) {
        FinishTemporaryRegionTranslation(x, y, w, h)
        return
    }
    rectText := x "," y "," w "," h
    IniWrite(rectText, ControlIni, "capture", "rect")
    IniWrite("region", ControlIni, "capture", "mode")
    Cap_Mode := "region"
    Cap_Rect["x"] := x, Cap_Rect["y"] := y, Cap_Rect["w"] := w, Cap_Rect["h"] := h
    Cap_RectStr := rectText
    CapPickEndSession("selected")
    ToolTip("Region selected"), SetTimer(() => ToolTip(""), -700)
}

CapPickMonitorCandidate(monitorIndex) {
    MonitorGet(monitorIndex, &left, &top, &right, &bottom)
    return Map("kind", "region", "monitor", monitorIndex
        , "label", "Full screen - Monitor " monitorIndex
        , "x", left, "y", top, "w", right - left, "h", bottom - top)
}

CapPickMonitorCandidateAt(x, y) {
    Loop MonitorGetCount() {
        MonitorGet(A_Index, &left, &top, &right, &bottom)
        if (x >= left && x < right && y >= top && y < bottom)
            return CapPickMonitorCandidate(A_Index)
    }
    return CapPickMonitorCandidate(MonitorGetPrimary())
}

CapPickIsDesktopClass(className) {
    return className = "Progman" || className = "WorkerW"
        || className = "Shell_TrayWnd" || className = "Shell_SecondaryTrayWnd"
}

CapPickWindowCandidate(hwnd, mouseX := "", mouseY := "") {
    if !hwnd
        return false
    rootHwnd := DllCall("user32\GetAncestor", "ptr", hwnd, "uint", 2, "ptr")
    if rootHwnd
        hwnd := rootHwnd
    className := ""
    try className := WinGetClass("ahk_id " hwnd)
    if CapPickIsDesktopClass(className) {
        if (mouseX = "" || mouseY = "")
            MouseGetPos(&mouseX, &mouseY)
        return CapPickMonitorCandidateAt(mouseX, mouseY)
    }
    if !DllCall("user32\IsWindowVisible", "ptr", hwnd, "int")
        return false
    try {
        if (WinGetPID("ahk_id " hwnd) = ProcessExist())
            return false
        if (WinGetMinMax("ahk_id " hwnd) = -1)
            return false
        exStyle := WinGetExStyle("ahk_id " hwnd)
        if (exStyle & 0x00000080)
            return false
        title := Trim(WinGetTitle("ahk_id " hwnd))
        if (title = "")
            return false
        WinGetPos(&x, &y, &w, &h, "ahk_id " hwnd)
        if (w < 80 || h < 60)
            return false
        cloaked := Buffer(4, 0)
        try {
            if (DllCall("dwmapi\DwmGetWindowAttribute", "ptr", hwnd, "uint", 14
                , "ptr", cloaked.Ptr, "uint", 4, "int") = 0 && NumGet(cloaked, 0, "uint"))
                return false
        }
        exeName := ""
        try exeName := WinGetProcessName("ahk_id " hwnd)
        return Map("kind", "window", "hwnd", hwnd, "label", title
            , "title", title, "class", className, "exe", exeName
            , "x", x, "y", y, "w", w, "h", h)
    }
    return false
}

CapPickEnumerateWindows() {
    candidates := []
    Loop MonitorGetCount()
        candidates.Push(CapPickMonitorCandidate(A_Index))
    for hwnd in WinGetList() {
        candidate := CapPickWindowCandidate(hwnd)
        if IsObject(candidate) && candidate["kind"] = "window"
            candidates.Push(candidate)
    }
    return candidates
}

CapPickShowWindowCandidate(candidate) {
    global __WindowHighlightGui, __HoverBorderHwnd, __CapPickState
    if !IsObject(candidate)
        return
    if !(__CapPickState.Has("active") && __CapPickState["active"]
      && __CapPickState["kind"] = "window")
        return
    if !IsObject(__WindowHighlightGui) {
        __WindowHighlightGui := Gui("+AlwaysOnTop -Caption +ToolWindow -DPIScale +E0x20 +E0x08000000")
        __WindowHighlightGui.BackColor := "00FF88"
        WinSetTransparent(58, __WindowHighlightGui.Hwnd)
    }
    try __WindowHighlightGui.Show("NA x" candidate["x"] " y" candidate["y"]
        . " w" candidate["w"] " h" candidate["h"])
    __HoverBorderHwnd := __WindowHighlightGui.Hwnd
}

CapPickRaiseWindowPreview(candidate, inputMode) {
    if (inputMode != "controller" || !IsObject(candidate)
      || candidate["kind"] != "window")
        return
    hwnd := candidate["hwnd"]
    if (!hwnd || !WinExist("ahk_id " hwnd))
        return

    ; Raise the preview without activating it and without making it permanently
    ; topmost. The translucent picker highlight is shown immediately afterward.
    try DllCall("user32\SetWindowPos"
        , "ptr", hwnd, "ptr", 0
        , "int", 0, "int", 0, "int", 0, "int", 0
        , "uint", 0x0053) ; NOSIZE | NOMOVE | NOACTIVATE | SHOWWINDOW
}

CapPickCandidateIndex(candidate) {
    global __CapPickState
    if !IsObject(candidate) || !__CapPickState.Has("candidates")
        return 0
    for index, existing in __CapPickState["candidates"] {
        if (candidate["kind"] = "window" && existing["kind"] = "window"
         && candidate["hwnd"] = existing["hwnd"])
            return index
        if (candidate["kind"] = "region" && existing["kind"] = "region"
         && candidate["monitor"] = existing["monitor"])
            return index
    }
    return 0
}

CapPickSetWindowCandidate(candidate, index := 0, inputMode := "controller") {
    global __CapPickState
    if !IsObject(candidate)
        return
    state := __CapPickState
    if !(state.Has("active") && state["active"] && state["kind"] = "window")
        return
    if !index
        index := CapPickCandidateIndex(candidate)
    state["currentCandidate"] := candidate
    state["candidateIndex"] := index
    state["inputMode"] := inputMode
    CapPickRaiseWindowPreview(candidate, inputMode)
    CapPickShowWindowCandidate(candidate)
    CapPickUpdateHud(true)
}

CapPickCycleWindow(direction) {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("candidates") && state["candidates"].Length)
        return
    count := state["candidates"].Length
    index := state.Has("candidateIndex") ? state["candidateIndex"] : 0
    if !index
        index := (direction < 0) ? count : 1
    else
        index := Mod(index - 1 + direction + count, count) + 1
    CapPickSetWindowCandidate(state["candidates"][index], index, "controller")
}

; Window hover/click and controller/keyboard cycling share one candidate list.
StartPickWindow(maxKB := "", *) {
    return CapPickRun(StartPickWindowCore, maxKB)
}

StartPickWindowCore(maxKB) {
    global Cap_MaxKB, __CapPickState, Cap_WinTit, __CapPickBusy

    if __CapPickBusy
        return
    __CapPickBusy := true
    CancelAnyPick()
    BeginPickHide()
    if (IsNumber(maxKB))
        Cap_MaxKB := Integer(maxKB)

    CapPickStartState("window")
    state := __CapPickState
    state["candidates"] := CapPickEnumerateWindows()
    state["candidateIndex"] := 0
    MouseGetPos(&mouseX, &mouseY)
    state["lastMouseX"] := mouseX - 1, state["lastMouseY"] := mouseY - 1

    preferredIndex := 0
    if (Cap_WinTit != "") {
        for index, candidate in state["candidates"] {
            if (candidate["kind"] = "window" && candidate["title"] = Cap_WinTit) {
                preferredIndex := index
                break
            }
        }
    }
    if !preferredIndex
        preferredIndex := state["candidates"].Length ? 1 : 0
    state["active"] := true
    if preferredIndex
        CapPickSetWindowCandidate(state["candidates"][preferredIndex], preferredIndex)

    SetTimer(PulseHover, 30)
    SetTimer(CapPickTick, 20)
    PulseHover()
}

PickWindowUnderMouse() {
    MouseGetPos ,, &hwnd
    if (!hwnd)
        return 0

    ; Controls inside an application report their own HWND. Highlight and save
    ; the containing top-level window instead.
    rootHwnd := DllCall("user32\GetAncestor", "ptr", hwnd, "uint", 2, "ptr") ; GA_ROOT
    return rootHwnd ? rootHwnd : hwnd
}

PulseHover() {
    return CapPickRun(PulseHoverCore)
}

PulseHoverCore() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"] && state["kind"] = "window")
        return
    CoordMode("Mouse", "Screen")
    MouseGetPos(&mouseX, &mouseY, &hwnd)
    if (state.Has("lastMouseX") && mouseX = state["lastMouseX"] && mouseY = state["lastMouseY"])
        return
    state["lastMouseX"] := mouseX, state["lastMouseY"] := mouseY
    candidate := CapPickWindowCandidate(hwnd, mouseX, mouseY)
    if IsObject(candidate)
        CapPickSetWindowCandidate(candidate, 0, "mouse")
}

PickWindowClick(*) {
    return CapPickRun(PickWindowClickCore)
}

PickWindowClickCore() {
    global __CapPickState
    state := __CapPickState
    if !(state.Has("active") && state["active"] && state["kind"] = "window")
        return
    if (A_TickCount < state["acceptAfter"])
        return
    CoordMode("Mouse", "Screen")
    MouseGetPos(&mouseX, &mouseY, &hwnd)
    candidate := CapPickWindowCandidate(hwnd, mouseX, mouseY)
    if !IsObject(candidate) {
        ToolTip("No window"), SetTimer(() => ToolTip(""), -700)
        return
    }
    CapPickSetWindowCandidate(candidate, 0, "mouse")
    FinishWindowCandidate()
}

FinishWindowCandidate() {
    global __CapPickState, Cap_Mode, Cap_WinTit, Cap_Rect, Cap_RectStr, ControlIni
    state := __CapPickState
    if !(state.Has("active") && state["active"] && state["kind"] = "window")
        return
    if !(state.Has("currentCandidate") && IsObject(state["currentCandidate"])) {
        ToolTip("No window selected"), SetTimer(() => ToolTip(""), -800)
        return
    }
    candidate := state["currentCandidate"]
    state["active"] := false
    if (candidate["kind"] = "region") {
        rectText := candidate["x"] "," candidate["y"] "," candidate["w"] "," candidate["h"]
        IniWrite(rectText, ControlIni, "capture", "rect")
        IniWrite("region", ControlIni, "capture", "mode")
        Cap_Mode := "region"
        Cap_Rect["x"] := candidate["x"], Cap_Rect["y"] := candidate["y"]
        Cap_Rect["w"] := candidate["w"], Cap_Rect["h"] := candidate["h"]
        Cap_RectStr := rectText
        selectedText := candidate["label"]
    } else {
        IniWrite(candidate["title"], ControlIni, "capture", "winTitle")
        IniWrite(candidate["exe"], ControlIni, "capture", "winExe")
        IniWrite(candidate["class"], ControlIni, "capture", "winClass")
        IniWrite("window", ControlIni, "capture", "mode")
        Cap_Mode := "window", Cap_WinTit := candidate["title"]
        selectedText := candidate["title"]
    }
    CapPickEndSession("selected")
    ToolTip("Selected: " selectedText), SetTimer(() => ToolTip(""), -900)
}

FinishTemporaryRegionTranslation(x, y, w, h) {
    captureStart := A_TickCount
    ; Remove every selector window, but keep the overlays and control panel
    ; hidden until the image is safely captured. Never write the capture target.
    captured := false, temporaryCapturePath := "", temporaryCaptureFailure := "capture_failed"
    try {
        CancelAnyPick()
        ToolTip()
        try DllCall("dwmapi\DwmFlush")
        Sleep(40)
        captured := CaptureSelectedRegionToFile(x, y, w, h, &temporaryCapturePath, &temporaryCaptureFailure)
    } finally {
        CapPickEndSession(captured ? "captured" : "failed")
    }
    if !captured {
        ShowCaptureFailure(temporaryCaptureFailure)
        return false
    }
    ; Explicit input bypasses the multi-capture queue and keeps normal source
    ; tracking for a subsequent quick/detailed explanation of this translation.
    return flushTranslate([temporaryCapturePath], A_TickCount - captureStart, "selected_area")
}

CaptureSelectedRegionToFile(x, y, w, h, &outPath, &failureReason) {
    global ControlIni, Cap_MaxKB, captureDir, __GDI_Ready
    static sequence := 0
    outPath := "", failureReason := ""
    InitGDIPlus()
    if !__GDI_Ready {
        failureReason := "gdi_unavailable"
        return false
    }
    cd := ResolvePath(captureDir)
    if !DirExist(cd)
        DirCreate(cd)
    ; A separate, unique filename cannot overwrite a buffered normal capture.
    sequence += 1
    outPath := cd "\" FormatTime("", "yyyyMMdd-HHmmss") "_selected_" ProcessExist() "_" sequence ".png"
    maxKB := ReadIniInt(ControlIni, "capture", "maxKB", Cap_MaxKB, 100, 10000)
    hb := CaptureRectToBitmap(x, y, w, h)
    if !hb {
        failureReason := "capture_failed"
        return false
    }
    try ok := SaveBitmapPngUnderKB(hb, w, h, outPath, maxKB, &failureReason)
    finally DllCall("DeleteObject", "Ptr", hb)
    if ok
        RegisterScreenshotForStartupCleanup(outPath)
    return ok
}

; Produce a screenshot file from current selection (persisted)
CaptureOnceToFile(&outPath, &failureReason) {
    global Cap_Mode, Cap_Rect, Cap_WinTit, Cap_MaxKB, captureDir
    global ControlIni, Cap_RectStr
    outPath := ""
    failureReason := ""

    ; Always re-sync capture mode + rect from control.ini so that
    ; hotkeys / controller buttons see the latest region/window
    ; without needing to restart the overlay.
    try {
        ; mode: "region" | "window"
        Cap_Mode := IniRead(ControlIni, "capture", "mode", Cap_Mode)
        Cap_WinTit := IniRead(ControlIni, "capture", "winTitle", Cap_WinTit)

        ; rect: "x,y,w,h"
        newRectStr := IniRead(ControlIni, "capture", "rect", Cap_RectStr)
        if (newRectStr != "") {
            rectParts := StrSplit(newRectStr, ",")
            if (rectParts.Length = 4) {
                Cap_Rect["x"] := Integer(rectParts[1])
                Cap_Rect["y"] := Integer(rectParts[2])
                Cap_Rect["w"] := Integer(rectParts[3])
                Cap_Rect["h"] := Integer(rectParts[4])
                Cap_RectStr := newRectStr
            }
        }

        ; max PNG size
        Cap_MaxKB := ReadIniInt(ControlIni, "capture", "maxKB", Cap_MaxKB, 100, 10000)
    } catch as __e {
        ; If INI is missing/broken, just keep the in-memory values.
    }

    InitGDIPlus()
    if (!__GDI_Ready) {
        failureReason := "gdi_unavailable"
        return false
    }

    cd := ResolvePath(captureDir)
    if !DirExist(cd)
        DirCreate(cd)

    ts := FormatTime("", "yyyyMMdd-HHmmss")
    outPath := cd "\" ts "_cap.png"

    if (Cap_Mode = "region") {
        x := Cap_Rect["x"], y := Cap_Rect["y"], w := Cap_Rect["w"], h := Cap_Rect["h"]
        if (w <= 0 || h <= 0) {
            failureReason := "missing_region"
            return false
        }
        hb := CaptureRectToBitmap(x, y, w, h)
        if (!hb) {
            failureReason := "capture_failed"
            return false
        }
        ok := SaveBitmapPngUnderKB(hb, w, h, outPath, Cap_MaxKB, &failureReason)
        DllCall("DeleteObject", "Ptr", hb)
        if ok
            RegisterScreenshotForStartupCleanup(outPath)
        return ok
    } else if (Cap_Mode = "window") {
        MouseGetPos ,, &hw := 0
        ; if we have a title, try to find it; otherwise current under cursor
        if (Cap_WinTit != "") {
            old := A_TitleMatchMode
            SetTitleMatchMode 3
            if WinExist(Cap_WinTit)
                hw := WinExist(Cap_WinTit)
            SetTitleMatchMode old
        }
        if (!hw) {
            failureReason := "window_not_found"
            return false
        }
        WinGetPos , , &ww, &wh, "ahk_id " hw
        hb := CaptureWindowToBitmap(hw)
        if (!hb) {
            failureReason := "capture_failed"
            return false
        }
        ok := SaveBitmapPngUnderKB(hb, ww, wh, outPath, Cap_MaxKB, &failureReason)
        DllCall("DeleteObject", "Ptr", hb)
        if ok
            RegisterScreenshotForStartupCleanup(outPath)
        return ok
    } else {
        failureReason := "missing_target"
        return false
    }
}

ShowCaptureFailure(failureReason) {
    if RegExMatch(failureReason
        , "^size_limit\|(\d+)\|(\d+)\|(\d+)\|(\d+)$", &sizeMatch) {
        limitKB := sizeMatch[1]
        smallestKB := sizeMatch[2]
        smallestSize := sizeMatch[3] "x" sizeMatch[4]
        ToolTip("PNG size limit too low.")
        SetTimer(() => ToolTip(""), -1600)
        detail := "The screenshot was captured, but it could not be reduced below "
            . limitKB . " KB without becoming too small.`n`n"
            . "Increase `"Maximum PNG size (KB)`" in Screenshot Translation. "
            . "1400 KB or higher is recommended."
        if (smallestKB > 0)
            detail .= "`n`nSmallest attempted PNG: " smallestKB " KB at " smallestSize "."
        showText(detail)
        return
    }

    switch failureReason {
        case "missing_region", "missing_target":
            ToolTip("No capture target set.")
            SetTimer(() => ToolTip(""), -1200)
            showText("No target set — click “Capture” to pick a region/window.")
        case "window_not_found":
            ToolTip("Selected window not found.")
            SetTimer(() => ToolTip(""), -1400)
            showText("The selected capture window is no longer available. Reopen it or choose a new target with “Capture”.")
        case "gdi_unavailable":
            ToolTip("Screenshot system unavailable.")
            SetTimer(() => ToolTip(""), -1400)
            showText("GDI+ is not available, so the screenshot could not be created.")
        case "encode_failed":
            ToolTip("PNG creation failed.")
            SetTimer(() => ToolTip(""), -1400)
            showText("The screenshot was captured, but the PNG file could not be created.")
        default:
            ToolTip("Screenshot capture failed.")
            SetTimer(() => ToolTip(""), -1400)
            showText("The configured target could not be captured. Try selecting the region/window again.")
    }
}


sharexRegionHotkey := "^!F1"
sharexDefineHotkey := "^!F2"

ShotBuf := []
global IsTop := LoadCfgInt("winTop", !__EXPLAIN_MODE ? 1 : 0)
global hBrushEdit := 0

global OverlayDir := A_Temp "\JRPG_Overlay"
global AudioTxt     := OverlayDir . "\audio.txt"
global OcrTxt       := OverlayDir . "\ocr.txt"
global OcrDoneTxt   := OverlayDir . "\ocr.done"
global ExplainerTxt := OverlayDir . "\explainer.txt"
global ExplainerDoneTxt := OverlayDir . "\explainer.done"
global PauseFlag    := OverlayDir "\audio.pause"
global __OcrText := ""
global __AudioText := ""
global __LastAudioRaw := ""
global __LastOcrRaw   := ""
global __LastOcrDoneRaw := ""
global __LastExplainRaw := ""
global __LastExplainDoneRaw := ""
global __TranslationWorker := 0
global __TranslationPid := 0
global __TranslationRequestId := ""
global __TranslationStartedAt := 0
global __TranslationExitedAt := 0
global __TranslationTimeoutMs := 120000

MinW := 200, MinH := 120

; Ensure the bounds INI exists and has defaults on first run
EnsureBoundsIni(){
    global BoundsIni
    sentinel := "__MISSING__"
    if (IniRead(BoundsIni, "win", "x", sentinel) = sentinel) {
        ; First run — seed defaults
        IniWrite(120, BoundsIni, "win", "x")
        IniWrite(120, BoundsIni, "win", "y")
        IniWrite(900, BoundsIni, "win", "w")
        IniWrite(500, BoundsIni, "win", "h")
        ; If we can resolve DPI later, that's fine; 96 is a safe seed.
        IniWrite(96,  BoundsIni, "win", "dpi")
    }
}

LoadOverlayBounds(){
    global BoundsIni, MinW, MinH, Overlay
    x := ReadIniInt(BoundsIni, "win", "x", 120, -2147483648, 2147483647)
    y := ReadIniInt(BoundsIni, "win", "y", 120, -2147483648, 2147483647)
    w := ReadIniInt(BoundsIni, "win", "w", 900, MinW, 32767)
    h := ReadIniInt(BoundsIni, "win", "h", 500, MinH, 32767)
    savedDPI := ReadIniInt(BoundsIni, "win", "dpi", 96, 48, 960)

    Dbg("LoadBounds ini: x=" x " y=" y " w=" w " h=" h " savedDPI=" savedDPI " (no DPI scaling; using DIP units)")
    ; Values in overlay.ini are stored in DIP (device-independent pixels); no scaling needed.
    w := Max(w, MinW), h := Max(h, MinH)

    local b := Map("x", x, "y", y, "w", w, "h", h)
    b := EnsureBoundsOnScreen(b, savedDPI)
    DbgRect("LoadBounds after clamp", b["x"], b["y"], b["w"], b["h"])
    return b
}
SaveOverlayBounds(){
    global Overlay, BoundsIni
        try {
        ; Save outer X/Y but CLIENT W/H (Show("w h") expects client size)
        Overlay.GetPos(&x, &y, , ,)          ; outer position
        Overlay.GetClientPos(,, &cw, &ch)    ; client width/height
        IniWrite(x,  BoundsIni, "win", "x")
        IniWrite(y,  BoundsIni, "win", "y")
        IniWrite(cw, BoundsIni, "win", "w")
        IniWrite(ch, BoundsIni, "win", "h")
        dpi := GetWindowDPI(Overlay.Hwnd)
        IniWrite(dpi, BoundsIni, "win", "dpi")
        Dbg("SaveBounds x=" x " y=" y " w(client)=" cw " h(client)=" ch " dpi=" dpi)
    }
}

; Ensure our process uses per-monitor DPI so coordinates match across displays
try DllCall("Shcore\SetProcessDpiAwareness", "Int", 2)  ; PROCESS_PER_MONITOR_DPI_AWARE
catch {
    try DllCall("User32\SetProcessDPIAware") ; legacy fallback
}

global Overlay, RectOuter, RectInner, RectPanel, OutputCtl, ClickShield, StatusCtl, FocusSink, CtxMenu
global OverlayMoreCtl, OverlayCloseCtl
global OverlayHoverControlsVisible := false
global OverlayHoverLastInsideTick := 0
LoadOverlayPrivateFonts()
; WS_EX_NOACTIVATE keeps the overlay visible/topmost while making it incapable
; of taking foreground focus from Big Box, an emulator, or a game.
Overlay := Gui("-Caption +Resize +ToolWindow +E0x08000000 +MinSize" . MinW . "x" . MinH . " +0x02000000", __WIN_TITLE)  ; +WS_CLIPCHILDREN
Overlay.opt(IsTop ? "+AlwaysOnTop" : "-AlwaysOnTop")
Overlay.OnEvent("Close", HandleGuiClose.Bind(SCRIPT_PID))
Overlay.OnEvent("Escape", (*) => ExitApp())
Overlay.OnEvent("Size",   OnResize)

OnMessage(0x4A,  WM_COPYDATA)     ; WM_COPYDATA
OnMessage(0x0201, Region_LButtonDown)
OnMessage(0x0202, Region_LButtonUp)
OnMessage(0x0201, WM_LBUTTONDOWN) ; left down for dragging
OnMessage(0x0133, PaintEdit)  ; WM_CTLCOLOREDIT
OnMessage(0x0138, PaintStatic) ; WM_CTLCOLORSTATIC for RectOuter/RectInner/RectPanel
OnMessage(0x002B, PaintOverlayButtons) ; WM_DRAWITEM for hover menu/close controls
OnMessage(0x0014, EraseAnyBg)  ; WM_ERASEBKGND (Overlay/Panel/RichEdit/Inner/Outer)
OnMessage(0x0231, EnterSizeMove) ; WM_ENTERSIZEMOVE
OnMessage(0x0232, ExitSizeMove)  ; WM_EXITSIZEMOVE
OnMessage(0x8031, AfterSizeMoveRepaint) ; WM_APP+0x31 - deferred repaint after drag
OnMessage(0x0138, PaintEdit)      ; WM_CTLCOLORSTATIC (modern)
OnMessage(0x0232, SaveOnMoveSizeEnd) ; WM_EXITSIZEMOVE
; Wheel scrolling is handled below without focusing the RichEdit.
OnMessage(0x0007, HideOutputCaretOnFocus) ; WM_SETFOCUS → keep RichEdit caret hidden
OnMessage(0x0006, RefocusOverlaySink) ; WM_ACTIVATE
OnMessage(0x0018, RefocusOverlaySink) ; WM_SHOWWINDOW
OnMessage(0x0021, OutputMouseActivate) ; WM_MOUSEACTIVATE
OnMessage(0x0084, OutputHitTest) ; WM_NCHITTEST
OnMessage(0x0201, BlockOutputMouse) ; WM_LBUTTONDOWN
OnMessage(0x0202, BlockOutputMouse) ; WM_LBUTTONUP
OnMessage(0x0203, BlockOutputMouse) ; WM_LBUTTONDBLCLK

RectOuter := Overlay.AddText("x0 y0 w0 h0")
RectInner := Overlay.AddText("x0 y0 w0 h0")
RectPanel := Overlay.AddText("x0 y0 w0 h0")
; Invisible focus target so the RichEdit never keeps a visible caret.
FocusSink := Overlay.AddEdit("x-20 y-20 w1 h1 -Tabstop -Border")
; NEW: use RichEdit (needs Msftedit.dll)
DllCall("LoadLibrary", "str", "Msftedit.dll", "ptr")
; Add styles as numeric flags at creation:
; +0x0004  ES_MULTILINE
; +0x0040  ES_AUTOVSCROLL
; +0x0800  ES_READONLY
; +0x200000 WS_VSCROLL
OutputCtl := Overlay.Add(
    "Custom",
    "ClassRICHEDIT50W x0 y0 w0 h0 +Theme -E0x200 -Border +0x0004 +0x0040 +0x0800"
)
; Transparent mouse shield: RichEdit stays visible/themed, but never receives clicks.
ClickShield := Overlay.AddText("x0 y0 w0 h0 BackgroundTrans")
; Small in-window status glyph. Keep its footprint out of the first text line.
StatusCtl := Overlay.AddText("x0 y0 w24 h24 Center +0x200 +E0x20 Hidden BackgroundTrans", "⌛")
StatusCtl.SetFont("s13 c" . TXT_COLOR, "Segoe UI Symbol")
; Borderless hover chrome. These controls start hidden and off-canvas so they
; cannot reserve space, intercept clicks, or cover text while invisible.
OverlayMoreCtl := Overlay.AddButton("x-200 y-200 w24 h24 Hidden -Tabstop", "...")
OverlayCloseCtl := Overlay.AddButton("x-200 y-200 w24 h24 Hidden -Tabstop", "×")
OverlayMoreCtl.SetFont("s9 c" . TXT_COLOR, "Segoe UI")
OverlayCloseCtl.SetFont("s11 c" . TXT_COLOR, "Segoe UI")
SetOverlayButtonOwnerDraw(OverlayMoreCtl)
SetOverlayButtonOwnerDraw(OverlayCloseCtl)
OverlayMoreCtl.Enabled := false
OverlayCloseCtl.Enabled := false
OverlayMoreCtl.OnEvent("Click", ShowOverlayMenuFromHover)
OverlayCloseCtl.OnEvent("Click", CloseOverlayFromHover)

; Background (avoid white)
EM_SETBKGNDCOLOR := 0x0443
SendMessage(EM_SETBKGNDCOLOR, 0, HexToBGR(BOX_BG), OutputCtl.Hwnd)

; Allow large text (256k chars)
EM_EXLIMITTEXT := 0x0435
SendMessage(EM_EXLIMITTEXT, 0, 262144, OutputCtl.Hwnd)
StartOutputCaretSuppression()
QueueFocusOverlaySink()

; Hide scrollbars (keep wheel/keyboard scrolling)
DllCall("user32\ShowScrollBar", "ptr", OutputCtl.Hwnd, "int", 1, "int", 0) ; SB_VERT = 1
DllCall("user32\ShowScrollBar", "ptr", OutputCtl.Hwnd, "int", 0, "int", 0) ; SB_HORZ = 0

GWL_STYLE := -16
WS_VSCROLL := 0x00200000, ES_DISABLENOSCROLL := 0x00002000
style := DllCall("user32\GetWindowLongPtr", "ptr", OutputCtl.Hwnd, "int", GWL_STYLE, "ptr")
DllCall("user32\SetWindowLongPtr", "ptr", OutputCtl.Hwnd, "int", GWL_STYLE, "ptr", style & ~(WS_VSCROLL|ES_DISABLENOSCROLL))
DllCall("user32\SetWindowPos", "ptr", OutputCtl.Hwnd, "ptr", 0, "int", 0, "int", 0, "int", 0, "int", 0, "uint", 0x27) ; SWP_NOSIZE|NOMOVE|NOZORDER|FRAMECHANGED

if !IsSet(gWheelHook) || !gWheelHook {
    OnMessage(0x020A, WheelToEdit) ; WM_MOUSEWHEEL
	OnMessage(0x024E, WheelToEdit) ; WM_POINTERWHEEL
    gWheelHook := true
}
RegisterOverlayWheelHotkeys()

CtxMenu := Menu()
CtxMenu.Add("Copy text", CtxCopyText)
CtxMenu.Add("Clear",     CtxClear)
CtxMenu.Add()
CtxMenu.Add("Always on top (toggle" . (__EXPLAIN_MODE ? " — Ctrl+Shift+X" : " — Ctrl+Shift+H") . ")", ToggleTop)
CtxMenu.Add("Reset window", ResetWindow)
CtxMenu.Add("Close " . __WIN_TITLE . " overlay", (*) => ExitApp())
Overlay.OnEvent("ContextMenu", ShowContextMenu)

ApplyTheme()
EnsureBoundsIni()
wnd := LoadOverlayBounds()
Overlay.Show("NA x" wnd["x"] " y" wnd["y"] " w" wnd["w"] " h" wnd["h"])
ApplyConfiguredStartupZOrder()
QueueHideOutputCaret()
QueueFocusOverlaySink()
HideOSRim(Overlay.Hwnd)
DbgRect("Shown", wnd["x"], wnd["y"], wnd["w"], wnd["h"])

ico := A_ScriptDir "\icon.ico"
try TraySetIcon(ico)

if !DirExist(OverlayDir)
    DirCreate(OverlayDir)

; start polling based on mode, clearing the relevant files first
if (__EXPLAIN_MODE) {
    ClearExplainerFile()
    SetTimer(() => PollExplainerFile(), 100)
    PollExplainerFile()
} else {
    ; In Translator mode, clear both OCR and Audio files on start
    ClearOcrFile()
    ClearAudioFile()
    SetTimer(() => PollOcrFile(), 100)
    SetTimer(() => PollAudioSubtitle(), 100)
    SetTimer(CheckTranslationProcess, 250)
    EnsureIniDefault(ControlIni, "cfg", "persistentTranslationWorker", 1)
    SetTimer(PrewarmTranslationWorker, -1)
    PollOcrFile()
    PollAudioSubtitle()
}
; watch for Control Panel “apply” signal
SetTimer(CheckCmdSignals, 120)
RenderCombined()
OnResize(Overlay)
SetTimer(UpdateOverlayHoverControls, 100)


WM_COPYDATA(wParam, lParam, msg, hwnd) {
    global Overlay
    global BOX_BG, BDR_OUT, BDR_IN, TXT_COLOR
    global FONT_NAME, FONT_SIZE, FONT_BOLD, BOX_PAD, OUTER_W, INNER_W

    Critical
    settingsStr := StrGet(NumGet(lParam + A_PtrSize*2, "UPtr"))
    Dbg("WM_COPYDATA raw='" SubStr(settingsStr, 1, 240) (StrLen(settingsStr)>240 ? "...":"") "'")
; --- Debounce theme packets right after drag ends (safe version) ---
    if (IsSet(raw) && InStr(raw, "trans=") && IsSet(RESIZE_END_TICK) && (A_TickCount - RESIZE_END_TICK) < 250) {
        Dbg("WM_COPYDATA: suppressed trans packet due to recent size/move")
        return 1
    }

    local x := -1, y := -1, w := -1, h := -1
    local capPickRequested := false, capPickKind := "", capPickMaxKB := ""
    local showSavedRegion := true
    srcDPI := 0

    for pair in StrSplit(settingsStr, "|") {
    kv := StrSplit(pair, "=")
    if (kv.Length != 2)
        continue
    key := kv[1], val := kv[2]

        if (key = "trans") {
            if IsSet(Overlay) && IsObject(Overlay)
                WinSetTransparent(val, "ahk_id " Overlay.Hwnd)
		        } else if (key = "capcmd" && val = "pick") {
            capPickRequested := true
        } else if (key = "kind") {
            capPickKind := val   ; "region" | "window"
        } else if (key = "maxkb") {
            capPickMaxKB := Integer(val)
        } else if (key = "regionpreset") {
            showSavedRegion := Integer(val) != 0
        } else if (key = "bg") {
            BOX_BG := val
        } else if (key = "b_out") {
            BDR_OUT := val
        } else if (key = "b_in") {
            BDR_IN := val
        } else if (key = "txt") {
            TXT_COLOR := val
		} else if (key = "name") {
            global NAME_COLOR
            NAME_COLOR := val
        } else if (key = "font") {
            FONT_NAME := val
        } else if (key = "size") {
            FONT_SIZE := Integer(val)
        } else if (key = "bold") {
            FONT_BOLD := Integer(val) ? 1 : 0
        } else if (key = "pad") {
            BOX_PAD := Integer(val)
        } else if (key = "w_out" || key = "outw") {
            OUTER_W := Integer(val)
        } else if (key = "w_in"  || key = "inw") {
            INNER_W := Integer(val)
			; after both widths could have been set, this is a convenient place
            Dbg("Applied border widths OUTER_W=" OUTER_W " INNER_W=" INNER_W)
			} else if (key = "action" && val = "save_bounds") {
            Dbg("Received save_bounds command.")
            SetTimer(SaveOverlayBounds, -1) ; Save immediately after this message is processed
        } else if (key = "x") {
            x := Integer(val)
        } else if (key = "y") {
            y := Integer(val)
        } else if (key = "w") {
            w := Integer(val)
        } else if (key = "h") {
            h := Integer(val)
        } else if (key = "dpi") {
            srcDPI := Integer(val)
        }
    }

    ; Old profiles and older control panels may still send separate border
    ; settings. Collapse them before painting so they cannot reappear.
    NormalizeUnifiedWindowStyle()
    ApplyTheme()

    if (x != -1 && y != -1 && w != -1 && h != -1) {
        Dbg("WM_COPYDATA parsed x=" x " y=" y " w=" w " h=" h " srcDPI=" srcDPI)
        ; These values use the same mixed units as overlay.ini: physical X/Y
        ; plus client W/H in DIPs. Gui.Show understands that representation;
        ; Gui.Move scales every argument and would multiply X/Y at high DPI.
        w := Max(w, 100), h := Max(h, 100)
        local bounds := Map("x", x, "y", y, "w", w, "h", h)
        local boundsDPI := srcDPI > 0 ? srcDPI : GetWindowDPI(Overlay.Hwnd)
        local safeBounds := EnsureBoundsOnScreen(bounds, boundsDPI)
        DbgRect("WM_COPYDATA clamp", safeBounds["x"], safeBounds["y"], safeBounds["w"], safeBounds["h"])
        Overlay.Show("NA x" safeBounds["x"] " y" safeBounds["y"] " w" safeBounds["w"] " h" safeBounds["h"])
        SetTimer(() => SaveOverlayBounds(), -75)
    }
	
	    ; Handle capture picker command after parsing all pairs
    if capPickRequested {
        if (capPickKind = "temporary")
            StartPickTranslateRegion(capPickMaxKB, showSavedRegion)
        else if (capPickKind = "region")
            StartPickRegion(capPickMaxKB, showSavedRegion)
        else
            StartPickWindow(capPickMaxKB)
        return
    }


    OnResize(Overlay)
    OnResize(Overlay)
    SetTimer(SaveOverlayBounds, -1)
    HideOSRim(Overlay.Hwnd)
    return true
}

ApplyTheme() {
    global Overlay, RectOuter, RectInner, RectPanel, OutputCtl, StatusCtl, hBrushEdit
    global OverlayMoreCtl, OverlayCloseCtl
    global BOX_BG, BDR_OUT, BDR_IN, TXT_COLOR, FONT_NAME, FONT_SIZE, FONT_BOLD, BOX_PAD

    Overlay.BackColor := BDR_OUT
    RectOuter.Opt("Background" . BDR_OUT)
    RectInner.Opt("Background" . BDR_IN)
    RectPanel.Opt("Background" . BOX_BG)
    ; Example shape – keep your function name/signature
    OnCtlColorEdit(wParam, lParam, *) {
       hdc := wParam
        ; TXT_COLOR/BOX_BG are your globals
        DllCall("SetTextColor", "ptr", hdc, "int", ((TXT_COLOR & 0xFF) << 16) | (TXT_COLOR & 0xFF00) | ((TXT_COLOR >> 16) & 0xFF))
        DllCall("SetBkColor",  "ptr", hdc, "int", ((BOX_BG   & 0xFF) << 16) | (BOX_BG   & 0xFF00) | ((BOX_BG   >> 16) & 0xFF))
        return hBrushEdit
    }


    fontOptions := "s" . FONT_SIZE . " c" . TXT_COLOR . (FONT_BOLD ? " bold" : " norm")
    Overlay.SetFont(fontOptions, FONT_NAME)
    OutputCtl.SetFont(fontOptions, FONT_NAME)
    if (IsSet(StatusCtl) && StatusCtl)
        StatusCtl.SetFont("s13 c" . TXT_COLOR, "Segoe UI Symbol")
    if (IsSet(OverlayMoreCtl) && OverlayMoreCtl)
        OverlayMoreCtl.SetFont("s9 c" . TXT_COLOR, "Segoe UI")
    if (IsSet(OverlayCloseCtl) && OverlayCloseCtl)
        OverlayCloseCtl.SetFont("s11 c" . TXT_COLOR, "Segoe UI")

    OutputCtl.BackColor := BOX_BG
    DllCall("UxTheme\SetWindowTheme", "ptr", OutputCtl.Hwnd, "str", " ", "str", " ")

    ; Recreate the cached brush for CTL-COLOR painting
    if (hBrushEdit) {
        DllCall("gdi32\DeleteObject", "ptr", hBrushEdit)
        hBrushEdit := 0
    }
    hBrushEdit := MakeBrush(BOX_BG)

    ; Ensure the RichEdit also updates its internal background color
    try SetRichEditBg(OutputCtl, BOX_BG)

    ; Margins
    EC_LEFTMARGIN := 1, EC_RIGHTMARGIN := 2
    SendMessage(0x00D3, EC_LEFTMARGIN|EC_RIGHTMARGIN, (Integer(BOX_PAD)<<16)|Integer(BOX_PAD), OutputCtl.Hwnd)

    ; Force an immediate repaint (erase + update now)
    try DllCall("User32\RedrawWindow", "ptr", OutputCtl.Hwnd, "ptr", 0, "ptr", 0
        , "uint", 0x0001 | 0x0004 | 0x0100) ; RDW_INVALIDATE|RDW_ERASE|RDW_UPDATENOW
		    ; ensure outer/inner/panel and edit update immediately
    RefreshAllBg()
    ; SetFont resets a RichEdit's existing character colors to the system
    ; default. Rebuild the stored text formatting immediately so live changes
    ; retain the configured weight, text/name colors, and inline italics.
    RenderCombined(true)
    QueueHideOutputCaret()
}

RefreshAllBg() {
    global Overlay, RectOuter, RectInner, RectPanel, OutputCtl
    global BOX_BG, BDR_IN, BDR_OUT
    global hBrushOuter, hBrushInner, hBrushPanel, hBrushEdit

    ; Initialize only unset globals; never lose a live handle before deleting it.
    if !IsSet(hBrushOuter)
        hBrushOuter := 0
    if !IsSet(hBrushInner)
        hBrushInner := 0
    if !IsSet(hBrushPanel)
        hBrushPanel := 0
    if !IsSet(hBrushEdit)
        hBrushEdit := 0

    ; Re-create brushes so they match the newest colors.
    if (hBrushOuter) {
        DllCall("gdi32\DeleteObject", "ptr", hBrushOuter)
        hBrushOuter := 0
    }
    if (hBrushInner) {
        DllCall("gdi32\DeleteObject", "ptr", hBrushInner)
        hBrushInner := 0
    }
    if (hBrushPanel) {
        DllCall("gdi32\DeleteObject", "ptr", hBrushPanel)
        hBrushPanel := 0
    }
    if (hBrushEdit) {
        DllCall("gdi32\DeleteObject", "ptr", hBrushEdit)
        hBrushEdit := 0
    }

    hBrushOuter := MakeBrush(ToHex6(BDR_OUT))
    hBrushInner := MakeBrush(ToHex6(BDR_IN))
    hBrushPanel := MakeBrush(ToHex6(BOX_BG))
    hBrushEdit  := MakeBrush(ToHex6(BOX_BG))

    ; set GUI control backgrounds (keeps your existing logic consistent)
    RectOuter.Opt("Background" . BDR_OUT)
    RectInner.Opt("Background" . BDR_IN)
    RectPanel.Opt("Background" . BOX_BG)

    ; re-apply RichEdit BG
    SetRichEditBg(OutputCtl, BOX_BG)

    ; blast redraws so everything takes effect instantly
    for hwnd in [RectOuter.Hwnd, RectInner.Hwnd, RectPanel.Hwnd, OutputCtl.Hwnd, Overlay.Hwnd] {
        DllCall("User32\RedrawWindow", "ptr", hwnd, "ptr", 0, "ptr", 0
            , "uint", 0x0001 | 0x0004 | 0x0200 | 0x0100) ; INVALIDATE|ERASE|ALLCHILDREN|UPDATENOW
    }
}

WM_LBUTTONDOWN(wParam, lParam, msg, hwnd) {
    global Overlay, OutputCtl, ClickShield
    if (IsSet(OutputCtl) && OutputCtl && hwnd = OutputCtl.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
        return 0
    }
    if (IsSet(ClickShield) && ClickShield && hwnd = ClickShield.Hwnd) {
        QueueHideOutputCaret()
        QueueFocusOverlaySink()
        return 0
    }
    if (hwnd = Overlay.Hwnd)
        PostMessage(0xA1, 2, -1, , "ahk_id " hwnd)
}

PaintEdit(wParam, lParam, *) {
    global OutputCtl, hBrushEdit, BOX_BG, TXT_COLOR
    if (lParam = OutputCtl.Hwnd) {
        if (!hBrushEdit)
            hBrushEdit := MakeBrush(BOX_BG)
        DllCall("gdi32\SetTextColor", "ptr", wParam, "int", HexToBGR(TXT_COLOR))
        DllCall("gdi32\SetBkColor",  "ptr", wParam, "int", HexToBGR(BOX_BG))
        Dbg("PaintEdit hit: BG=" BOX_BG " brush=" hBrushEdit)
        return hBrushEdit
    }
}

; Map WM_CTLCOLORSTATIC for our three rectangles so they recolor instantly.
PaintStatic(wParam, lParam, *) {
    global RectOuter, RectInner, RectPanel, StatusCtl
    global OverlayMoreCtl, OverlayCloseCtl
    global BDR_OUT, BDR_IN, BOX_BG, TXT_COLOR
    global hBrushOuter, hBrushInner, hBrushPanel

if (lParam = RectOuter.Hwnd) {
    if (!IsSet(hBrushOuter) || !hBrushOuter)
        hBrushOuter := MakeBrush(ToHex6(BDR_OUT))
    DllCall("gdi32\SetBkColor", "ptr", wParam, "int", ColorToBGR(BDR_OUT))
    return hBrushOuter
}

if (lParam = RectInner.Hwnd) {
    if (!IsSet(hBrushInner) || !hBrushInner)
        hBrushInner := MakeBrush(ToHex6(BDR_IN))
    DllCall("gdi32\SetBkColor", "ptr", wParam, "int", ColorToBGR(BDR_IN))
    return hBrushInner
}

if (lParam = RectPanel.Hwnd) {
    if (!IsSet(hBrushPanel) || !hBrushPanel)
        hBrushPanel := MakeBrush(ToHex6(BOX_BG))
    DllCall("gdi32\SetBkColor", "ptr", wParam, "int", ColorToBGR(BOX_BG))
    return hBrushPanel
}

if (IsSet(StatusCtl) && StatusCtl && lParam = StatusCtl.Hwnd) {
    DllCall("gdi32\SetTextColor", "ptr", wParam, "int", ColorToBGR(TXT_COLOR))
    DllCall("gdi32\SetBkMode", "ptr", wParam, "int", 1) ; TRANSPARENT
    return DllCall("gdi32\GetStockObject", "int", 5, "ptr") ; HOLLOW_BRUSH
}

}

SetOverlayButtonOwnerDraw(overlayButtonControl) {
    if !(IsSet(overlayButtonControl) && overlayButtonControl && overlayButtonControl.Hwnd)
        return

    if (A_PtrSize = 8) {
        overlayButtonStyle := DllCall("user32\GetWindowLongPtrW", "ptr", overlayButtonControl.Hwnd
            , "int", -16, "ptr") ; GWL_STYLE
        overlayButtonStyle := (overlayButtonStyle & ~0xF) | 0xB ; clear type, then BS_OWNERDRAW
        DllCall("user32\SetWindowLongPtrW", "ptr", overlayButtonControl.Hwnd
            , "int", -16, "ptr", overlayButtonStyle, "ptr")
    } else {
        overlayButtonStyle := DllCall("user32\GetWindowLongW", "ptr", overlayButtonControl.Hwnd
            , "int", -16, "uint")
        overlayButtonStyle := (overlayButtonStyle & ~0xF) | 0xB
        DllCall("user32\SetWindowLongW", "ptr", overlayButtonControl.Hwnd
            , "int", -16, "uint", overlayButtonStyle, "uint")
    }
    DllCall("user32\SendMessageW", "ptr", overlayButtonControl.Hwnd
        , "uint", 0x00F4, "ptr", 0xB, "ptr", 1, "ptr") ; BM_SETSTYLE, redraw
}

PaintOverlayButtons(wParam, lParam, *) {
    global OverlayMoreCtl, OverlayCloseCtl, BOX_BG, TXT_COLOR, hBrushPanel
    if !lParam
        return

    hwndOffset := A_PtrSize = 8 ? 24 : 20
    hdcOffset := hwndOffset + A_PtrSize
    rectOffset := hdcOffset + A_PtrSize
    hwndItem := NumGet(lParam, hwndOffset, "ptr")
    if !(IsSet(OverlayMoreCtl) && OverlayMoreCtl
        && IsSet(OverlayCloseCtl) && OverlayCloseCtl
        && (hwndItem = OverlayMoreCtl.Hwnd || hwndItem = OverlayCloseCtl.Hwnd))
        return

    hdc := NumGet(lParam, hdcOffset, "ptr")
    if !hdc
        return
    if (!IsSet(hBrushPanel) || !hBrushPanel)
        hBrushPanel := MakeBrush(ToHex6(BOX_BG))

    rectPtr := lParam + rectOffset
    DllCall("user32\FillRect", "ptr", hdc, "ptr", rectPtr, "ptr", hBrushPanel)
    oldBkMode := DllCall("gdi32\SetBkMode", "ptr", hdc, "int", 1, "int") ; TRANSPARENT
    oldTextColor := DllCall("gdi32\SetTextColor", "ptr", hdc
        , "int", ColorToBGR(TXT_COLOR), "int")
    controlFont := DllCall("user32\SendMessageW", "ptr", hwndItem
        , "uint", 0x0031, "ptr", 0, "ptr", 0, "ptr") ; WM_GETFONT
    oldFont := controlFont
        ? DllCall("gdi32\SelectObject", "ptr", hdc, "ptr", controlFont, "ptr")
        : 0

    glyph := hwndItem = OverlayMoreCtl.Hwnd ? "..." : "×"
    DllCall("user32\DrawTextW", "ptr", hdc, "wstr", glyph, "int", -1
        , "ptr", rectPtr, "uint", 0x0001 | 0x0004 | 0x0020 | 0x0800, "int")
        ; DT_CENTER|DT_VCENTER|DT_SINGLELINE|DT_NOPREFIX

    if oldFont
        DllCall("gdi32\SelectObject", "ptr", hdc, "ptr", oldFont, "ptr")
    DllCall("gdi32\SetTextColor", "ptr", hdc, "int", oldTextColor)
    DllCall("gdi32\SetBkMode", "ptr", hdc, "int", oldBkMode)
    return 1
}

; Force background erase for the RichEdit so it never flashes an old/system color.
; Fill background for Overlay, RectPanel and RichEdit with BOX_BG so no system color leaks in.
EraseAnyBg(wParam, lParam, msg, hwnd) {
    global Overlay, RectPanel, RectInner, RectOuter, OutputCtl
    global BOX_BG, BDR_IN, BDR_OUT
    global hBrushEdit, hBrushPanel, hBrushInner, hBrushOuter

    if (hwnd != Overlay.Hwnd && hwnd != RectPanel.Hwnd && hwnd != RectInner.Hwnd
        && hwnd != RectOuter.Hwnd && hwnd != OutputCtl.Hwnd)
        return

    ; Choose a cached brush by window; allocate only when it is missing.
    brush := 0
    if (hwnd = RectPanel.Hwnd) {
        if (!IsSet(hBrushPanel) || !hBrushPanel)
            hBrushPanel := MakeBrush(ToHex6(BOX_BG))
        brush := hBrushPanel
    } else if (hwnd = RectInner.Hwnd) {
        if (!IsSet(hBrushInner) || !hBrushInner)
            hBrushInner := MakeBrush(ToHex6(BDR_IN))
        brush := hBrushInner
    } else if (hwnd = RectOuter.Hwnd) {
        if (!IsSet(hBrushOuter) || !hBrushOuter)
            hBrushOuter := MakeBrush(ToHex6(BDR_OUT))
        brush := hBrushOuter
    } else if (hwnd = OutputCtl.Hwnd) {
        if (!IsSet(hBrushEdit) || !hBrushEdit)
            hBrushEdit := MakeBrush(ToHex6(BOX_BG))
        brush := hBrushEdit
    }
    if (!brush)
        return

    rc := Buffer(16, 0)
    DllCall("User32\GetClientRect", "ptr", hwnd, "ptr", rc)
    DllCall("User32\FillRect", "ptr", wParam, "ptr", rc, "ptr", brush)
    Dbg("EraseAnyBg hwnd=" hwnd " filled")
    return 1
}

EnterSizeMove(wParam, lParam, msg, hwnd) {
    global Overlay, OutputCtl, RESIZE_LOCK
    if (hwnd != Overlay.Hwnd)
        return
    RESIZE_LOCK := true
    ; suspend RichEdit painting while the user is dragging the window
    SendMessage(0x000B, 0, 0, OutputCtl.Hwnd) ; WM_SETREDRAW(FALSE)
    Dbg("EnterSizeMove: redraw suspended")
    return 0
}

ExitSizeMove(wParam, lParam, msg, hwnd) {
    global Overlay, RESIZE_LOCK, RESIZE_END_TICK
    if (hwnd != Overlay.Hwnd)
        return
    RESIZE_LOCK := false
    RESIZE_END_TICK := A_TickCount    ; remember when the drag ended

    ; Defer the repaint to avoid racing the system’s final paint
    DllCall("User32\PostMessage", "ptr", Overlay.Hwnd, "uint", 0x8031, "ptr", 0, "ptr", 0) ; WM_APP+0x31
    Dbg("ExitSizeMove: posted deferred repaint")
    return 0
}

AfterSizeMoveRepaint(wParam, lParam, msg, hwnd) {
    global Overlay, OutputCtl, BOX_BG, hBrushEdit
    if (hwnd != Overlay.Hwnd)
        return

    ; Re-enable redraw for the RichEdit now that OS is done with its own pass
    SendMessage(0x000B, 1, 0, OutputCtl.Hwnd) ; WM_SETREDRAW(TRUE)

    if (!hBrushEdit)
        hBrushEdit := MakeBrush(BOX_BG)

    ; Re-apply the background (EM_SETBKGNDCOLOR inside SetRichEditBg)
    SetRichEditBg(OutputCtl, BOX_BG)

    ; Force complete erase + paint now, including children.
    DllCall("User32\RedrawWindow", "ptr", OutputCtl.Hwnd, "ptr", 0, "ptr", 0
        , "uint", 0x0001 | 0x0004 | 0x0200 | 0x0100) ; INVALIDATE|ERASE|ALLCHILDREN|UPDATENOW

    ; One more nudge to be extra-safe on some themes:
    DllCall("User32\UpdateWindow", "ptr", OutputCtl.Hwnd)

    ; RichEdit can recreate its caret during the final resize paint.
    QueueHideOutputCaret()
    QueueFocusOverlaySink()

    Dbg("AfterSizeMoveRepaint: BG re-applied=" BOX_BG " brush=" hBrushEdit)
    return 0
}

SaveOnMoveSizeEnd(wParam, lParam, msg, hwnd) {
    global Overlay
    if (hwnd = Overlay.Hwnd)
        SaveOverlayBounds()
}

showText(txt) {
    global __OcrText, __AudioText
    HideOverlayStatus()
    norm := StrReplace(txt, "`r`n", "`n")
    norm := StrReplace(norm, "`r", "`n")
    norm := StrReplace(norm, "`n", "`r`n")
    __OcrText := norm
    __AudioText := ""   ; screenshots clear audio text
    RenderCombined()
    ScrollOutputToTop()
}

ShowOverlayStatus(symbol := "⌛") {
    global StatusCtl
    if !(IsSet(StatusCtl) && StatusCtl)
        return
    try StatusCtl.Text := symbol
    try StatusCtl.Visible := true
    LayoutOverlayTopRightControls()
    try DllCall("user32\SetWindowPos", "ptr", StatusCtl.Hwnd, "ptr", 0
        , "int", 0, "int", 0, "int", 0, "int", 0
        , "uint", 0x0001 | 0x0002 | 0x0010) ; NOSIZE|NOMOVE|NOACTIVATE
    try DllCall("user32\RedrawWindow", "ptr", StatusCtl.Hwnd, "ptr", 0, "ptr", 0
        , "uint", 0x0001 | 0x0004 | 0x0100) ; INVALIDATE|ERASE|UPDATENOW
    try DllCall("user32\UpdateWindow", "ptr", StatusCtl.Hwnd)
}

HideOverlayStatus(*) {
    global StatusCtl, OutputCtl
    if !(IsSet(StatusCtl) && StatusCtl)
        return
    try StatusCtl.Visible := false
    try StatusCtl.Move(-200, -200, 24, 24)
    if (IsSet(OutputCtl) && OutputCtl && OutputCtl.Hwnd)
        try DllCall("user32\RedrawWindow", "ptr", OutputCtl.Hwnd, "ptr", 0, "ptr", 0
            , "uint", 0x0001 | 0x0100) ; INVALIDATE|UPDATENOW
}

RenderCombined(preserveScroll := false) {
    global OutputCtl, __OcrText, __AudioText
    global TXT_COLOR, FONT_NAME, FONT_SIZE, FONT_BOLD

    scrollPos := 0
    if (preserveScroll) {
        scrollPos := Buffer(8, 0) ; POINT used by EM_GETSCROLLPOS/EM_SETSCROLLPOS
        try SendMessage(0x04DD, 0, scrollPos.Ptr, OutputCtl.Hwnd) ; EM_GETSCROLLPOS
    }

    combined := ""
    if (Trim(__OcrText) != "")
        combined := __OcrText
    if (Trim(__AudioText) != "") {
        if (combined != "")
            combined .= "`r`n"
        combined .= __AudioText
    }

    ; Parse ⟦i⟧...⟦/i⟧ (italic) and ⟦name⟧...⟦/name⟧ (speaker color) markers
    plainText := ""
    spans := ParseInlineMarkers(combined) ; fills global __LastParsedPlain and returns an Array of spans

    ; Set plain text first
plainText := __LastParsedPlain
; Put text in the control
SendMessage(0x000C, 0, StrPtr(plainText), OutputCtl.Hwnd) ; WM_SETTEXT

; Reset formatting on ALL existing text: Select-All then SCF_SELECTION
EM_SETSEL        := 0x00B1
EM_SETCHARFORMAT := 0x0444
SCF_SELECTION    := 0x0001
CFM_ITALIC       := 0x00000002
CFM_BOLD         := 0x00000001
CFM_COLOR        := 0x40000000
CFM_FACE         := 0x20000000
CFM_SIZE         := 0x80000000

; Select-all
SendMessage(EM_SETSEL, 0, -1, OutputCtl.Hwnd)

cf := Buffer(116, 0)               ; CHARFORMAT2W
NumPut("UInt", 116, cf, 0)                             ; cbSize
NumPut("UInt", CFM_COLOR|CFM_ITALIC|CFM_BOLD|CFM_FACE|CFM_SIZE, cf, 4) ; dwMask
NumPut("UInt", FONT_BOLD ? CFM_BOLD : 0, cf, 8)         ; dwEffects
NumPut("Int", Max(1, Integer(FONT_SIZE)) * 20, cf, 12) ; yHeight in twips
NumPut("UInt", HexToBGR(TXT_COLOR), cf, 20)            ; crTextColor
StrPut(SubStr(FONT_NAME, 1, 31), cf.Ptr + 26, 32, "UTF-16") ; szFaceName
SendMessage(EM_SETCHARFORMAT, SCF_SELECTION, cf.Ptr, OutputCtl.Hwnd)

; Collapse selection to start
SendMessage(EM_SETSEL, 0, 0, OutputCtl.Hwnd)

    ; Apply span styles (fix CRLF→CR index mismatch in RichEdit)
    AdjustPos(idx) {
        ; RichEdit counts CRLF as one position; our spans count '\r' + '\n'
        ; Subtract the number of LF characters before idx.
        local prefix := SubStr(plainText, 1, idx)
        local lfCnt  := StrLen(prefix) - StrLen(StrReplace(prefix, "`n", ""))
        return idx - lfCnt
    }

for _, s in spans {
    start := AdjustPos(s["startPos"])    ; 0-based (RichEdit-compatible)
    end   := AdjustPos(s["endPos"])      ; 0-based exclusive
    if (end < start)
        continue

    SendMessage(EM_SETSEL, start, end, OutputCtl.Hwnd)

    mask     := 0
    effects  := 0
    colorRef := 0

    if (s["isItalic"]) {
        mask    |= CFM_ITALIC
        effects |= 0x00000002      ; CFE_ITALIC
    }
    if (s["isNameSpan"]) {
        mask    |= CFM_COLOR
        colorRef := s["nameColorRef"]
    }

    cf2 := Buffer(116, 0)
    NumPut("UInt", 116, cf2, 0)                 ; cbSize
    NumPut("UInt", mask, cf2, 4)                ; dwMask
    NumPut("UInt", effects, cf2, 8)             ; dwEffects
    if (mask & CFM_COLOR)
        NumPut("UInt", colorRef, cf2, 20)       ; crTextColor
    SendMessage(EM_SETCHARFORMAT, SCF_SELECTION, cf2.Ptr, OutputCtl.Hwnd)
}

    ; Clear selection. Normal content updates start at the top; appearance-only
    ; updates restore the reader's previous scroll position.
    SendMessage(EM_SETSEL, 0, 0, OutputCtl.Hwnd)
    if (preserveScroll && IsObject(scrollPos))
        SendMessage(0x04DE, 0, scrollPos.Ptr, OutputCtl.Hwnd) ; EM_SETSCROLLPOS
    else
        SendMessage(0x00B7, 0, 0, OutputCtl.Hwnd) ; EM_SCROLLCARET
}

ScrollOutputToTop(*) {
    global OutputCtl
    if !(IsSet(OutputCtl) && OutputCtl && OutputCtl.Hwnd)
        return

    static EM_SETSEL := 0x00B1
    static EM_SCROLLCARET := 0x00B7
    static WM_VSCROLL := 0x0115
    static SB_TOP := 6

    SendMessage(EM_SETSEL, 0, 0, OutputCtl.Hwnd)
    SendMessage(EM_SCROLLCARET, 0, 0, OutputCtl.Hwnd)
    SendMessage(WM_VSCROLL, SB_TOP, 0, OutputCtl.Hwnd)
    QueueHideOutputCaret()
}

ScrollOutputToBottom(*) {
    global OutputCtl
    if !(IsSet(OutputCtl) && OutputCtl && OutputCtl.Hwnd)
        return

    static EM_SETSEL := 0x00B1
    static EM_SCROLLCARET := 0x00B7
    static WM_VSCROLL := 0x0115
    static SB_BOTTOM := 7

    SendMessage(EM_SETSEL, -1, -1, OutputCtl.Hwnd)
    SendMessage(EM_SCROLLCARET, 0, 0, OutputCtl.Hwnd)
    SendMessage(WM_VSCROLL, SB_BOTTOM, 0, OutputCtl.Hwnd)
    QueueHideOutputCaret()
    QueueFocusOverlaySink()
}

; --- NEW: inline marker parser for RichEdit styling ---
; Builds plain text and a list of spans with (startPos, endPos, isItalic, isNameSpan, nameColorRef)
ParseInlineMarkers(s) {
    global __LastParsedPlain
    global TXT_COLOR
    ; Name color priority: live override from WM_COPYDATA → env → fallback to TXT_COLOR
    global NAME_COLOR
    nameHex := ""
    if (IsSet(NAME_COLOR) && StrLen(Trim(NAME_COLOR)))
        nameHex := NAME_COLOR
    else {
        tmp := EnvGet("NAME_COLOR")
        if (tmp && StrLen(Trim(tmp)))
            nameHex := tmp
    }
    if (!nameHex || StrLen(Trim(nameHex)) = 0)
        nameHex := TXT_COLOR
    nameClr := HexToBGR(nameHex)

    ; helper: normalize any incoming text to CRLF *before* appending
    NormalizeNL(txt) {
        txt := StrReplace(txt, "`r`n", "`n")
        txt := StrReplace(txt, "`r", "`n")
        return StrReplace(txt, "`n", "`r`n")
    }

    out := ""
    spans := []
    pos := 1
    len := StrLen(s)
    while (pos <= len) {
        p1 := InStr(s, "⟦", false, pos)
        if (!p1) {
            out .= NormalizeNL(SubStr(s, pos))
            break
        }
        out .= NormalizeNL(SubStr(s, pos, p1 - pos))
        p2 := InStr(s, "⟧", false, p1 + 1)
        if (!p2) {
            out .= NormalizeNL(SubStr(s, p1))
            break
        }
        tag := SubStr(s, p1 + 1, p2 - p1 - 1) ; e.g., i, /i, name, /name
        if (tag = "i" || tag = "name") {
            close := "⟦/" . tag . "⟧"
            p3 := InStr(s, close, false, p2 + 1)
            if (!p3) {
                out .= NormalizeNL(SubStr(s, p1, p2 - p1 + 1))
                pos := p2 + 1
                continue
            }
            inner := NormalizeNL(SubStr(s, p2 + 1, p3 - (p2 + 1)))
            startPos := StrLen(out)        ; 0-based (before we append inner)
            out .= inner
            endPos := StrLen(out)          ; 0-based exclusive
            span := Map()
            span["startPos"] := startPos
            span["endPos"]   := endPos
            span["isItalic"] := (tag = "i")
            span["isNameSpan"] := (tag = "name")
            span["nameColorRef"] := nameClr
            spans.Push(span)
            pos := p3 + StrLen(close)
        } else {
            ; stray/unknown tag → keep literal
            out .= NormalizeNL(SubStr(s, p1, p2 - p1 + 1))
            pos := p2 + 1
        }
    }

    ; no post-loop normalization necessary—positions already match 'out'
    __LastParsedPlain := out
    return spans
}

HandleMouseWheel(wParam, lParam, msg, hwnd) {
    global Overlay, OutputCtl
    if OverlayControllerAdjustmentActive()
        return 0
    ; Only act if the wheel event hit the overlay window itself
    if (!IsSet(Overlay) || hwnd != Overlay.Hwnd)
        return
    ; Forward wheel input without focusing the RichEdit, which would show a caret.
    QueueHideOutputCaret()
    PostMessage(0x020A, wParam, lParam, OutputCtl.Hwnd)
}

; Remember the last real foreground window so we can jump back to it.
global __LastActiveHwnd := 0

ToggleTop(*) {
    global Overlay, __LastActiveHwnd
    hwnd := 0
    try hwnd := Overlay.Hwnd
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd, "int") {
        oldDHW := A_DetectHiddenWindows, oldTM := A_TitleMatchMode
        try {
            DetectHiddenWindows(true)
            SetTitleMatchMode(3)
            hwnd := WinExist("Explainer")
        } finally {
            DetectHiddenWindows(oldDHW)
            SetTitleMatchMode(oldTM)
        }
    }
    if !hwnd || !DllCall("user32\IsWindow", "ptr", hwnd, "int")
        return
    if !IsWindowTopmost(hwnd) {
        ; About to turn ON: remember who was active, but do not activate the overlay.
        ; Full-screen transitions can temporarily have no foreground window.
        ; Zero is valid here; never raise a modal AHK error from the hotkey.
        __LastActiveHwnd := DllCall("user32\GetForegroundWindow", "ptr")
        DllCall("SetWindowPos", "ptr", hwnd, "ptr", -1    ; HWND_TOPMOST
            , "int", 0, "int", 0, "int", 0, "int", 0
            , "uint", 0x0013)                              ; NOMOVE|NOSIZE|NOACTIVATE
    } else {
        ; turn OFF: drop NOTOPMOST, then shove to bottom of normal band
        DllCall("SetWindowPos", "ptr", hwnd, "ptr", -2     ; HWND_NOTOPMOST
            , "int", 0, "int", 0, "int", 0, "int", 0
            , "uint", 0x0013)
        DllCall("SetWindowPos", "ptr", hwnd, "ptr", 1      ; HWND_BOTTOM
            , "int", 0, "int", 0, "int", 0, "int", 0
            , "uint", 0x0013)
    }
}

ShowContextMenu(gui, ctrl, *) {
    global CtxMenu
    MouseGetPos &mx, &my
    CtxMenu.Show(mx, my)
}

ShowOverlayMenuFromHover(*) {
    global CtxMenu
    MouseGetPos &mx, &my
    CtxMenu.Show(mx, my)
}

CloseOverlayFromHover(*) {
    global Overlay, SCRIPT_PID
    HandleGuiClose(SCRIPT_PID, Overlay)
}

SetOverlayHoverControlsVisible(showControls) {
    global OverlayMoreCtl, OverlayCloseCtl, OverlayHoverControlsVisible, OutputCtl
    showControls := showControls ? true : false
    if (OverlayHoverControlsVisible = showControls)
        return

    OverlayHoverControlsVisible := showControls
    if showControls {
        LayoutOverlayTopRightControls()
        OverlayMoreCtl.Enabled := true
        OverlayCloseCtl.Enabled := true
        OverlayMoreCtl.Visible := true
        OverlayCloseCtl.Visible := true
        BringOverlayChromeToFront()
        for chromeControl in [OverlayMoreCtl, OverlayCloseCtl] {
            DllCall("user32\SendMessageW", "ptr", chromeControl.Hwnd
                , "uint", 0x00F4, "ptr", 0xB, "ptr", 1, "ptr") ; BM_SETSTYLE
            try DllCall("user32\RedrawWindow", "ptr", chromeControl.Hwnd, "ptr", 0, "ptr", 0
                , "uint", 0x0001 | 0x0004 | 0x0100) ; INVALIDATE|ERASE|UPDATENOW
            try DllCall("user32\UpdateWindow", "ptr", chromeControl.Hwnd)
        }
        ; The first owner-draw pass can be overwritten by the native show cycle.
        ; Repaint once after that cycle has settled; unlike a polling repaint,
        ; this keeps the glyph-only appearance without hover-border flicker.
        SetTimer(RepaintVisibleOverlayChrome, -40)
    } else {
        OverlayMoreCtl.Visible := false
        OverlayCloseCtl.Visible := false
        OverlayMoreCtl.Enabled := false
        OverlayCloseCtl.Enabled := false
        ; Moving hidden chrome off-canvas guarantees that it cannot leave an
        ; invisible hit target or interfere with RichEdit painting.
        OverlayMoreCtl.Move(-200, -200, 24, 24)
        OverlayCloseCtl.Move(-200, -200, 24, 24)
        LayoutOverlayTopRightControls()
        if (IsSet(OutputCtl) && OutputCtl && OutputCtl.Hwnd)
            try DllCall("user32\RedrawWindow", "ptr", OutputCtl.Hwnd, "ptr", 0, "ptr", 0
                , "uint", 0x0001 | 0x0004 | 0x0100) ; INVALIDATE|ERASE|UPDATENOW
    }
}

RepaintVisibleOverlayChrome(*) {
    global OverlayMoreCtl, OverlayCloseCtl, OverlayHoverControlsVisible
    if !OverlayHoverControlsVisible
        return

    BringOverlayChromeToFront()
    for chromeControl in [OverlayMoreCtl, OverlayCloseCtl] {
        DllCall("user32\SendMessageW", "ptr", chromeControl.Hwnd
            , "uint", 0x00F4, "ptr", 0xB, "ptr", 1, "ptr") ; BM_SETSTYLE
        DllCall("user32\RedrawWindow", "ptr", chromeControl.Hwnd, "ptr", 0, "ptr", 0
            , "uint", 0x0001 | 0x0004 | 0x0100) ; INVALIDATE|ERASE|UPDATENOW
        DllCall("user32\UpdateWindow", "ptr", chromeControl.Hwnd)
    }
}

UpdateOverlayHoverControls(*) {
    global Overlay, OverlayHoverControlsVisible, OverlayHoverLastInsideTick
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd)
        return

    pointerInside := false
    try {
        cursorPoint := Buffer(8, 0)
        if DllCall("user32\GetCursorPos", "ptr", cursorPoint.Ptr, "int") {
            pointerWindow := DllCall("user32\WindowFromPoint"
                , "int64", NumGet(cursorPoint, 0, "int64"), "ptr")
            pointerInside := pointerWindow = Overlay.Hwnd
                || DllCall("user32\IsChild", "ptr", Overlay.Hwnd, "ptr", pointerWindow, "int")
        }
    }

    if pointerInside {
        OverlayHoverLastInsideTick := A_TickCount
        SetOverlayHoverControlsVisible(true)
    } else if (OverlayHoverControlsVisible
        && A_TickCount - OverlayHoverLastInsideTick >= 300) {
        SetOverlayHoverControlsVisible(false)
    }
}

LayoutOverlayTopRightControls(clientW := 0, clientH := 0) {
    global Overlay, StatusCtl, OverlayMoreCtl, OverlayCloseCtl
    global OverlayHoverControlsVisible, OUTER_W, INNER_W
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd)
        return

    if (clientW <= 0 || clientH <= 0)
        Overlay.GetClientPos(, , &clientW, &clientH)

    controlW := 24
    controlH := 24
    gap := 2
    inset := Max(0, OUTER_W + INNER_W)
    topY := inset + 2
    rightX := Max(controlW, clientW - inset - 4)

    if (OverlayHoverControlsVisible
     && IsSet(OverlayMoreCtl) && OverlayMoreCtl
     && IsSet(OverlayCloseCtl) && OverlayCloseCtl) {
        closeX := Max(0, rightX - controlW)
        moreX := Max(0, closeX - controlW - gap)
        OverlayMoreCtl.Move(moreX, topY, controlW, controlH)
        OverlayCloseCtl.Move(closeX, topY, controlW, controlH)
        statusX := Max(0, moreX - controlW - gap)
    } else {
        statusX := Max(0, rightX - controlW)
    }

    if (IsSet(StatusCtl) && StatusCtl) {
        statusVisible := false
        try statusVisible := StatusCtl.Visible
        if statusVisible
            StatusCtl.Move(statusX, topY, controlW, controlH)
        else
            StatusCtl.Move(-200, -200, controlW, controlH)
    }
}

BringOverlayChromeToFront() {
    global StatusCtl, OverlayMoreCtl, OverlayCloseCtl
    static SWP_KEEP_GEOMETRY := 0x0001 | 0x0002 | 0x0010 ; NOSIZE|NOMOVE|NOACTIVATE

    if (IsSet(StatusCtl) && StatusCtl && StatusCtl.Visible)
        try DllCall("user32\SetWindowPos", "ptr", StatusCtl.Hwnd, "ptr", 0
            , "int", 0, "int", 0, "int", 0, "int", 0, "uint", SWP_KEEP_GEOMETRY)
    for chromeControl in [OverlayMoreCtl, OverlayCloseCtl] {
        if (IsSet(chromeControl) && chromeControl && chromeControl.Visible)
            try DllCall("user32\SetWindowPos", "ptr", chromeControl.Hwnd, "ptr", 0
                , "int", 0, "int", 0, "int", 0, "int", 0, "uint", SWP_KEEP_GEOMETRY)
    }
}

ResetWindow(*) {
    global Overlay
    Overlay.Show("NA x120 y120 w900 h500")
    SaveOverlayBounds()
    OnResize(Overlay)
}

; --- Helpers: smooth wheel / touchpad scroll for OutputCtl without visible scrollbar ---
ScrollOutputByWheelDelta(delta) {
    global OutputCtl
    if (!IsSet(OutputCtl) || !OutputCtl)
        return

    ; RichEdit may recreate its caret while processing EM_LINESCROLL. Suppress
    ; it on both sides of the scroll so mouse and controller wheel input cannot
    ; leave a blinking insertion point behind.
    QueueHideOutputCaret()

    static SPI_GETWHEELSCROLLLINES := 0x0068
    linesPerNotch := 3
    DllCall("user32\SystemParametersInfo", "uint", SPI_GETWHEELSCROLLLINES
        , "uint", 0, "uint*", &linesPerNotch, "uint", 0)

    static remainder := 0
    remainder += delta
    WHEEL_DELTA := 120
    notches := remainder // WHEEL_DELTA
    remainder -= notches * WHEEL_DELTA

    lines := -notches * linesPerNotch
    DllCall("user32\SendMessage", "ptr", OutputCtl.Hwnd
        , "uint", 0x00B6, "ptr", 0, "ptr", lines) ; EM_LINESCROLL
    QueueHideOutputCaret()
    QueueFocusOverlaySink()
}

WheelToEdit(wParam, lParam, msg, hwnd) {
    if OverlayControllerAdjustmentActive()
        return 0
    ; Mouse clicks are caught by ClickShield, so scroll the RichEdit manually.
    delta := (wParam >> 16) & 0xFFFF
    if (delta >= 0x8000)
        delta -= 0x10000

    ScrollOutputByWheelDelta(delta)
    return 0
}

ControllerWheelUp(*) {
    ScrollOutputByWheelDelta(120)
}

ControllerWheelDown(*) {
    ScrollOutputByWheelDelta(-120)
}

IsTopVisibleJrpgOverlay(overlayHwnd) {
    if (!overlayHwnd)
        return false
    try {
        if !DllCall("user32\IsWindowVisible", "ptr", overlayHwnd, "int")
            return false
    } catch {
        return false
    }

    for candidateHwnd in WinGetList() {
        try {
            title := WinGetTitle("ahk_id " candidateHwnd)
            if (title != "Translator" && title != "Explainer")
                continue
            if !DllCall("user32\IsWindowVisible", "ptr", candidateHwnd, "int")
                continue
            return candidateHwnd = overlayHwnd
        }
    }
    return false
}

OverlayShouldReceiveGlobalWheel(*) {
    global Overlay
    if OverlayControllerAdjustmentActive()
        return false
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd)
        return false
    if !IsTopVisibleJrpgOverlay(Overlay.Hwnd)
        return false

    ; Controller mappers such as JoyToKey emit an injected wheel event, which
    ; does not reset AutoHotkey's physical-input idle timer. This lets the top
    ; overlay receive controller scrolling even when LaunchBox left the real
    ; pointer in the middle of the screen. A physical mouse-wheel event resets
    ; that timer and still goes to the window under the pointer (or the overlay's
    ; local wheel handler), so ordinary mouse use keeps its previous behavior.
    return IsMouseParkedInScreenCorner() || IsLikelyMappedWheelInput()
}

IsLikelyMappedWheelInput(minimumPhysicalIdleMs := 25) {
    try return A_TimeIdlePhysical >= minimumPhysicalIdleMs
    catch
        return false
}

OverlayControllerAdjustmentActive() {
    flagPath := A_Temp "\JRPG_Overlay\controller_adjust.active"
    if !FileExist(flagPath)
        return false
    ownerPid := 0
    try ownerPid := Integer(Trim(FileRead(flagPath, "UTF-8")))
    if (ownerPid && ProcessExist(ownerPid))
        return true
    try FileDelete(flagPath)
    return false
}

OverlayControlPanelWorkflowForeground() {
    foregroundHwnd := DllCall("user32\GetForegroundWindow", "ptr")
    if !foregroundHwnd
        return false

    ; The settings window and its owned dialogs live in another process, so
    ; the overlay cannot consult the control-panel Gui object directly. Resolve
    ; its exact top-level HWND first, then follow the foreground owner chain.
    panelHwnd := 0
    oldDetectHidden := A_DetectHiddenWindows
    oldTitleMode := A_TitleMatchMode
    try {
        DetectHiddenWindows true
        SetTitleMatchMode 3
        panelHwnd := WinExist("JRPG Translator")
    } finally {
        SetTitleMatchMode oldTitleMode
        DetectHiddenWindows oldDetectHidden
    }

    candidateHwnd := foregroundHwnd
    Loop 16 {
        if (panelHwnd && candidateHwnd = panelHwnd)
            return true
        title := ""
        try title := WinGetTitle("ahk_id " candidateHwnd)
        if (title = "JRPG Translator" || InStr(title, "JRPG Translator - ") = 1)
            return true
        candidateHwnd := DllCall("user32\GetWindow", "ptr", candidateHwnd, "uint", 4, "ptr") ; GW_OWNER
        if !candidateHwnd
            break
    }
    return false
}

OverlayConfiguredHotkeyDispatch(callback, suppressInControlPanel := false, *) {
    if OverlayControllerAdjustmentActive()
        return
    if (suppressInControlPanel && OverlayControlPanelWorkflowForeground())
        return
    callback.Call()
}

IsMouseParkedInScreenCorner(edgeTolerance := 12) {
    CoordMode "Mouse", "Screen"
    MouseGetPos &mouseX, &mouseY

    try monitorCount := MonitorGetCount()
    catch
        return false

    Loop monitorCount {
        try MonitorGet(A_Index, &left, &top, &right, &bottom)
        catch
            continue

        nearHorizontalEdge := (Abs(mouseX - left) <= edgeTolerance
            || Abs(mouseX - (right - 1)) <= edgeTolerance)
        nearVerticalEdge := (Abs(mouseY - top) <= edgeTolerance
            || Abs(mouseY - (bottom - 1)) <= edgeTolerance)
        if (nearHorizontalEdge && nearVerticalEdge)
            return true
    }
    return false
}

RegisterOverlayWheelHotkeys() {
    global Overlay
    if !(IsSet(Overlay) && Overlay && Overlay.Hwnd)
        return

    HotIf(OverlayShouldReceiveGlobalWheel)
    try Hotkey("WheelUp", ControllerWheelUp, "On")
    try Hotkey("WheelDown", ControllerWheelDown, "On")
    HotIf()
}

; === OnResize layout ===
OnResize(guiObj, minmax := "", w := 0, h := 0) {
    global OUTER_W, INNER_W, BOX_PAD
    global RectOuter, RectInner, RectPanel, OutputCtl, ClickShield
    global BOX_BG, hBrushEdit, RESIZE_LOCK
    global __OcrText, __AudioText

    ; default the flag if first-time
    if !IsSet(RESIZE_LOCK)
        RESIZE_LOCK := false

    if (w=0 || h=0)
        guiObj.GetClientPos(, , &w, &h)
    if (w <= 0 || h <= 0)
        return

    RectOuter.Move(0, 0, w, h)
    ix := OUTER_W, iy := OUTER_W
    iw := Max(w - OUTER_W*2, 1), ih := Max(h - OUTER_W*2, 1)
    RectInner.Move(ix, iy, iw, ih)
    px := OUTER_W + INNER_W, py := OUTER_W + INNER_W
    pw := Max(w - 2*(OUTER_W + INNER_W), 1), ph := Max(h - 2*(OUTER_W + INNER_W), 1)
    RectPanel.Move(px, py, pw, ph)

    tx := px + BOX_PAD
    ty := py + BOX_PAD
    tw := Max(pw - BOX_PAD*2, 60)
    th := Max(ph - BOX_PAD*2, 60)
    OutputCtl.Move(tx, ty, tw, th)
    if (IsSet(ClickShield) && ClickShield) {
        ClickShield.Move(tx, ty, tw, th)
        DllCall("user32\SetWindowPos", "ptr", ClickShield.Hwnd, "ptr", 0
            , "int", 0, "int", 0, "int", 0, "int", 0
            , "uint", 0x0001 | 0x0002 | 0x0010) ; NOSIZE|NOMOVE|NOACTIVATE
    }
    LayoutOverlayTopRightControls(w, h)
    BringOverlayChromeToFront()

    if (!RESIZE_LOCK) {
        try {
            if (!hBrushEdit)
                hBrushEdit := MakeBrush(BOX_BG)
            SetRichEditBg(OutputCtl, BOX_BG)
            DllCall("User32\RedrawWindow", "ptr", OutputCtl.Hwnd, "ptr", 0, "ptr", 0
                , "uint", 0x0001 | 0x0004 | 0x0100)
        }
        Dbg("OnResize repaint: BG=" BOX_BG " rect=(" tx "," ty "," tw "," th ")")
    } else {
        Dbg("OnResize suppressed during live drag: rect=(" tx "," ty "," tw "," th ")")
    }

    ; Moving/resizing RichEdit can recreate a caret after its child layout pass.
    QueueHideOutputCaret()
    QueueFocusOverlaySink()

    if (Trim(__AudioText) != "" && Trim(__OcrText) = "")
        SetTimer(ScrollOutputToBottom, -1)
}

GetLatestPng(dir) {
    newestFile := "", newestTime := ""
    Loop Files dir "\*.png" {
        t := A_LoopFileTimeModified
        if (StrCompare(t, newestTime) > 0)
            newestTime := t, newestFile := A_LoopFileFullPath
    }
    return newestFile
}
GetFileSize(path) {
    if !FileExist(path)
        return -1
    f := FileOpen(path, "r")
    if !IsObject(f)
        return -1
    size := f.Length, f.Close()
    return size
}
WaitForNewPngStable(dir, baselinePath, timeoutMs := 10000, settleMs := 250) {
    start := A_TickCount
    loop {
        f := GetLatestPng(dir)
        if (f && f != baselinePath) {
            s1 := GetFileSize(f)
            Sleep(settleMs)
            s2 := GetFileSize(f)
            if (s1 > 0 && s1 = s2)
                return f
        }
        if (A_TickCount - start > timeoutMs)
            return ""
        Sleep(100)
    }
}
SendShareXRegionHotkey() {
    global sharexRegionHotkey
    SendInput("{Ctrl up}{Alt up}{Shift up}")
    Sleep(15)
    if (sharexRegionHotkey = "^!F1")
        SendInput("{Ctrl down}{Alt down}{F1}{Alt up}{Ctrl up}")
    else
        Send(sharexRegionHotkey)
    Sleep(25)
}

appendLatestShot(*) {
    global ShotBuf, captureDir
    cd := ResolvePath(captureDir)
    if !DirExist(cd) {
        showText("(Config error) captureDir not found:`n" cd)
        return
    }
    ToolTip("Capturing (Ctrl+Alt+F1)…")
    SetTimer(() => ToolTip(""), -700)
    baseline := GetLatestPng(cd)
    SendShareXRegionHotkey()
    f := WaitForNewPngStable(cd, baseline, 10000, 250)
    if (!f) {
        f := GetLatestPng(captureDir)
        if (!f) {
            ToolTip("No PNG found in: " captureDir)
            SetTimer(() => ToolTip(""), -1200)
            return
        }
        ToolTip("(No fresh file) Using latest: " f)
        SetTimer(() => ToolTip(""), -1500)
    } else {
        ToolTip("Captured: " f)
        SetTimer(() => ToolTip(""), -900)
    }
    if (ShotBuf.Length && ShotBuf[ShotBuf.Length] = f) {
        ToolTip("Skipped duplicate shot.")
        SetTimer(() => ToolTip(""), -900)
        return
    }
    ShotBuf.Push(f)
    RegisterScreenshotForStartupCleanup(f)
    ToolTip("Buffered shots: " ShotBuf.Length)
    SetTimer(() => ToolTip(""), -700)
}

redefineRegion(*) {
    ; Open tiny picker: Region or Window (same behavior as Control Panel button)
    ; Default to region if Shift is held
    if GetKeyState("Shift", "P")
        StartPickRegion()
    else
        StartPickWindow()
}

; A worker lives for the lifetime of the translator overlay. Its process
; handle is independent of __TranslationPid, which only tracks an active job.
TranslationWorkerEnabled() {
    global ControlIni
    return IniRead(ControlIni, "cfg", "persistentTranslationWorker", 1) = "1"
}

PrewarmTranslationWorker() {
    global __TranslationWorker, __EXPLAIN_MODE, __TranslationRequestId, ControlIni, pythonExe, translatorPy
    Critical("On")
    if (__EXPLAIN_MODE || __TranslationRequestId != "" || IsObject(__TranslationWorker) || !TranslationWorkerEnabled())
        return
    provider := StrLower(Trim(IniRead(ControlIni, "cfg", "imgProvider", "openai")))
    if OverlayApiKeyConfigured(provider)
        try StartTranslationWorker(ResolvePath(pythonExe), ResolvePath(translatorPy), provider)
}

StartTranslationWorker(px, tp, provider) {
    global __TranslationWorker, ControlIni
    if IsObject(__TranslationWorker)
        return
    SplitPath(tp,, &scripts)
    helper := scripts "\translation_worker.py"
    if (!FileExist(helper) || !FileExist(tp) || !FileExist(px) || !RegExMatch(provider, "^(openai|gemini)$"))
        throw Error("Translation worker unavailable")
    EnvSet("SETTINGS_DIR", RegExReplace(ControlIni, "\\[^\\]+$"))
    EnvSet("JRPG_MODEL_TIMEOUT_SECONDS", "75")

    ; The child reads only from the inherited pipe. Keep the write end and
    ; the job handle private, so even a forced overlay exit ends the worker.
    is64 := A_PtrSize = 8
    sa := Buffer(is64 ? 24 : 12, 0)
    NumPut("UInt", sa.Size, sa)
    NumPut("Int", 1, sa, is64 ? 16 : 8)
    rd := wr := proc := childThread := job := sink := 0
    try {
        if !DllCall("CreatePipe", "Ptr*", &rd, "Ptr*", &wr, "Ptr", sa, "UInt", 65536)
            throw OSError()
        if !DllCall("SetHandleInformation", "Ptr", wr, "UInt", 1, "UInt", 0)
            throw OSError()
        sink := DllCall("CreateFileW", "Str", "NUL", "UInt", 0x40000000, "UInt", 3, "Ptr", sa,
            "UInt", 3, "UInt", 0, "Ptr", 0, "Ptr")
        if (sink = -1)
            throw OSError()
        job := DllCall("CreateJobObjectW", "Ptr", 0, "Ptr", 0, "Ptr")
        limits := Buffer(is64 ? 144 : 112, 0)
        NumPut("UInt", 0x2000, limits, 16) ; JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if (!job || !DllCall("SetInformationJobObject", "Ptr", job, "Int", 9, "Ptr", limits, "UInt", limits.Size))
            throw OSError()

        si := Buffer(is64 ? 104 : 68, 0), pi := Buffer(is64 ? 24 : 16, 0)
        NumPut("UInt", si.Size, si)
        NumPut("UInt", 0x100, si, is64 ? 60 : 44) ; STARTF_USESTDHANDLES
        NumPut("Ptr", rd, "Ptr", sink, "Ptr", sink, si, is64 ? 80 : 56)
        cmd := Format('"{}" -B "{}" {}', px, helper, provider)
        ; CREATE_NO_WINDOW | CREATE_SUSPENDED. Assign ownership before running any code.
        if !DllCall("CreateProcessW", "Str", px, "Str", cmd, "Ptr", 0, "Ptr", 0, "Int", 1,
            "UInt", 0x08000004, "Ptr", 0, "Str", A_ScriptDir, "Ptr", si, "Ptr", pi)
            throw OSError()
        proc := NumGet(pi, 0, "Ptr"), childThread := NumGet(pi, A_PtrSize, "Ptr")
        if !DllCall("AssignProcessToJobObject", "Ptr", job, "Ptr", proc)
            throw OSError()
        if (DllCall("ResumeThread", "Ptr", childThread, "UInt") = 0xFFFFFFFF)
            throw OSError()
        __TranslationWorker := {pipe: wr, process: proc, job: job, pid: NumGet(pi, 2 * A_PtrSize, "UInt")}
        wr := proc := job := 0
    } finally {
        if proc
            DllCall("TerminateProcess", "Ptr", proc, "UInt", 1)
        for handle in [rd, wr, sink, childThread, proc, job]
            if (handle && handle != -1)
                DllCall("CloseHandle", "Ptr", handle)
    }
}

StopTranslationWorker(force := false) {
    global __TranslationWorker
    if !IsObject(__TranslationWorker)
        return
    worker := __TranslationWorker
    __TranslationWorker := 0
    DllCall("CloseHandle", "Ptr", worker.pipe)
    if !force
        DllCall("WaitForSingleObject", "Ptr", worker.process, "UInt", 200)
    DllCall("CloseHandle", "Ptr", worker.job)
    DllCall("WaitForSingleObject", "Ptr", worker.process, "UInt", 1000)
    DllCall("CloseHandle", "Ptr", worker.process)
}

TranslationJsonString(value) {
    value := StrReplace(value, '\', '\\')
    value := StrReplace(value, '"', '\"')
    value := StrReplace(StrReplace(value, Chr(13), '\r'), Chr(10), '\n')
    return '"' StrReplace(value, Chr(9), '\t') '"'
}

TranslationWorkerPayload(files) {
    ; Keep this list aligned with FIELDS in translation_worker.py. Never
    ; serialize API keys or image contents into the dispatch message.
    static fields := ["JRPG_REQUEST_ID", "JRPG_CAPTURE_MS", "JRPG_CAPTURE_SOURCE", "SETTINGS_DIR",
        "PROVIDER", "MODEL_NAME", "GEMINI_MODEL_NAME", "JRPG_MODEL_TIMEOUT_SECONDS",
        "PROMPT_PROFILE", "PROMPT_FILE", "POSTPROC_MODE", "SHOT_ITALICIZE_GUESSED",
        "SHOT_GUESS_DELIM", "SHOT_COLOR_SPEAKER", "JP2EN_GLOSSARY_PATH",
        "EN2EN_GLOSSARY_PATH", "USE_TERMINOLOGY_OVERRIDES"]
    ; On Windows perf_counter() uses the same system-wide clock as QPC.
    DllCall("QueryPerformanceFrequency", "Int64*", &freq := 0)
    DllCall("QueryPerformanceCounter", "Int64*", &ticks := 0)
    line := '{"started":' Format("{:.9f}", ticks / freq) ',"env":{'
    for itemIndex, key in fields
        line .= (itemIndex > 1 ? "," : "") '"' key '":' TranslationJsonString(EnvGet(key))
    line .= '},"images":['
    for itemIndex, captureFile in files
        line .= (itemIndex > 1 ? "," : "") TranslationJsonString(captureFile)
    return line "]}" Chr(10)
}

TryTranslationWorker(px, tp, provider, files, &pid) {
    global __TranslationWorker
    try {
        if !TranslationWorkerEnabled() {
            StopTranslationWorker()
            return false
        }
        if (IsObject(__TranslationWorker) && DllCall("WaitForSingleObject",
            "Ptr", __TranslationWorker.process, "UInt", 0) != 258)
            StopTranslationWorker(true)
        line := TranslationWorkerPayload(files)
        size := StrPut(line, "UTF-8") - 1
        ; One job at a time. Never block the UI writing more than the pipe
        ; can hold. Very large capture lists use the original launch path.
        if (size > 65536)
            return false
        data := Buffer(size + 1)
        StrPut(line, data, "UTF-8")
        StartTranslationWorker(px, tp, provider)
        worker := __TranslationWorker
    } catch {
        return false
    }
    ; Only a complete, newline-terminated message can trigger a model call.
    ; Never fall back after dispatch if the result is in doubt.
    ok := DllCall("WriteFile", "Ptr", worker.pipe, "Ptr", data, "UInt", size, "UInt*", &sent := 0, "Ptr", 0)
    if (!ok || sent != size) {
        StopTranslationWorker(true)
        if !sent
            return false
        throw Error("Translation worker disconnected during dispatch.")
    }
    pid := worker.pid
    return true
}

flushTranslate(files := unset, captureMs := "", source := "buffer") {
    static launching := false
    if launching
        return false
    launching := true
    try return FlushTranslateCore(files?, captureMs, source)
    finally launching := false
}

FlushTranslateCore(files := unset, captureMs := "", source := "buffer") {
    global __CapPickBusy
    if __CapPickBusy
        return false
    global ShotBuf, pythonExe, translatorPy, ControlIni
    global __TranslationPid, __TranslationRequestId, __TranslationStartedAt, __TranslationExitedAt
    local fileList, n

    px := ResolvePath(pythonExe)
    tp := ResolvePath(translatorPy)

    if IsSet(files)
        fileList := files
    else
        fileList := ShotBuf.Clone()

    n := fileList.Length
    if (n = 0) {
        ToolTip("Buffer empty.")
        SetTimer(() => ToolTip(""), -1200)
        return false
    }

    ; Keep an exact-path ledger for cleanup on the next application start.
    ; Register before the model request so slow responses cannot race deletion.
    for screenshotPath in fileList
        RegisterScreenshotForStartupCleanup(screenshotPath)

    if !FileExist(tp) {
        showText("(Config error) translatorPy not found:`n" tp)
        return false
    }
    if !FileExist(px) {
        showText("(Config error) python.exe not found:`n" px)
        return false
    }

    provider := StrLower(Trim(IniRead(ControlIni, "cfg", "imgProvider", "openai")))
    if !OverlayApiKeyConfigured(provider) {
        showText(OverlayMissingApiKeyText(provider))
        Dbg("Translation blocked: " provider " API key is missing")
        return false
    }

    if (__TranslationRequestId != "") {
        showText("A translation request is already in progress.`n`nPlease wait for it to finish before starting another one.")
        return false
    }

    ToolTip()
    ShowOverlayStatus()
	; === Re-read Control Panel settings just-in-time and export to env ===
    ; Read the same keys the Control Panel writes into control.ini.
    imgModel := IniRead(ControlIni, "cfg", "imgModel", "gpt-4o")
    geminiImgModel := IniRead(ControlIni, "cfg", "geminiImgModel", "gemini-2.5-flash")
    promptProfile := IniRead(ControlIni, "cfg", "promptProfile", "default")
    ; Back-compat: first try imgPostproc, then legacy 'post'.
    imgPostproc := IniRead(ControlIni, "cfg", "imgPostproc", IniRead(ControlIni, "cfg", "post", "tt"))

    EnvSet("PROVIDER", provider)
    if (provider = "gemini") {
        m := geminiImgModel
        if (SubStr(m, 1, 7) != "models/")
            m := "models/" . m
        EnvSet("GEMINI_MODEL_NAME", m)
    } else {
        EnvSet("MODEL_NAME", imgModel)
    }

; --- Guessed-subject highlighting from Control Panel (instant effect) ---
hlGuess := IniRead(ControlIni, "cfg", "highlightGuessed", 1)
EnvSet("SHOT_ITALICIZE_GUESSED", (hlGuess ? "1" : "0"))
EnvSet("SHOT_GUESS_DELIM", Chr(0x60))  ; use backtick as the delimiter

; --- Speaker-name colorization (JP+EN; Python strips 「…」 and wraps ⟦name⟧ when ON) ---
colorSpeaker := IniRead(ControlIni, "cfg", "colorSpeaker", 1)
EnvSet("SHOT_COLOR_SPEAKER", (colorSpeaker ? "1" : "0"))

; Prompt + post-processing
EnvSet("PROMPT_PROFILE", promptProfile)
EnvSet("PROMPT_FILE", "")
    EnvSet("POSTPROC_MODE", imgPostproc)
    EnvSet("PYTHONIOENCODING", "utf-8")
    EnvSet("JRPG_MODEL_TIMEOUT_SECONDS", "75")

; --- Pass glossary paths (profile-aware) & policy ---
ExportGlossaryEnv()
; --- end glossary envs ---


; === end just-in-time settings ===

    args := ""
    for f in fileList
        args .= Format(' "{}"', f)

    __TranslationRequestId := A_NowUTC "-" A_TickCount
    __TranslationStartedAt := A_TickCount
    __TranslationExitedAt := 0
    EnvSet("JRPG_REQUEST_ID", __TranslationRequestId)
    EnvSet("JRPG_CAPTURE_MS", captureMs)
    EnvSet("JRPG_CAPTURE_SOURCE", source)
    EnvSet("SETTINGS_DIR", RegExReplace(ControlIni, "\\[^\\]+$"))
    cmd := Format('"{}" "{}"{}', px, tp, args)
    try {
        if !TryTranslationWorker(px, tp, provider, fileList, &__TranslationPid)
            Run(cmd, A_ScriptDir, "Hide", &__TranslationPid)
    } catch as ex {
        requestId := __TranslationRequestId
        __TranslationPid := 0
        __TranslationRequestId := ""
        WriteTranslationTerminalResult(
            "Translation could not start.`n`nCould not send this request to the translator.`n`nDetails: " ex.Message,
            requestId
        )
        return false
    }
    RemoveAcceptedCaptures(fileList)
    return true
}

RemoveAcceptedCaptures(acceptedFiles) {
    global ShotBuf
    ; Remove only submitted occurrences; keep captures appended during launch.
    for acceptedPath in acceptedFiles {
        for index, queuedPath in ShotBuf {
            if (queuedPath = acceptedPath) {
                ShotBuf.RemoveAt(index)
                break
            }
        }
    }
}

oneshotTranslate(*) {
    global __CapPickBusy
    captureStart := A_TickCount
    if __CapPickBusy
        return false
    global captureDir
    InitGDIPlus()
    if (!__GDI_Ready) {
        showText("GDI+ not available.")
        return
    }

    ToolTip()
    ShowOverlayStatus()

    local f := ""
    local captureFailure := ""
    ok := CaptureOnceToFile(&f, &captureFailure)
    if (!ok || f = "") {
        ShowCaptureFailure(captureFailure)
        return
    }
    ; silent mode: no notification needed, but keep a short toast for sanity
    ; ToolTip("Captured: " f), SetTimer(() => ToolTip(""), -600)

    flushTranslate([f], A_TickCount - captureStart, "normal")
}

;------------------------------------------------------------------------------
; screenshot_translation: send ALL buffered screenshots in one LLM request
;------------------------------------------------------------------------------
FlushBufferedScreenshots(*) {
    global ShotBuf

    ; Nothing queued?
    if !(IsSet(ShotBuf)) || (ShotBuf.Length = 0) {
        ToolTip("No buffered screenshots.")
        SetTimer(() => ToolTip(""), -1200)
        return
    }

    ; Retain the queue until process launch explicitly accepts this snapshot.
    files := ShotBuf.Clone()    ; AHK v2 Array.Clone()

    try {
        ; Your pipeline already accepts an array (oneshot uses: flushTranslate([f]))
        accepted := flushTranslate(files)
        ToolTip(accepted ? "Sent " files.Length " screenshot(s)."
            : "Not sent. Buffered screenshots kept for retry.")
        SetTimer(() => ToolTip(""), -1200)
    } catch as ex {
        ; The queue is unchanged on failure; don't overwrite newer captures.
        ToolTip("Flush failed: " ex.Message)
        SetTimer(() => ToolTip(""), -1600)
    }
}

;------------------------------------------------------------------------------
; take_screenshot: native capture only (no translation)
; - saves a PNG via CaptureOnceToFile(&f)
; - adds it to ShotBuf so you can batch with flushTranslation later
;------------------------------------------------------------------------------
TakeScreenshotOnly(*) {
    global __CapPickBusy
    if __CapPickBusy
        return false
    global ShotBuf

    local f := ""
    local captureFailure := ""
    ok := CaptureOnceToFile(&f, &captureFailure)
    if (!ok || f = "") {
        ShowCaptureFailure(captureFailure)
        return
    }

    ; De-dup consecutive identical file
    if (ShotBuf.Length && ShotBuf[ShotBuf.Length] = f) {
        ToolTip("Skipped duplicate shot.")
        SetTimer(() => ToolTip(""), -900)
        return
    }

    ShotBuf.Push(f)
    ToolTip("Buffered shots: " ShotBuf.Length)
    SetTimer(() => ToolTip(""), -700)
}

; ---------- Dynamic hotkeys (load from INI and allow live reload) ----------
global __HK_REG := Map()
global __CMD_TOGGLE_EXPL := A_Temp "\JRPG_Overlay\cmd.toggle_explainer"

UnregisterAllHotkeys() {
    global __HK_REG
    ; __HK_REG maps hk => callback object. Turn each one OFF explicitly.
    for hk, cb in __HK_REG {
        try Hotkey(hk, cb, "Off")
    }
    __HK_REG := Map()
}

RegisterAllHotkeys() {
    global __HK_REG, ControlIni, __EXPLAIN_MODE
    UnregisterAllHotkeys()

    ; Read configured hotkeys (same section Control Panel writes)
    m := Map()
    if (!__EXPLAIN_MODE) {
        m["append_to_buffer"]   := IniRead(ControlIni, "hotkeys", "append_to_buffer",   "^1")
        m["flush_translation"]  := IniRead(ControlIni, "hotkeys", "flush_translation",  "^2")
        m["redefine_region"]    := IniRead(ControlIni, "hotkeys", "redefine_region",    "^3")
    	
        ; Prefer new key name; fall back to legacy entry if it exists
        tmpHk := IniRead(ControlIni, "hotkeys", "screenshot_translate", "")
        if (tmpHk = "")
            tmpHk := IniRead(ControlIni, "hotkeys", "oneshot_translate", "")
        m["oneshot_translate"]  := tmpHk
        m["translate_selected_area"] := IniRead(ControlIni, "hotkeys", "translate_selected_area", "")
        m["recapture_region"]   := IniRead(ControlIni, "hotkeys", "recapture_region", "")
        m["take_screenshot"]    := IniRead(ControlIni, "hotkeys", "take_screenshot", "")
        m["screenshot_translation"] := IniRead(ControlIni, "hotkeys", "screenshot_translation", "")
    }
    
	; Show/Hide rows replace legacy ^0 (translator) / ^+0 (explainer)
    if (__EXPLAIN_MODE) {
         m["hide_show_explainer"] := IniRead(ControlIni, "hotkeys", "hide_show_explainer", "^+0")
     } else {
         m["hide_show_translator"] := IniRead(ControlIni, "hotkeys", "hide_show_translator", "^0")
     }
 
     ; Topmost is now configurable separately (no default here to avoid collision)
     m["toggle_top"]         := IniRead(ControlIni, "hotkeys", "toggle_top", "")
     m["toggle_audio"]       := IniRead(ControlIni, "hotkeys", "toggle_audio", "")
	
    ; Map action -> function
    fun := Map()
    fun["append_to_buffer"]  := appendLatestShot
    fun["flush_translation"] := flushTranslate
    fun["redefine_region"]   := redefineRegion
    fun["oneshot_translate"] := oneshotTranslate
    fun["translate_selected_area"] := (*) => StartPickTranslateRegion()
    fun["toggle_top"]        := ToggleTop
    fun["toggle_audio"]      := ToggleAudioListening
	fun["recapture_region"]  := StartPickRegion
	fun["take_screenshot"]   := TakeScreenshotOnly
	fun["screenshot_translation"] := FlushBufferedScreenshots

    ; Bind Show/Hide rows to the EXACT same function as legacy ^0/^+0
    if (__EXPLAIN_MODE) {
        fun["hide_show_explainer"] := ToggleTop
    } else {
        fun["hide_show_translator"] := ToggleTop
}


    for action, hk in m {
    hk := Trim(hk)
    if (hk = "" || !fun.Has(action))
        continue

    ; --- Optional hardening: ensure no stale binding remains for this key
    if __HK_REG.Has(hk) {
        try Hotkey(hk, __HK_REG[hk], "Off")
        __HK_REG.Delete(hk)
    }
    ; ---

    try {
        ; Screenshot + Translate is a gameplay action. If JoyToKey mirrors a
        ; controller shoulder as its keyboard hotkey while the control panel is
        ; active, let the panel use that shoulder for tab navigation only.
        suppressInControlPanel := action = "oneshot_translate" || action = "translate_selected_area"
        cb := OverlayConfiguredHotkeyDispatch.Bind(fun[action], suppressInControlPanel)
        Hotkey(hk, cb, "On")             ; bind (explicitly ON in v2)
        __HK_REG[hk] := cb               ; store callback object for proper unbind
    } catch as e {
        Dbg("Failed to bind hotkey " hk " for " action ": " e.Message)
    }
}
}

; --- command/flag files (top-level init) ---
global OVERLAY_TEMP_DIR := A_Temp "\JRPG_Overlay"
if !DirExist(OVERLAY_TEMP_DIR)
    DirCreate(OVERLAY_TEMP_DIR)

global __HK_FLAG := OVERLAY_TEMP_DIR "\hotkeys.reload"
global __CMD_TOGGLE_EXPL := OVERLAY_TEMP_DIR "\cmd.toggle_explainer"
global __CMD_TOGGLE_TRANSLATOR := OVERLAY_TEMP_DIR "\cmd.toggle_translator"
global __CMD_RECAPTURE_REGION := OVERLAY_TEMP_DIR "\cmd.recapture_region"
global __CMD_TRANSLATE_SELECTED_AREA := OVERLAY_TEMP_DIR "\cmd.translate_selected_area"
global __CMD_ONESHOT_TRANSLATE := OVERLAY_TEMP_DIR "\cmd.oneshot_translate"
global __CMD_TAKE_SCREENSHOT := OVERLAY_TEMP_DIR "\cmd.take_screenshot"
global __CMD_SCREENSHOT_TRANSLATION := OVERLAY_TEMP_DIR "\cmd.screenshot_translation"
global __CMD_EXPLAIN_START := OVERLAY_TEMP_DIR "\cmd.explain_start"
global __CMD_SHOW_TRANSLATOR_MESSAGE := OVERLAY_TEMP_DIR "\cmd.show_translator_message"
global __CMD_SHOW_EXPLAINER_MESSAGE := OVERLAY_TEMP_DIR "\cmd.show_explainer_message"
global __TRANSLATOR_MESSAGE_FILE := OVERLAY_TEMP_DIR "\message.translator.txt"
global __EXPLAINER_MESSAGE_FILE := OVERLAY_TEMP_DIR "\message.explainer.txt"
; ------------------------------------------

CheckHotkeyReload() {
    global __HK_FLAG
    if FileExist(__HK_FLAG) {
        try FileDelete(__HK_FLAG)
        RegisterAllHotkeys()
        ToolTip("🔁 Hotkeys reloaded"), SetTimer(() => ToolTip(""), -700)
    }
}

CheckCmdSignals() {
    global __CMD_TOGGLE_EXPL, __CMD_TOGGLE_TRANSLATOR, __CMD_RECAPTURE_REGION
    global __CMD_ONESHOT_TRANSLATE, __CMD_TAKE_SCREENSHOT, __CMD_SCREENSHOT_TRANSLATION
    global __CMD_EXPLAIN_START, __CMD_SHOW_TRANSLATOR_MESSAGE, __CMD_SHOW_EXPLAINER_MESSAGE
    global __TRANSLATOR_MESSAGE_FILE, __EXPLAINER_MESSAGE_FILE
    global __CMD_TRANSLATE_SELECTED_AREA
    global __EXPLAIN_MODE
    ; Only Explainer reacts to this command
    if (__EXPLAIN_MODE && FileExist(__CMD_TOGGLE_EXPL)) {
        try FileDelete(__CMD_TOGGLE_EXPL)
        try ToggleTop()   ; do the safe, internal toggle
    }
    if (__EXPLAIN_MODE && FileExist(__CMD_EXPLAIN_START)) {
        try FileDelete(__CMD_EXPLAIN_START)
        try ShowOverlayStatus()
    }
    if (__EXPLAIN_MODE && FileExist(__CMD_SHOW_EXPLAINER_MESSAGE)) {
        try FileDelete(__CMD_SHOW_EXPLAINER_MESSAGE)
        try if FileExist(__EXPLAINER_MESSAGE_FILE)
            showText(FileRead(__EXPLAINER_MESSAGE_FILE, "UTF-8"))
    }
    ; Only Translator reacts to screenshot commands
    if (__EXPLAIN_MODE)
        return
    if FileExist(__CMD_TOGGLE_TRANSLATOR) {
        try FileDelete(__CMD_TOGGLE_TRANSLATOR)
        try ToggleTop()
    }
    if FileExist(__CMD_SHOW_TRANSLATOR_MESSAGE) {
        try FileDelete(__CMD_SHOW_TRANSLATOR_MESSAGE)
        try if FileExist(__TRANSLATOR_MESSAGE_FILE)
            showText(FileRead(__TRANSLATOR_MESSAGE_FILE, "UTF-8"))
    }
    if FileExist(__CMD_RECAPTURE_REGION) {
        try FileDelete(__CMD_RECAPTURE_REGION)
        try StartPickRegion()
    }
    if FileExist(__CMD_TRANSLATE_SELECTED_AREA) {
        try FileDelete(__CMD_TRANSLATE_SELECTED_AREA)
        StartPickTranslateRegion()
    }
    if FileExist(__CMD_ONESHOT_TRANSLATE) {
        try FileDelete(__CMD_ONESHOT_TRANSLATE)
        try oneshotTranslate()
    }
    if FileExist(__CMD_TAKE_SCREENSHOT) {
        try FileDelete(__CMD_TAKE_SCREENSHOT)
        try TakeScreenshotOnly()
    }
    if FileExist(__CMD_SCREENSHOT_TRANSLATION) {
        try FileDelete(__CMD_SCREENSHOT_TRANSLATION)
        try FlushBufferedScreenshots()
    }
}

WriteTranslationTerminalResult(message, requestId) {
    global OcrTxt, OcrDoneTxt
    SplitPath(OcrDoneTxt,, &statusDir)
    for pair in [[OcrTxt, message], [statusDir "\translation.status", requestId "`n" message], [OcrDoneTxt, requestId]] {
        path := pair[1], text := pair[2], tmp := path ".tmp"
        try {
            if FileExist(tmp)
                FileDelete(tmp)
            FileAppend(text, tmp, "UTF-8")
            FileMove(tmp, path, true)
        } catch {
            try {
                if FileExist(path)
                    FileDelete(path)
                FileAppend(text, path, "UTF-8")
            }
        }
    }
}

CheckTranslationProcess(*) {
    global __TranslationWorker, __TranslationPid, __TranslationRequestId, __TranslationStartedAt
    global __TranslationExitedAt, __TranslationTimeoutMs, OcrDoneTxt
    if (__TranslationRequestId = "")
        return

    doneRaw := ""
    try if FileExist(OcrDoneTxt)
        doneRaw := Trim(FileRead(OcrDoneTxt, "UTF-8"))
    if (doneRaw = __TranslationRequestId)
        return ; PollOcrFile releases the request after reading its matching text.

    usingWorker := IsObject(__TranslationWorker) && __TranslationPid = __TranslationWorker.pid
    elapsed := A_TickCount - __TranslationStartedAt
    if (elapsed >= __TranslationTimeoutMs) {
        requestId := __TranslationRequestId
        if usingWorker
            StopTranslationWorker(true)
        else if (__TranslationPid && ProcessExist(__TranslationPid))
            try ProcessClose(__TranslationPid)
        __TranslationPid := 0
        __TranslationRequestId := ""
        __TranslationStartedAt := 0
        __TranslationExitedAt := 0
        WriteTranslationTerminalResult(
            "Translation timed out.`n`nThe selected model did not finish within two minutes. Please try again, check the internet connection, or select another model.",
            requestId
        )
        return
    }

    exited := usingWorker ? DllCall("WaitForSingleObject", "Ptr", __TranslationWorker.process, "UInt", 0) != 258
        : (__TranslationPid && !ProcessExist(__TranslationPid))
    if exited {
        if !__TranslationExitedAt
            __TranslationExitedAt := A_TickCount
        if ((A_TickCount - __TranslationExitedAt) >= 1500) {
            if usingWorker
                StopTranslationWorker(true)
            requestId := __TranslationRequestId
            __TranslationPid := 0
            __TranslationRequestId := ""
            __TranslationStartedAt := 0
            __TranslationExitedAt := 0
            WriteTranslationTerminalResult(
                "Translation failed.`n`nThe model process ended without returning a result. Please try again. If this repeats, check the selected provider, model, API key, and internet connection.",
                requestId
            )
        }
    } else {
        __TranslationExitedAt := 0
    }
}

; ---------- end dynamic hotkeys ----------

; ================ HOTKEYS ======================
; use dynamic registration (from INI)
RegisterAllHotkeys()
; poll for live-reload flag dropped by Control Panel
SetTimer(CheckHotkeyReload, 250)

^w::ExitApp()
^+o::ResetWindow()

ToggleAudioListening(){
    global OverlayDir, PauseFlag
    if !DirExist(OverlayDir)
        DirCreate(OverlayDir)
    if FileExist(PauseFlag) {
        FileDelete(PauseFlag)
        ToolTip("🎙 Listening: ON"), SetTimer(() => ToolTip(""), -900)
    } else {
        FileAppend("", PauseFlag, "UTF-8")
        ClearAudioFile()
        ToolTip("⏸ Listening: OFF"), SetTimer(() => ToolTip(""), -900)
    }
}

TryReadOverlayFile(path, &text, allowMissing := false) {
    text := ""
    try {
        text := FileRead(path, "UTF-8")
        return true
    } catch OSError as err {
        ; A completion marker may not exist yet. Sharing/access errors are not
        ; completion, nor are they an intentionally empty translation.
        return allowMissing && (err.Number = 2 || err.Number = 3)
    } catch {
        return false
    }
}

PollExplainerFile(){
    global ExplainerTxt, ExplainerDoneTxt, __LastExplainRaw, __LastExplainDoneRaw, __OcrText, __AudioText
    if !TryReadOverlayFile(ExplainerTxt, &raw)
        return
    if !TryReadOverlayFile(ExplainerDoneTxt, &doneRaw, true)
        return
    contentChanged := (raw != __LastExplainRaw)
    completionChanged := (doneRaw != "" && doneRaw != __LastExplainDoneRaw)
    if (!contentChanged && !completionChanged)
        return
    __LastExplainRaw := raw
    if (doneRaw != "")
        __LastExplainDoneRaw := doneRaw

    if (!contentChanged) {
        HideOverlayStatus()
        return
    }

    ; normalize newlines to CRLF (what the Edit control expects)
    norm := StrReplace(raw, "`r`n", "`n")
    norm := StrReplace(norm, "`r", "`n")
    norm := StrReplace(norm, "`n", "`r`n")
    newText := Trim(norm)

    if (newText != "") {
        __OcrText := newText     ; explainer text goes in the "OCR" slot
        __AudioText := ""        ; keep audio area empty in explain mode
    } else {
        __OcrText := ""
    }
    HideOverlayStatus()
    RenderCombined()
    ScrollOutputToTop()
}

PollOcrFile() {
    global OcrTxt, OcrDoneTxt, __LastOcrRaw, __LastOcrDoneRaw, __OcrText, __AudioText
    global __TranslationRequestId, __TranslationPid, __TranslationStartedAt, __TranslationExitedAt
    if !TryReadOverlayFile(OcrTxt, &raw)
        return
    if !TryReadOverlayFile(OcrDoneTxt, &doneRaw, true)
        return

    if (__TranslationRequestId != "" && Trim(doneRaw) != __TranslationRequestId)
        return

    contentChanged := (raw != __LastOcrRaw)
    completionChanged := (doneRaw != "" && doneRaw != __LastOcrDoneRaw)
    if (!contentChanged && !completionChanged)
        return

    __LastOcrRaw := raw
    if (doneRaw != "")
        __LastOcrDoneRaw := doneRaw
    if (__TranslationRequestId != "" && Trim(doneRaw) = __TranslationRequestId) {
        __TranslationPid := 0
        __TranslationRequestId := ""
        __TranslationStartedAt := 0
        __TranslationExitedAt := 0
    }

    ; A completed request may legitimately return the same translation again.
    ; In that case, keep the existing rendered text but finish the busy state.
    if (!contentChanged) {
        HideOverlayStatus()
        ScrollOutputToTop()
        return
    }

    norm := StrReplace(raw, "`r`n", "`n")
    norm := StrReplace(norm, "`r", "`n")
    norm := StrReplace(norm, "`n", "`r`n")
    
    __OcrText := Trim(norm)
    __AudioText := "" ; Clear any old audio text
    HideOverlayStatus()
    RenderCombined()
    ScrollOutputToTop()
}

; Poll %TEMP%\JRPG_Overlay\audio.txt (normal translator mode)
PollAudioSubtitle(){
    global AudioTxt, __LastAudioRaw, __AudioText, __OcrText
    if !TryReadOverlayFile(AudioTxt, &raw)
        return
    if (raw = __LastAudioRaw)
        return
    __LastAudioRaw := raw

    ; normalize to CRLF for the Edit control
    norm := StrReplace(raw, "`r`n", "`n")
    norm := StrReplace(norm, "`r", "`n")
    norm := StrReplace(norm, "`n", "`r`n")

    __AudioText := Trim(norm)
    __OcrText := "" ; new audio clears old screenshot text
    RenderCombined()
    ScrollOutputToBottom()
}

; ======== Context menu ========
CtxCopyText(*) {
    global OutputCtl
    try A_Clipboard := OutputCtl.Text
    QueueHideOutputCaret()
    QueueFocusOverlaySink()
}
CtxClear(*) {
    global __OcrText, __AudioText
    __OcrText := ""
    __AudioText := ""
    RenderCombined()
}

; ====================== Cleanup ======================
OnExit(Cleanup)
Cleanup(*) {
    global hBrushEdit, __CapPickBusy
    StopTranslationWorker()
    if __CapPickBusy
        try CapPickEndSession("canceled")
    StopOutputCaretSuppression()
    SaveOverlayBounds()
    UnloadOverlayPrivateFonts()
    if (hBrushEdit)
        DllCall("gdi32\DeleteObject", "ptr", hBrushEdit)
}
