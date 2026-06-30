; ==============================================================
;  SUPPLIER RESEARCH — Google URL Collector  [AutoHotkey v2]
; ==============================================================
;
;  Ctrl+Shift+D  →  Bắt đầu (load companies & tìm kiếm)
;  Ctrl+Shift+N  →  Next company (lưu company này → qua tiếp)
;  Ctrl+Shift+U  →  Lưu URL thủ công (fallback)
;  Ctrl+Shift+P  →  Pause / Resume
;  Ctrl+Shift+Q  →  Quit & lưu progress
;
;  Output : E:\supplier_urls.csv
;  Columns: Line Code ; Company Name ; URL 1 ; URL 2 ; URL 3
;
;  CÁCH DÙNG:
;  1. Double-click .ahk để chạy
;  2. Ctrl+Shift+D → load CSV, xác nhận, mở Google Maps
;  3. Duyệt kết quả — script tự detect URL mỗi 3 giây (khi Chrome active)
;     Không detect được → bấm Ctrl+Shift+U khi đang ở trang muốn lưu
;  4. Xong company này → Ctrl+Shift+N để lưu và qua tiếp
;  5. Lặp đến hết → CSV tự hoàn thiện
; ==============================================================

#Requires AutoHotkey v2.0
#SingleInstance Force
SetWorkingDir "E:\"

; ── CONFIG ────────────────────────────────────────────────────
global CFG := {
    dir    : "",
    csv    : "E:\supplier_urls.csv",
    maxUrl : 3,
    sample : 3000,    ; auto-detect URL mỗi N ms
    remind : 35,      ; nhắc sau N giây (không tự qua)
    codes  : ["1621","2392","2393","2395","2399","2511"]
}
CFG.dir := "E:\Company Name csv\"   ; folder chứa *_names.csv

; ── STATE ─────────────────────────────────────────────────────
global G := {
    cos   : [],       ; tất cả companies [{code, name}]
    idx   : 0,        ; company đang làm (1-based)
    urls  : [],       ; URLs đã thu thập company hiện tại
    seen  : Map(),    ; dedup set
    run   : false,
    pause : false,
    t0    : 0         ; tick khi bắt đầu company hiện tại
}

; ── HOTKEYS ───────────────────────────────────────────────────
^+d::H_Start()
^+n::H_Next()
^+u::H_SaveURL()
^+p::H_Pause()
^+q::H_Quit()

; ==============================================================
;  H_Start — Ctrl+Shift+D
; ==============================================================
H_Start() {
    global G, CFG

    if G.run {
        MsgBox "Phase 1 đang chạy.`nBấm Ctrl+Shift+Q để dừng trước.", "Đang chạy"
        return
    }

    ; ── Load tất cả CSV ───────────────────────────────────────
    G.cos := []

    ; Scan trực tiếp folder — không hardcode tên file
    loop Files CFG.dir . "*.csv" {
        fn   := A_LoopFileName               ; vd: 1621_names.csv
        fp   := A_LoopFileFullPath
        ; Chỉ lấy file có dạng XXXX_names.csv
        if !RegExMatch(fn, "^(\d+)_names\.csv$", &m)
            continue
        code := m[1]                          ; "1621", "2392", ...
        try {
            raw := FileRead(fp, "UTF-8")
        } catch as e {
            MsgBox "Không đọc được file:`n" . fp . "`n`nLỗi: " . e.Message, "Lỗi đọc file"
            continue
        }
        if SubStr(raw, 1, 1) = Chr(0xFEFF)
            raw := SubStr(raw, 2)
        Loop Parse raw, "`n", "`r" {
            if A_Index = 1
                continue
            nm := Trim(A_LoopField)
            if nm = ""
                continue
            G.cos.Push({code: code, name: nm})
        }
    }

    if G.cos.Length = 0 {
        ; Debug: liệt kê tất cả files trong folder để kiểm tra
        allFiles := ""
        loop Files CFG.dir . "*.*" {
            allFiles .= A_LoopFileName . "`n"
        }
        if allFiles = ""
            allFiles := "(không có file nào)"
        MsgBox "Không tìm thấy *_names.csv trong:`n" . CFG.dir
             . "`n`nCác file hiện có:`n" . allFiles, "Debug — Lỗi"
        return
    }

    total := G.cos.Length

    ; ── Tạo CSV mới (UTF-8 + BOM cho WPS Office) ─────────────
    try FileDelete(CFG.csv)
    fh := FileOpen(CFG.csv, "w", "UTF-8")
    fh.Write("Line Code;Company Name;URL 1;URL 2;URL 3`n")
    fh.Close()

    G.run := true
    G.idx := 0

    MsgBox "Đã load " . total . " companies.`n`nBấm OK để bắt đầu tìm kiếm...", "Sẵn sàng"
    DoSearch()
}

; ==============================================================
;  DoSearch — mở Google Maps cho company tiếp theo
; ==============================================================
DoSearch() {
    global G, CFG

    if !G.run
        return

    G.idx++

    if G.idx > G.cos.Length {
        SetTimer T_Sample, 0
        SetTimer T_UI, 0
        G.run := false
        ToolTip
        total := G.cos.Length
        MsgBox "Đã xong " . total . " companies!`n`nCSV lưu tại:`n" . CFG.csv, "Hoàn thành!"
        return
    }

    ; Reset state cho company mới
    G.urls := []
    G.seen := Map()
    G.t0   := A_TickCount

    co := G.cos[G.idx]
    Run "https://www.google.com/maps/search/" . URIEnc(co.name)
    Sleep 800

    SetTimer T_Sample, CFG.sample
    SetTimer T_UI, 500
    DrawUI()
}

; ==============================================================
;  H_Next — Ctrl+Shift+N
; ==============================================================
H_Next() {
    global G, CFG

    if !G.run {
        ToolTip "Phase 1 chưa chạy — bấm Ctrl+Shift+D để bắt đầu."
        Sleep 2500
        ToolTip
        return
    }

    ; Lưu company hiện tại vào CSV ngay
    if G.idx >= 1 && G.idx <= G.cos.Length {
        co := G.cos[G.idx]
        WriteRow(co.code, co.name, G.urls)
    }

    SetTimer T_Sample, 0
    SetTimer T_UI, 0
    DoSearch()
}

; ==============================================================
;  H_SaveURL — Ctrl+Shift+U  (lưu URL thủ công)
; ==============================================================
H_SaveURL() {
    global G

    if !G.run
        return
    url := GetURL_CtrlL()
    if AddURL(url)
        DrawUI()
}

; ==============================================================
;  H_Pause — Ctrl+Shift+P
; ==============================================================
H_Pause() {
    global G, CFG

    if !G.run
        return

    G.pause := !G.pause

    if G.pause {
        SetTimer T_Sample, 0
        SetTimer T_UI, 0
        ToolTip "⏸  PAUSED — Bấm Ctrl+Shift+P để tiếp tục"
    } else {
        SetTimer T_Sample, CFG.sample
        SetTimer T_UI, 500
        DrawUI()
    }
}

; ==============================================================
;  H_Quit — Ctrl+Shift+Q
; ==============================================================
H_Quit() {
    global G, CFG

    if !G.run {
        ToolTip
        return
    }

    if MsgBox("Lưu company hiện tại và dừng lại?", "Dừng?", "YesNo") = "No"
        return

    if G.idx >= 1 && G.idx <= G.cos.Length {
        co := G.cos[G.idx]
        WriteRow(co.code, co.name, G.urls)
    }

    SetTimer T_Sample, 0
    SetTimer T_UI, 0
    G.run := false
    ToolTip
    MsgBox "Đã lưu " . G.idx . " companies.`nCSV: " . CFG.csv
         . "`n`nChạy lại script để tiếp tục từ đầu.", "Đã dừng"
}

; ==============================================================
;  TIMERS  (functions, không phải labels)
; ==============================================================

; Auto-detect URL mỗi CFG.sample ms
T_Sample() {
    global G
    if !G.run || G.pause
        return
    url := GetURL_CtrlGet()
    if AddURL(url)
        DrawUI()
}

; Cập nhật UI mỗi 500ms
T_UI() {
    global G
    if G.run && !G.pause
        DrawUI()
}

; ==============================================================
;  URL DETECTION
; ==============================================================

; Không intrusive — đọc Omnibox control trực tiếp
GetURL_CtrlGet() {
    if !WinActive("ahk_exe chrome.exe")
        return ""
    try {
        url := ControlGetText("Chrome_OmniboxView1", "A")
        return Trim(url)
    } catch {
        return ""
    }
}

; Intrusive nhưng đáng tin — Ctrl+L → copy → Esc
GetURL_CtrlL() {
    if !WinActive("ahk_exe chrome.exe") {
        ToolTip "Cần chuyển sang cửa sổ Chrome trước!"
        Sleep 1500
        ToolTip
        return ""
    }
    savedClip  := ClipboardAll()   ; lưu clipboard cũ
    A_Clipboard := ""
    SendInput "^l"                  ; focus address bar & select URL
    Sleep 150
    SendInput "^c"                  ; copy URL
    ClipWait 1
    url        := Trim(A_Clipboard)
    SendInput "{Escape}"            ; bỏ focus address bar
    Sleep 80
    A_Clipboard := savedClip        ; khôi phục clipboard
    return url
}

; Thêm URL vào danh sách nếu hợp lệ & chưa có
AddURL(url) {
    global G, CFG

    if url = ""
        return false
    if InStr(url, "google.com") && !InStr(url, "google.com/maps")
        return false
    if InStr(url, "about:")
        return false
    if InStr(url, "chrome://")
        return false
    if InStr(url, "chrome-extension://")
        return false
    if G.seen.Has(url)
        return false
    if G.urls.Length >= CFG.maxUrl
        return false

    G.urls.Push(url)
    G.seen[url] := 1
    return true
}

; ==============================================================
;  CSV WRITER  (ghi từng row ngay khi bấm Next — crash-safe)
; ==============================================================
WriteRow(code, name, urls) {
    global CFG
    u1  := urls.Length >= 1 ? urls[1] : ""
    u2  := urls.Length >= 2 ? urls[2] : ""
    u3  := urls.Length >= 3 ? urls[3] : ""
    row := CSVq(code) . ";" . CSVq(name) . ";" . u1 . ";" . u2 . ";" . u3 . "`n"
    fh  := FileOpen(CFG.csv, "a", "UTF-8")
    fh.Write(row)
    fh.Close()
}

CSVq(s) {
    if InStr(s, ";") || InStr(s, '"') || InStr(s, "`n")
        return '"' . StrReplace(s, '"', '""') . '"'
    return s
}

; ==============================================================
;  UI OVERLAY (ToolTip)
; ==============================================================
DrawUI() {
    global G, CFG

    if !G.run {
        ToolTip
        return
    }

    co      := G.cos[G.idx]
    total   := G.cos.Length
    elapsed := Round((A_TickCount - G.t0) / 1000)
    remain  := CFG.remind - elapsed

    tline := remain > 0
        ? "⏱ " . remain . "s"
        : "⏰ Hết giờ khuyến nghị — bấm Ctrl+Shift+N khi sẵn sàng"

    ulines := ""
    for i, u in G.urls {
        sh     := StrLen(u) > 68 ? SubStr(u, 1, 65) . "..." : u
        ulines .= "`n  [" . i . "]  " . sh
    }
    if G.urls.Length = 0
        ulines := "`n  (chưa có — đang auto-detect mỗi 3s)"

    ln  := "══ SUPPLIER RESEARCH ══════════════════════════════"
    ln .= "`n  [" . G.idx . " / " . total . "]   " . co.code . "   |   " . tline
    ln .= "`n  " . co.name
    ln .= "`n── URLs: " . G.urls.Length . " / " . CFG.maxUrl . " ─────────────────────────────"
    ln .= ulines
    ln .= "`n────────────────────────────────────────────────────"
    ln .= "`n  Ctrl+Shift+N → Next      Ctrl+Shift+U → Lưu URL ngay"
    ln .= "`n  Ctrl+Shift+P → Pause     Ctrl+Shift+Q → Quit"
    ToolTip ln
}

; ==============================================================
;  URI ENCODE (hỗ trợ tiếng Việt UTF-8)
; ==============================================================
URIEnc(str) {
    buf := Buffer(StrPut(str, "UTF-8"))
    StrPut(str, buf, "UTF-8")
    out := ""
    loop buf.Size {
        b := NumGet(buf, A_Index - 1, "UChar")
        if !b
            break
        if (b >= 48 && b <= 57) || (b >= 65 && b <= 90) || (b >= 97 && b <= 122)
            || b = 45 || b = 95 || b = 46 || b = 126
            out .= Chr(b)
        else
            out .= "%" . Format("{:02X}", b)
    }
    return out
}
