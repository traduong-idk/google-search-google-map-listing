; ==============================================================
;  google_map.ahk  –  AHK v2
;  Google Maps Panel Scraper  v2
;
;  HOTKEYS
;  U  →  Bắt đầu (load kalo_names.csv & tìm kiếm)
;  B  →  Scrape panel đang mở → lưu → tự sang công ty tiếp
;  N  →  Skip công ty này → sang tiếp  (ghi dòng trống)
;  S  →  Lưu URL Maps từ address bar → sang tiếp
;  P  →  Pause / Resume  (silent)
;  Q  →  Quit & lưu progress  (silent)
;
;  Input  : E:\kalo_names.csv
;  Output : E:\maps-after.csv
;  Columns: Company Name ; Address ; Website ; Phone ; URL1 ; URL2 ; URL3
;
;  OUTPUT LOGIC
;  B  có website  → Address + Website + Phone  (URL1-3 trống)
;  B  không web   → Address + Phone + URL1/2/3 = 3 kết quả web từ panel
;  S              → URL1 = Maps URL hiện tại   (Address/Website/Phone trống)
;  N              → tất cả trống  (đánh dấu đã xử lý, bỏ qua)
;
;  NOTE: B/N/S chỉ hoạt động khi Chrome là cửa sổ active.
;        P và Q hoạt động toàn hệ thống.
; ==============================================================

#Requires AutoHotkey v2.0
#SingleInstance Force
SetWorkingDir "E:\"

; ── CONFIG ──────────────────────────────────────────────────────
global CFG := {
    input    : "E:\kalo_names.csv",
    output   : "E:\maps-after.csv",
    progress : "E:\gmap_progress.txt"
}

; ── STATE ───────────────────────────────────────────────────────
global G := {
    cos   : [],       ; [{name: "..."}]  danh sách công ty
    idx   : 1,        ; công ty hiện tại (1-based)
    run   : false,
    pause : false
}

; ── HOTKEYS ─────────────────────────────────────────────────────
U:: H_Start()
P:: H_Pause()
Q:: H_Quit()

#HotIf WinActive("ahk_exe chrome.exe")
B:: H_Scrape()
N:: H_Next()
S:: H_SaveMapsURL()
#HotIf

; ==============================================================
;  H_Start — U
;  Load CSV, kiểm tra progress, tìm kiếm công ty đầu tiên
; ==============================================================
H_Start() {
    global G, CFG

    if G.run {
        MsgBox "Script đang chạy!`nBấm Q để dừng trước.", "Đang chạy", 48
        return
    }

    ; Load danh sách công ty từ CSV
    G.cos := LoadCSV(CFG.input)
    if G.cos.Length = 0 {
        MsgBox "Không đọc được dữ liệu từ:`n" . CFG.input, "Lỗi", 16
        return
    }

    total := G.cos.Length

    ; Kiểm tra progress từ lần chạy trước
    startIdx := 1
    if FileExist(CFG.progress) {
        try {
            n := Integer(Trim(FileRead(CFG.progress, "UTF-8")))
            if n >= 1 && n <= total
                startIdx := n
        }
    }

    ; Tạo CSV với header nếu bắt đầu mới (hoặc file bị mất)
    if startIdx = 1 || !FileExist(CFG.output) {
        try FileDelete(CFG.output)
        fh := FileOpen(CFG.output, "w", "UTF-8")
        fh.Write("Company Name;Address;Website;Phone;URL1;URL2;URL3`n")
        fh.Close()
    }

    G.idx   := startIdx
    G.run   := true
    G.pause := false

    MsgBox "Đã load " . total . " công ty.`nBắt đầu từ #" . startIdx . ".`n`nBấm OK để tìm kiếm...",
           "Sẵn sàng", 64
    DoSearch()
}

; ==============================================================
;  H_Scrape — B
;  Scrape panel đang mở → lưu CSV → sang công ty tiếp
; ==============================================================
H_Scrape() {
    global G, CFG

    if !G.run || G.pause
        return

    co := G.cos[G.idx]
    ShowStatus("⏳ Đang scrape: " . co.name)

    json := ScrapePanel()

    ; Kiểm tra lỗi
    if json = "" || SubStr(json, 1, 5) = "ERROR" {
        ShowStatus("❌ Scrape thất bại — B thử lại  /  S dùng Maps URL  /  N bỏ qua`n" . json, 3500)
        return
    }

    ; Parse JSON thủ công (không cần thư viện ngoài)
    address := JGet(json, "address")
    website := JGet(json, "website")
    phone   := JGet(json, "phone")
    url1    := JGetArr(json, "web_urls", 0)
    url2    := JGetArr(json, "web_urls", 1)
    url3    := JGetArr(json, "web_urls", 2)

    ; Hiển thị preview ngắn
    preview := ""
    if address != "" preview .= "`n📍 " . SubStr(address, 1, 65)
    if website != "" preview .= "`n🌐 " . SubStr(website, 1, 65)
    if phone   != "" preview .= "`n📞 " . phone
    if url1    != "" preview .= "`n🔗 " . SubStr(url1,    1, 65)

    ShowStatus("✅ Đã scrape: " . co.name . preview, 1500)

    WriteRow(co.name, address, website, phone, url1, url2, url3)
    Sleep 900
    AdvanceAndSearch(false)  ; keyboard navigation — Chrome ở neutral state sau ScrapePanel
}

; ==============================================================
;  H_Next — N
;  Bỏ qua công ty hiện tại, ghi dòng trống, sang tiếp
; ==============================================================
H_Next() {
    global G, CFG

    if !G.run || G.pause
        return

    co := G.cos[G.idx]
    WriteRow(co.name, "", "", "", "", "", "")
    ShowStatus("⏭ Skip: " . co.name, 700)
    Sleep 400
    AdvanceAndSearch(true)   ; dùng DevTools navigation — immune với Maps keyboard focus
}

; ==============================================================
;  H_SaveMapsURL — S
;  Lưu URL từ address bar của Chrome (Maps URL công ty đang mở)
;  → ghi vào cột URL1 → sang tiếp
; ==============================================================
H_SaveMapsURL() {
    global G, CFG

    if !G.run || G.pause
        return

    co  := G.cos[G.idx]
    url := GetChromeURL()

    if url = "" {
        ShowStatus("❌ Không lấy được URL từ Chrome", 2000)
        return
    }

    WriteRow(co.name, "", "", "", url, "", "")
    ShowStatus("🔖 Đã lưu Maps URL: " . co.name . "`n" . SubStr(url, 1, 80), 1200)
    Sleep 700
    AdvanceAndSearch(true)   ; dùng DevTools navigation — immune với Maps keyboard focus
}

; ==============================================================
;  H_Pause — P  (silent)
;  Toggle pause — khi paused thì B/N/S không hoạt động
; ==============================================================
H_Pause() {
    global G

    G.pause := !G.pause

    if G.pause {
        ToolTip "⏸ PAUSED  (P để tiếp tục)"
    } else {
        ; Vẽ lại trạng thái công ty hiện tại khi resume
        ToolTip
        if G.run && G.idx >= 1 && G.idx <= G.cos.Length {
            co := G.cos[G.idx]
            ShowStatus("[" . G.idx . "/" . G.cos.Length . "]  " . co.name
                     . "`nB = Scrape    S = Maps URL    N = Skip", 0)
        }
    }
}

; ==============================================================
;  H_Quit — Q  (silent)
;  Lưu progress và thoát, không hiện dialog
; ==============================================================
H_Quit() {
    global G, CFG

    if G.run
        SaveProgress(G.idx)

    G.run := false
    ToolTip
    ExitApp
}

; ==============================================================
;  DoSearch — điều hướng Chrome đến trang tìm kiếm Maps
;
;  useDevTools = false (mặc định, dùng cho B và U):
;    keyboard navigation — hoạt động khi Chrome ở neutral state
;    (sau ScrapePanel hoặc khi mới mở Chrome)
;
;  useDevTools = true (dùng cho N và S):
;    navigate qua DevTools JS (window.location.href) —
;    immune với Maps keyboard focus, cùng cơ chế khiến B luôn mượt
; ==============================================================
DoSearch(useDevTools := false) {
    global G

    if !G.run || G.pause || G.idx < 1 || G.idx > G.cos.Length
        return

    co  := G.cos[G.idx]
    url := "https://www.google.com/maps/search/" . URIEnc(co.name)

    ShowStatus("[" . G.idx . "/" . G.cos.Length . "]  " . co.name
             . "`nB = Scrape    S = Maps URL    N = Skip", 0)

    if WinExist("ahk_exe chrome.exe") {
        WinActivate "ahk_exe chrome.exe"
        if !WinWaitActive("ahk_exe chrome.exe", , 2) {
            ShowStatus("❌ Không thể focus Chrome", 2000)
            return
        }

        if useDevTools {
            ; ── Điều hướng qua DevTools JS ──────────────────────────────
            ; Maps keyboard focus không ảnh hưởng được DevTools console.
            ; Đây là lý do B (ScrapePanel mở/đóng DevTools) luôn hoạt động.
            ; LƯU Ý: Ctrl+Shift+J là toggle — DevTools cần đang ĐÓNG khi N/S được bấm.
            ;         Trong workflow bình thường luôn đúng (ScrapePanel đóng DevTools sau B).
            navJs := "window.location.href='" . url . "'"

            savedClip   := ClipboardAll()   ; lưu clipboard
            A_Clipboard := navJs             ; đặt JS vào clipboard trước
            ClipWait 1

            SendInput "^+j"             ; mở DevTools Console
            Sleep 1000
            SendInput "{Escape}"        ; xóa nội dung console cũ nếu có
            Sleep 100
            SendInput "^a"              ; chọn tất cả
            Sleep 50
            SendInput "^v"              ; paste JS navigation
            Sleep 200
            SendInput "{Enter}"         ; thực thi → Chrome bắt đầu navigate
            Sleep 500
            SendInput "^+j"             ; đóng DevTools
            Sleep 400

            A_Clipboard := savedClip    ; khôi phục clipboard

        } else {
            ; ── Điều hướng qua keyboard ─────────────────────────────────
            ; Dùng khi Chrome đã ở neutral state (sau ScrapePanel hoặc startup).
            Sleep 80
            SendInput "^l"              ; focus omnibox
            Sleep 250
            savedClip   := ClipboardAll()
            A_Clipboard := url
            ClipWait 1
            SendInput "^a"              ; chọn hết URL cũ trong omnibox
            Sleep 60
            SendInput "^v"              ; paste URL mới
            Sleep 150
            SendInput "{Enter}"
            Sleep 80
            A_Clipboard := savedClip
        }
    } else {
        Run 'chrome.exe "' . url . '"'
    }
    Sleep 2500                          ; đợi Maps load
}

; ==============================================================
;  AdvanceAndSearch — tăng chỉ số, lưu progress, tìm tiếp
; ==============================================================
AdvanceAndSearch(useDevTools := false) {
    global G, CFG

    G.idx++
    SaveProgress(G.idx)

    if G.idx > G.cos.Length {
        try FileDelete(CFG.progress)
        G.run := false
        ToolTip
        MsgBox "🎉 Hoàn thành tất cả " . G.cos.Length . " công ty!`n`nFile: " . CFG.output,
               "Done", 64
        return
    }

    Sleep 300
    DoSearch(useDevTools)
}

; ==============================================================
;  ScrapePanel — chạy JavaScript qua DevTools Console
;
;  Cơ chế:
;  1. Ctrl+Shift+J  → mở DevTools Console
;  2. Dán JS → Enter để chạy
;  3. JS gọi copy(JSON.stringify(result)) → ghi kết quả vào clipboard
;  4. AHK đọc clipboard → parse JSON
;  5. Ctrl+Shift+J  → đóng DevTools
;
;  LƯU Ý: Ctrl+Shift+J là toggle. Nếu DevTools đang mở và đang ở tab
;          Console thì lần đầu sẽ đóng, lần 2 mở lại. Trong trường hợp
;          đó DevTools sẽ còn mở sau khi B chạy xong — nhấn B lần nữa
;          để scrape lại (lần sau sẽ hoạt động đúng). Hoặc đóng DevTools
;          thủ công trước khi nhấn B.
; ==============================================================
ScrapePanel() {
    ; ── Xây dựng JavaScript ─────────────────────────────────────────
    ; Dùng single quotes cho tất cả string trong JS → an toàn trong AHK "..." string.
    ; Không cần escape gì thêm.
    js := ""
    js .= "(function(){"
    js .= "try{"
    js .= "var r={address:'',website:'',phone:'',web_urls:[]};"

    ; ── Tìm address / website / phone qua thuộc tính data-item-id ──
    js .= "var items=document.querySelectorAll('[data-item-id]');"
    js .= "for(var i=0;i<items.length;i++){"
    js .= "var id=items[i].getAttribute('data-item-id');"

    ; Address — data-item-id="address"
    js .= "if(id==='address'&&!r.address){"
    js .= "var el=items[i].querySelector('.fontBodyMedium')||items[i];"
    js .= "r.address=el.textContent.trim();}"

    ; Website — data-item-id="authority"
    js .= "if(id==='authority'&&!r.website){"
    js .= "var a=items[i].querySelector('a');"
    js .= "if(a&&a.href&&a.href.indexOf('http')===0)r.website=a.href;}"

    ; Phone — data-item-id chứa "phone"
    ; Lấy text từ nhiều class fallback, kiểm tra có đủ >= 7 chữ số (bỏ khoảng trắng/dấu gạch)
    ; VD: "+84 913 123 123" → digits = "84913123123" (11 chữ số) → hợp lệ
    js .= "if(id&&id.indexOf('phone')!==-1&&!r.phone){"
    js .= "var el=items[i].querySelector('.fontBodyMedium,.rogA2c,.Io6YTe')||items[i];"
    js .= "var t=el.textContent.trim();"
    js .= "if(t.replace(/\D/g,'').length>=7)r.phone=t;}"

    js .= "}"  ; end for loop

    ; ── Web URLs nếu không có website (3 URL đầu từ panel) ────────────
    js .= "if(!r.website){"
    js .= "var seen={};"
    js .= "var links=document.querySelectorAll('a[href]');"
    js .= "for(var j=0;j<links.length&&r.web_urls.length<3;j++){"
    js .= "var h=links[j].href;"
    js .= "if(!h||h.indexOf('http')!==0)continue;"
    js .= "if(h.indexOf('google')!==-1)continue;"
    js .= "if(h.indexOf('goo.gl')!==-1)continue;"
    js .= "if(h.indexOf('javascript')!=-1)continue;"
    js .= "if(seen[h])continue;"
    js .= "r.web_urls.push(h);seen[h]=1;}"
    js .= "}"

    js .= "copy(JSON.stringify(r));"
    js .= "return JSON.stringify(r);"
    js .= "}catch(e){copy('ERROR:'+e.message);return 'ERROR:'+e.message;}"
    js .= "})()"

    ; ── Kiểm tra Chrome đang mở ──────────────────────────────────────
    if !WinExist("ahk_exe chrome.exe")
        return ""

    WinActivate "ahk_exe chrome.exe"
    Sleep 200

    ; Lưu clipboard hiện tại để khôi phục sau
    savedClip   := ClipboardAll()
    A_Clipboard := ""
    Sleep 80

    ; Mở DevTools → tab Console
    SendInput "^+j"
    Sleep 1500

    ; Escape bỏ autocomplete / multi-line hint trong console
    SendInput "{Escape}"
    Sleep 150

    ; Dán JS vào console input
    A_Clipboard := js
    ClipWait 2
    SendInput "^a"      ; chọn tất cả nội dung cũ nếu có
    Sleep 80
    SendInput "^v"      ; paste
    Sleep 350

    ; Chạy JS
    SendInput "{Enter}"
    Sleep 1800          ; đợi JS thực thi xong và copy() ghi clipboard

    ; Đọc kết quả từ clipboard (JS đã ghi qua copy())
    result := A_Clipboard

    ; Đóng DevTools
    SendInput "^+j"
    Sleep 350

    ; Khôi phục clipboard gốc
    A_Clipboard := savedClip

    return result
}

; ==============================================================
;  GetChromeURL — lấy URL hiện tại từ address bar Chrome
;  Dùng cho hotkey S (lưu Maps URL)
; ==============================================================
GetChromeURL() {
    ; Thử đọc không xâm phạm (Omnibox control) trước
    try {
        url := ControlGetText("Chrome_OmniboxView1", "A")
        if Trim(url) != ""
            return Trim(url)
    }

    ; Fallback: Ctrl+L → copy → Esc  (giống script gốc)
    savedClip   := ClipboardAll()
    A_Clipboard := ""
    SendInput "^l"
    Sleep 150
    SendInput "^c"
    ClipWait 1
    url         := Trim(A_Clipboard)
    SendInput "{Escape}"
    Sleep 80
    A_Clipboard := savedClip
    return url
}

; ==============================================================
;  WriteRow — ghi một dòng vào CSV (crash-safe, append)
; ==============================================================
WriteRow(name, addr, web, phone, url1, url2, url3) {
    global CFG
    row := CSVq(name)  . ";" . CSVq(addr)  . ";" . CSVq(web)
         . ";" . CSVq(phone) . ";" . CSVq(url1) . ";" . CSVq(url2)
         . ";" . CSVq(url3)  . "`n"
    fh := FileOpen(CFG.output, "a", "UTF-8")
    fh.Write(row)
    fh.Close()
}

CSVq(s) {
    if InStr(s, ";") || InStr(s, '"') || InStr(s, "`n")
        return '"' . StrReplace(s, '"', '""') . '"'
    return s
}

; ==============================================================
;  LoadCSV — đọc danh sách tên công ty từ file
;  Hỗ trợ: UTF-8 có/không BOM, nháy đôi bao ngoài, cột đầu của CSV
; ==============================================================
LoadCSV(path) {
    arr := []
    if !FileExist(path) {
        MsgBox "Không tìm thấy file:`n" . path, "Lỗi", 16
        return arr
    }
    raw := FileRead(path, "UTF-8")
    ; Strip BOM nếu có
    if SubStr(raw, 1, 1) = Chr(0xFEFF)
        raw := SubStr(raw, 2)
    for line in StrSplit(raw, "`n", "`r") {
        line := Trim(line)
        if line = "" || StrLower(line) = "company name"
            continue
        ; Bỏ nháy đôi bao ngoài (ví dụ: "CÔNG TY ABC" → CÔNG TY ABC)
        if SubStr(line, 1, 1) = '"' && SubStr(line, StrLen(line)) = '"'
            line := SubStr(line, 2, StrLen(line) - 2)
        ; Nếu CSV nhiều cột (dấu ;), lấy cột đầu tiên
        if InStr(line, ";") {
            parts := StrSplit(line, ";")
            line  := Trim(parts[1], ' "')
        }
        if line != ""
            arr.Push({name: line})
    }
    return arr
}

; ==============================================================
;  SaveProgress / LoadProgress
; ==============================================================
SaveProgress(idx) {
    global CFG
    try FileDelete(CFG.progress)
    fh := FileOpen(CFG.progress, "w", "UTF-8")
    fh.Write(String(idx))
    fh.Close()
}

; ==============================================================
;  ShowStatus — hiện ToolTip ở góc màn hình
;  delay = 0  → không tự tắt (tooltip tồn tại cho đến khi bị thay thế)
;  delay > 0  → tự tắt sau delay ms
; ==============================================================
ShowStatus(msg, delay := 0) {
    ToolTip msg
    if delay > 0
        SetTimer(() => ToolTip(), -delay)
}

; ==============================================================
;  JSON Helpers — parse kết quả từ ScrapePanel
; ==============================================================

; Trích xuất string value: "key":"value"
JGet(json, key) {
    pat := '"' . key . '":\s*"((?:[^"\\]|\\.)*)"'
    if RegExMatch(json, pat, &m)
        return StrReplace(m[1], '\"', '"')
    return ""
}

; Trích xuất phần tử thứ idx (0-based) từ JSON array: "key":["v0","v1",...]
JGetArr(json, key, idx) {
    pat := '"' . key . '":\s*\[(.*?)\]'
    if !RegExMatch(json, pat, &m)
        return ""
    arr := m[1]
    pos := 1
    cur := 0
    loop {
        matchPos := RegExMatch(arr, '"([^"]*)"', &item, pos)
        if !matchPos
            break
        if cur = idx
            return item[1]
        cur++
        pos := matchPos + StrLen(item[0])  ; advance past matched string
    }
    return ""
}

; ==============================================================
;  URIEncode — mã hóa UTF-8, hỗ trợ tiếng Việt
;  (giữ nguyên từ script gốc)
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
