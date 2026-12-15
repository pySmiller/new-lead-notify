; Checks the Outlook Inbox for new lead emails every 45 seconds, silently. Starts with Windows
; (shortcut in the Startup folder). Tray icon menu: "Check now", "Exit".
; Each check runs most_recent_lead.ps1, which reads the newest email's time from email_log.json,
; reads every newer Inbox email and updates the json.
; The only pop-up: "New Lead", when a new email from notify@futurebuildings.com with "Open Lead in Vault"
; in the body has come in (shown by the PowerShell script). Checks pause until its OK is clicked.
#Requires AutoHotkey v2.0
#SingleInstance Force
Persistent

global Script := A_ScriptDir "\most_recent_lead.ps1"   ; In this same folder.
global EveryMs := 45000
global Busy := false

A_IconTip := "New Lead Notify: checks email every " EveryMs // 1000 " s"
A_TrayMenu.Delete()
A_TrayMenu.Add("Check now", (*) => Check())
A_TrayMenu.Add("Exit", (*) => ExitApp())
A_TrayMenu.Default := "Check now"

Check()                       ; Check once right away,
SetTimer(Check, EveryMs)      ; then every 45 seconds.

Check() {
    global Busy
    if Busy                   ; Previous check still running (or its "New Lead" pop-up is open): skip this one.
        return
    Busy := true
    try RunWait('powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' Script '"', , "Hide")
    Busy := false
    A_IconTip := "New Lead Notify: checks email every " EveryMs // 1000 " s`nLast check: " FormatTime(, "h:mm:ss tt")
}
