# Keeps email_log.json up to date with two emails from the Outlook Inbox (classic Outlook desktop):
#   latest_email = the newest email from any sender
#   latest_lead  = the newest email from notify@futurebuildings.com with "Open Lead in Vault" in the body
# Each run:
#   1. Reads the newest email's time from email_log.json (next to this script).
#   2. Reads every Inbox email newer than that, and lists them.
#   3. Replaces latest_email with the newest of them, and latest_lead with the newest lead among them (if any).
#      latest_lead also gets the lead's details read from the email: name, company, phone, email, city, state, zip,
#      building_use, size, timeline, preferred_contact, phone_verified, comments, vault_id, vault_url.
#   4. If any of them is a lead, shows a "New Lead" pop-up with those details that waits for OK.
# No json yet (or it can't be read): searches the whole Inbox and saves a new email_log.json.
# Read-only in Outlook: nothing is marked read, moved or sent.
# Usage: most_recent_lead.ps1 [-Refresh]   (-Refresh ignores the json and searches the whole Inbox again)
#        most_recent_lead.ps1 -Preview     (only shows the pop-up for the lead in email_log.json; no Outlook, no changes)
param([switch]$Refresh, [switch]$Preview)

$Sender   = 'notify@futurebuildings.com'
$BodyText = 'Open Lead in Vault'   # Only emails with this text somewhere in the body count as leads.
$Json     = Join-Path $PSScriptRoot 'email_log.json'
$Fmt      = 'yyyy-MM-ddTHH:mm:ss'

function Show-Email($title, $e) {
    Write-Host "${title}:"
    if (-not $e) { Write-Host "  (none found)"; return }
    $when = [datetime]::Parse($e.received)
    Write-Host ("  Date:    " + $when.ToString("ddd MMM d, yyyy"))
    Write-Host ("  Time:    " + $when.ToString("h:mm:ss tt"))
    Write-Host ("  From:    " + $e.from)
    if ($e.subject) { Write-Host ("  Subject: " + $e.subject) }
}

# "New Lead" pop-up with the lead's details, on top of every window; waits until OK is clicked.
function Show-NewLeadPopup($lead) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $font  = New-Object System.Drawing.Font("Segoe UI", 12)
    $bold  = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $big   = New-Object System.Drawing.Font("Segoe UI", 22, [System.Drawing.FontStyle]::Bold)

    $form = New-Object System.Windows.Forms.Form -Property @{
        Text = "New Lead"; TopMost = $true; StartPosition = "CenterScreen"; FormBorderStyle = "FixedDialog"
        MaximizeBox = $false; MinimizeBox = $false; AutoSize = $true; AutoSizeMode = "GrowAndShrink"
        Padding = New-Object System.Windows.Forms.Padding(20); BackColor = [System.Drawing.Color]::White
    }
    $grid = New-Object System.Windows.Forms.TableLayoutPanel -Property @{ ColumnCount = 2; AutoSize = $true; Dock = "Fill" }
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle("AutoSize")))
    [void]$grid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle("AutoSize")))
    $form.Controls.Add($grid)
    function Add-Row($label, $value, [switch]$Link) {
        $l = New-Object System.Windows.Forms.Label -Property @{ Text = $label; Font = $bold; AutoSize = $true; Margin = New-Object System.Windows.Forms.Padding(0, 4, 16, 4) }
        if ($Link -and $value) {
            $v = New-Object System.Windows.Forms.LinkLabel -Property @{ Text = $value; Font = $font; AutoSize = $true }
            $url = $value
            $v.Add_LinkClicked({ Start-Process $url }.GetNewClosure())
        } else {
            $v = New-Object System.Windows.Forms.Label -Property @{ Text = "$value"; Font = $font; AutoSize = $true; MaximumSize = New-Object System.Drawing.Size(520, 0) }
        }
        $v.Margin = New-Object System.Windows.Forms.Padding(0, 4, 0, 4)
        $grid.Controls.Add($l); $grid.Controls.Add($v)
    }

    $title = New-Object System.Windows.Forms.Label -Property @{ Text = "New Lead"; Font = $big; AutoSize = $true; ForeColor = [System.Drawing.Color]::FromArgb(0, 102, 204); Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 12) }
    $grid.Controls.Add($title); $grid.SetColumnSpan($title, 2)

    $phone = "$($lead.phone)"
    if ($phone -match '^\d{10}$') { $phone = "({0}) {1}-{2}" -f $phone.Substring(0,3), $phone.Substring(3,3), $phone.Substring(6) }
    if ($lead.phone_verified) { $phone += "   (verified)" }
    $place = (@($lead.city, $lead.state, $lead.zip) | Where-Object { $_ }) -join ", "
    $when  = if ($lead.received) { [datetime]::Parse($lead.received).ToString("ddd MMM d, h:mm tt") } else { "" }

    Add-Row "Name"              $lead.name
    Add-Row "Company"           $lead.company
    Add-Row "Phone"             $phone
    Add-Row "Email"             $lead.email
    Add-Row "Location"          $place
    Add-Row "Use"               $lead.building_use
    Add-Row "Size"              $lead.size
    Add-Row "Timeline"          $lead.timeline
    Add-Row "Preferred contact" $lead.preferred_contact
    Add-Row "Comments"          $lead.comments
    Add-Row "Received"          $when
    Add-Row "Vault"             $lead.vault_url -Link

    $ok = New-Object System.Windows.Forms.Button -Property @{ Text = "OK"; Font = $bold; Width = 120; Height = 40; Anchor = "Right"; Margin = New-Object System.Windows.Forms.Padding(0, 16, 0, 0) }
    $ok.Add_Click({ $form.Close() })
    $grid.Controls.Add((New-Object System.Windows.Forms.Label -Property @{ AutoSize = $true }))
    $grid.Controls.Add($ok)
    $form.AcceptButton = $ok
    # This script is started hidden, and Windows hides a hidden program's first window too.
    # So show it once and hide it (that uses up the "hidden" start), then show it for real.
    $form.Opacity = 0; $form.Show(); $form.Hide(); $form.Opacity = 1
    $form.Add_Shown({ $form.Activate(); $ok.Focus() })
    [void]$form.ShowDialog()
    $form.Dispose()
}

if ($Preview) {
    $lead = (Get-Content $Json -Raw -Encoding UTF8 | ConvertFrom-Json).latest_lead
    if (-not $lead) { Write-Host "No lead in email_log.json."; exit 2 }
    Show-NewLeadPopup $lead
    exit 0
}

# 1. Read the newest email's time from the json.
$log = $null
if ((Test-Path $Json) -and -not $Refresh) {
    try {
        $log = Get-Content $Json -Raw -Encoding UTF8 | ConvertFrom-Json
        [void][datetime]::Parse($log.latest_email.received)
        Write-Host "Newest email in email_log.json: $($log.latest_email.received)"
    } catch {
        $log = $null
        Write-Host "email_log.json could not be read. Searching the whole Inbox instead."
    }
}

# 2. Open the Outlook Inbox.
try {
    $ol = New-Object -ComObject Outlook.Application
} catch {
    Write-Host "Could not open Outlook (classic Outlook desktop is needed)."
    exit 1
}
# Outlook rejects calls while it is starting up, so retry for up to 60 s.
$inbox = $null
for ($i = 0; $i -lt 60 -and -not $inbox; $i++) {
    try { $inbox = $ol.GetNamespace("MAPI").GetDefaultFolder(6) }   # 6 = Inbox
    catch { if ($i -eq 0) { Write-Host "Waiting for Outlook to start..." }; Start-Sleep -Seconds 1 }
}
if (-not $inbox) { Write-Host "Outlook did not answer. Open Outlook, then run this again."; exit 1 }

# The Inbox is on Exchange, so SenderEmailAddress is an internal /O=EXCHANGELABS/... address.
# The real address is in PR_SENDER_SMTP_ADDRESS.
$SmtpProp = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
function Get-SenderSmtp($m) {
    try { $a = $m.PropertyAccessor.GetProperty($SmtpProp); if ($a) { return "$a".Trim().ToLower() } } catch {}
    try { $u = $m.Sender.GetExchangeUser(); if ($u) { return "$($u.PrimarySmtpAddress)".Trim().ToLower() } } catch {}
    return "$($m.SenderEmailAddress)".Trim().ToLower()
}
function Test-Lead($m) {
    (Get-SenderSmtp $m) -eq $Sender -and "$($m.Body)".IndexOf($BodyText, [StringComparison]::OrdinalIgnoreCase) -ge 0
}
# Lead details come from tab-separated fields in the email body.
$StateNames = (@('Alabama','Alaska','Arizona','Arkansas','California','Colorado','Connecticut','Delaware','Florida','Georgia',
    'Hawaii','Idaho','Illinois','Indiana','Iowa','Kansas','Kentucky','Louisiana','Maine','Maryland','Massachusetts','Michigan',
    'Minnesota','Mississippi','Missouri','Montana','Nebraska','Nevada','New Hampshire','New Jersey','New Mexico','New York',
    'North Carolina','North Dakota','Ohio','Oklahoma','Oregon','Pennsylvania','Rhode Island','South Carolina','South Dakota',
    'Tennessee','Texas','Utah','Vermont','Virginia','Washington','West Virginia','Wisconsin','Wyoming',
    'Alberta','British Columbia','Manitoba','New Brunswick','Newfoundland and Labrador','Nova Scotia','Ontario',
    'Prince Edward Island','Quebec','Saskatchewan') | Sort-Object Length -Descending) -join '|'
function Get-LeadInfo($m) {
    $body = "$($m.Body)"
    $f = @{}
    foreach ($line in ($body -split "\r?\n")) {
        $parts = $line -split "`t", 2
        if ($parts.Count -lt 2) { continue }
        $k = $parts[0].Trim()
        if ($k -and -not $f.ContainsKey($k)) { $f[$k] = $parts[1].Trim() }
    }
    $val = { param($k) if ($f.ContainsKey($k)) { ($f[$k] -replace '\s*<[^>]*>', '').Trim() } else { "" } }   # Drops <tel:...>, <mailto:...>

    $contact = "$($f['Contact'])"
    $phone = (($contact -split '<')[0] -replace '\D', '')
    if ($phone.Length -eq 11 -and $phone.StartsWith('1')) { $phone = $phone.Substring(1) }

    $loc = @((& $val 'Location') -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $zip = ""; $state = ""; $city = ""
    if ($loc.Count -and $loc[-1] -match '^[\dA-Za-z]{3}\s?[\dA-Za-z]{3}$|^\d{5}(-\d{4})?$') { $zip = $loc[-1]; $loc = @($loc | Select-Object -SkipLast 1) }
    if ($loc.Count -ge 2) { $state = $loc[-1]; $city = ($loc | Select-Object -SkipLast 1) -join ', ' }
    elseif ($loc.Count -eq 1) {
        $city = $loc[0]
        # No commas, e.g. "Moab Utah": split off a state/province name at the end.
        if ($city -match "^(.+?)\s+($StateNames)$") { $city = $Matches[1].Trim(); $state = $Matches[2] }
    }

    $url = ""
    if ($body -match 'Open Lead in Vault\W*<(https?://[^>\s]+)>') { $url = $Matches[1] }
    elseif ("$($m.HTMLBody)" -match '(https?://vault\.torosteel\.com/leads-customers/\d+)') { $url = $Matches[1] }
    $id = $null
    if ($url -match '/(\d+)/?$') { $id = [int64]$Matches[1] }

    [ordered]@{
        name              = & $val 'Name'
        company           = & $val 'Company'
        phone             = $phone
        email             = & $val 'Email'
        city              = $city
        state             = $state
        zip               = $zip
        building_use      = & $val 'Use'
        size              = & $val 'Size'
        timeline          = & $val 'Timeline'
        preferred_contact = & $val 'Preferred Contact'
        phone_verified    = [bool]($contact -match 'verified')
        comments          = & $val 'Comments'
        vault_id          = $id
        vault_url         = $url
    }
}
function To-Entry($m, [switch]$Lead) {
    $e = [ordered]@{
        received = $m.ReceivedTime.ToString($Fmt)
        date     = $m.ReceivedTime.ToString("yyyy-MM-dd")
        time     = $m.ReceivedTime.ToString("HH:mm:ss")
        from     = Get-SenderSmtp $m
        subject  = $m.Subject
        saved_at = (Get-Date).ToString($Fmt)
    }
    if ($Lead) { $info = Get-LeadInfo $m; foreach ($k in $info.Keys) { $e[$k] = $info[$k] } }
    [pscustomobject]$e
}
function Save-Log($log) {
    # UTF-8 without a BOM, so Python's json module can read it too.
    [IO.File]::WriteAllText($Json, ($log | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
}

$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)   # Newest first.

if ($log) {
    # 3. Read every email newer than the json's newest, and update the json.
    $last = [datetime]::Parse($log.latest_email.received).ToString($Fmt)
    $new = @()
    foreach ($m in $items) {
        if ($m.Class -ne 43) { continue }                                  # 43 = mail item
        if ($m.ReceivedTime.ToString($Fmt) -le $last) { break }            # Reached the json's newest: stop.
        $new += $m
    }
    if ($new.Count -eq 0) {
        Write-Host "No new emails since then. email_log.json unchanged."
        Write-Host ""
        Show-Email "Most recent email (any sender)" $log.latest_email
        Show-Email "Most recent lead email ($Sender, '$BodyText')" $log.latest_lead
        exit 0
    }
    Write-Host "$($new.Count) new email(s):"
    $newLead = $null
    foreach ($m in $new) {
        $isLead = Test-Lead $m
        if ($isLead -and -not $newLead) { $newLead = $m }
        Write-Host ("  " + $m.ReceivedTime.ToString("ddd MMM d, h:mm:ss tt") + "  " + (Get-SenderSmtp $m) + "  " + $m.Subject + $(if ($isLead) { "   <-- LEAD" } else { "" }))
    }
    $out = [ordered]@{ latest_email = To-Entry $new[0]; latest_lead = $(if ($newLead) { To-Entry $newLead -Lead } else { $log.latest_lead }) }
    Save-Log $out
    Write-Host ""
    Show-Email "Most recent email (any sender)" $out.latest_email
    Show-Email ("Most recent lead email ($Sender, '$BodyText')" + $(if ($newLead) { "  NEW" } else { "  (unchanged)" })) $out.latest_lead
    Write-Host "Updated $Json"
    if ($newLead) { Show-NewLeadPopup $out.latest_lead }
    exit 0
}

# No usable json: search the whole Inbox.
Write-Host "Searching the whole Inbox..."
$newest = $null
foreach ($m in $items) { if ($m.Class -eq 43) { $newest = $m; break } }
if (-not $newest) { Write-Host "No emails in the Inbox. No json saved."; exit 2 }
# Lead: fast filter to the sender's emails first; if that filter is not supported, check every email.
function Find-Lead($list) {
    $list.Sort("[ReceivedTime]", $true)
    foreach ($m in $list) { if ($m.Class -eq 43 -and (Test-Lead $m)) { return $m } }
    return $null
}
$lead = $null
try { $lead = Find-Lead ($inbox.Items.Restrict("@SQL=""$SmtpProp"" = '$Sender'")) } catch {}
if (-not $lead) { $lead = Find-Lead $inbox.Items }

$out = [ordered]@{ latest_email = To-Entry $newest; latest_lead = $(if ($lead) { To-Entry $lead -Lead } else { $null }) }
Save-Log $out
Show-Email "Most recent email (any sender)" $out.latest_email
Show-Email "Most recent lead email ($Sender, '$BodyText')" $out.latest_lead
Write-Host "Saved to $Json"
if (-not $lead) { Write-Host "No email from $Sender with '$BodyText' in the body, so latest_lead is empty."; exit 2 }
exit 0
