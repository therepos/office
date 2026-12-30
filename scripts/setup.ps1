# Purpose: Install, update or remove the excelUI, wordUI and deckUI Office add-ins, and switch excelUI packs on or off
# =============================================================================
# Usage:
#   officeUIsetup.cmd  double-click (from the release zip): this script
#   1-3 = an add-in  opens its menu: Install (or Update), Packs
#   4 = Install all  or Update all when every add-in is installed; updates the packs that are on too
#       Packs        excelUI only: optional feature sets (EY, ...), a key switches one on or off
#   5 = Remove       lists every add-in of Excel, Word and PowerPoint found on this PC (these, old ones,
#                    others): a key marks one, Enter removes the marked ones cleanly (file and
#                    load-at-start entries), after asking
#   <  = Back       Left arrow too; after a result it shows the menu again
#   >  = More       Right arrow too: the next page of a long list
#   Esc             the main menu
#   0 = Exit
#   -Product <name|all> -Action install|remove   no menu
#
# Note:
#   No admin. The add-ins come from officeUIsetup.zip of the latest GitHub release (folder addins). Excel and PowerPoint add-ins go to the
#   AddIns folder and are set to load at start (Excel: Options OPEN value; PowerPoint: its AddIns key);
#   wordUI goes to Word's STARTUP folder. The Office app must be closed.
#   A pack is a small add-in of its own (excelUI-<pack>.xlam) that adds a group to the ExcelUI tab.
#   This is the only copy of the installer: each release packs it into officeUIsetup.cmd (scripts/mksetup.ps1).
#   To add an add-in or a pack, add a row to $Addins (a pack names its add-in in Parent).
#   Replaces: an older add-in file the pack took over (excelEY.xlam). Installing excelUI removes that file
#   and switches the pack on in its place, so the same buttons stay.
# =============================================================================
param([string]$Product = '', [string]$Action = '')

$Version   = '2026.12.24.1'
$Repo      = 'therepos/office'
$Package   = 'officeUIsetup.zip'
$Title     = 'OFFICEUI SETUP'
$ToolDir   = Join-Path $env:LOCALAPPDATA 'uisetup'
$StateFile = Join-Path $ToolDir 'installed.json'
$OfficeVersions = @('16.0', '15.0', '14.0')
$RowKeys   = '123456789abcdefghijklmnopqrstuvwxyz'   # row keys of a list: 1-9, then a, b, c ...
$AddinExts = @{ Excel = @('.xlam', '.xla'); Word = @('.dotm', '.dot'); PowerPoint = @('.ppam', '.ppa') }
$Addins = @(
    [pscustomobject]@{ Name = 'excelUI'; Label = 'excelUI'; File = 'excelUI.xlam'; App = 'Excel'; Process = 'EXCEL'
                       Parent = ''; Where = 'the ExcelUI tab is on the ribbon' }
    [pscustomobject]@{ Name = 'excelUI-EY'; Label = 'EY'; File = 'excelUI-EY.xlam'; App = 'Excel'; Process = 'EXCEL'
                       Parent = 'excelUI'; Where = 'the EY Retain group is on the ExcelUI tab'
                       Replaces = 'excelEY.xlam' }
    [pscustomobject]@{ Name = 'wordUI'; Label = 'wordUI'; File = 'wordUI.dotm'; App = 'Word'; Process = 'WINWORD'
                       Parent = ''; Where = 'the WordUI tab is on the ribbon' }
    [pscustomobject]@{ Name = 'deckUI'; Label = 'deckUI'; File = 'deckUI.ppam'; App = 'PowerPoint'; Process = 'POWERPNT'
                       Parent = ''; Where = 'the DeckUI tab is on the ribbon' }
)

# The say and menukey blocks started as copies from therepos/windows; the menu keys follow the rules of
# therepos/proxmox (AGENTS.md): < Back, > More, Esc main menu, 0 Exit, the same on every screen
# >>> say
function Say($msg, $color = 'Gray') { Write-Host $msg -ForegroundColor $color }
# <<< say
# Message lines as in therepos/proxmox (admonition): only the tag is coloured
function Write-Tag([string]$Tag, [string]$Color, [string]$Msg) {
    Write-Host "  [$Tag]" -ForegroundColor $Color -NoNewline
    Write-Host " $Msg"
}
function Ok([string]$Msg)   { Write-Tag ' OK ' 'Green' $Msg }
function Info([string]$Msg) { Write-Tag 'INFO' 'Gray' $Msg }
function Warn([string]$Msg) { Write-Tag 'WARN' 'Yellow' $Msg }
function Fail([string]$Msg) { Write-Tag 'FAIL' 'Red' $Msg }
# The live line "[ /  ] Label  0:15", turning in place while $Work runs: the same as in therepos/windows and
# therepos/proxmox. Returns what $Work returns; the time is in $script:LiveTime. $Work must not print or ask.
$script:LiveTime = ''
function Invoke-Live([string]$Label, [scriptblock]$Work) {
    # PowerShell's own bar would draw over the line; Expand-Archive reads only the global setting
    $global:ProgressPreference = 'SilentlyContinue'
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $live = $Host.Name -notlike '*ISE*'
    try { if ([Console]::IsOutputRedirected) { $live = $false } } catch { $live = $false }
    if ($live) {
        # A second runspace draws it, so the download itself runs as usual
        $stop = New-Object Threading.ManualResetEvent $false
        $drawer = [PowerShell]::Create()
        [void]$drawer.AddScript({
            param($Label, $Stop, $Clock)
            $width = 79; try { $width = [Math]::Max(40, [Console]::WindowWidth - 1) } catch {}
            $color = [Console]::ForegroundColor
            $n = 0
            do {
                $time = '  {0}:{1:00}' -f [int][Math]::Floor($Clock.Elapsed.TotalMinutes), $Clock.Elapsed.Seconds
                $room = $width - 9 - $time.Length
                $text = if ($Label.Length -gt $room) { $Label.Substring(0, $room) } else { $Label }
                [Console]::ForegroundColor = 'Cyan'
                [Console]::Write("`r  [ " + ('|', '/', '-', '\')[$n % 4] + '  ] ')
                [Console]::ForegroundColor = $color
                [Console]::Write($text)
                [Console]::ForegroundColor = 'DarkGray'
                [Console]::Write($time)
                [Console]::ForegroundColor = $color
                $n++
            } while (-not $Stop.WaitOne(250))
            [Console]::Write("`r" + (' ' * $width) + "`r")
        }).AddArgument($Label).AddArgument($stop).AddArgument($clock)
        $run = $drawer.BeginInvoke()
    } else { Info $Label }
    try { & $Work } finally {
        if ($live) {
            [void]$stop.Set()
            try { [void]$drawer.EndInvoke($run) } catch {}
            $drawer.Dispose(); $stop.Dispose()
        }
        $script:LiveTime = '{0}:{1:00}' -f [int][Math]::Floor($clock.Elapsed.TotalMinutes), $clock.Elapsed.Seconds
    }
}

# >>> menukey
# Option rows on screen since the banner (key, text, line), for Read-MenuKey's White key
$script:MenuRows = New-Object System.Collections.ArrayList
function Read-MenuKey([string]$Prompt, [string]$Valid, [string]$Default = '') {
    $rows = @($script:MenuRows | Where-Object { $Valid.Contains($_.Key) })
    $script:MenuRows.Clear()
    # Esc goes to the main menu: every menu with Back picks Back at once until a menu without Back shows
    $back = @($rows | Where-Object { $_.Text -eq 'Back' }) | Select-Object -First 1
    if (-not $back) { $script:MenuHome = $false } elseif ($script:MenuHome) { return $back.Key }
    # Back and More show < and > instead of their key, so the prompt leaves their keys out: 'Choose 0-5' -> 'Choose 0-4'
    $navKeys = @($rows | Where-Object { $_.Show -ne $_.Key } | ForEach-Object { $_.Key.ToLower() })
    if ($navKeys.Count -and $Prompt -match '^Choose (\d)-') {
        $from = $Matches[1]
        $ks = @($Valid.ToLower().ToCharArray() | ForEach-Object { "$_" } | Where-Object { $_ -ne $from -and $navKeys -notcontains $_ } | Select-Object -Unique | Sort-Object)
        $d = @($ks | Where-Object { $_ -match '\d' }); $l = @($ks | Where-Object { $_ -match '[a-z]' })
        $Prompt = "Choose $from$(if ($d.Count) { "-$($d[-1])" })$(if ($l.Count) { ", a-$($l[-1])" })"
    }
    $shown = $Default; foreach ($r in $rows) { if ($r.Key -eq $Default) { $shown = $r.Show } }
    $script:MenuEnter = $false   # true when Enter picked the row (a checklist finishes on Enter)
    $cur = -1
    for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i].Key -eq $Default) { $cur = $i } }
    # The rows can be redrawn only while none has scrolled: the cursor is above the last line
    $top = -1
    try {
        $y = [Console]::CursorTop
        if ($rows.Count -and $y -lt [Console]::BufferHeight - 1 -and $rows[0].Top -ge 0 -and $rows[-1].Top -lt $y) { $top = $y }
    } catch {}
    Write-Host "  $Prompt$(if ($Default) { " [$shown]" }): " -ForegroundColor White -NoNewline
    if ($top -ge 0 -and $cur -ge 0 -and -not (Write-MenuPick $rows -1 $cur $Prompt $top)) { $top = -1 }
    while ($true) {
        try {
            $k = [Console]::ReadKey($true)
            if ($top -ge 0 -and ($k.Key -eq 'UpArrow' -or $k.Key -eq 'DownArrow')) {
                $n = $cur
                if ($k.Key -eq 'UpArrow') { if ($cur -lt 0) { $n = $rows.Count - 1 } elseif ($cur -gt 0) { $n = $cur - 1 } }
                elseif ($cur -lt $rows.Count - 1) { $n = $cur + 1 }
                if ($n -ne $cur) {
                    if (Write-MenuPick $rows $cur $n $Prompt $top) { $cur = $n; $Default = $rows[$n].Key } else { $top = -1 }
                }
                continue
            }
            # Left arrow or Esc picks the Back row, Right arrow the More row; ignored where the menu has none
            $nav = @{ LeftArrow = 'Back'; Escape = 'Back'; RightArrow = 'More' }["$($k.Key)"]
            if ($nav) {
                $r = @($rows | Where-Object { $_.Text -eq $nav }) | Select-Object -First 1
                if (-not $r) { continue }
                if ($k.Key -eq 'Escape') { $script:MenuHome = $true }
                $c = $r.Key
            } else {
                $script:MenuEnter = ($k.Key -eq 'Enter')
                $c = if ($k.Key -eq 'Enter') { $Default } elseif ($k.Key -eq 'Spacebar' -and $cur -ge 0) { $rows[$cur].Key } else { "$($k.KeyChar)" }
                # The hidden key of Back or More does nothing; only the arrows, Esc, Enter or Space pick them
                if ($k.Key -notin 'Enter', 'Spacebar' -and $navKeys -contains $c.ToLower()) { continue }
            }
        } catch {
            # No keyboard (input redirected): fall back to a typed line
            $line = [Console]::ReadLine()
            if ($null -eq $line) { throw 'No keyboard input available' }
            $c = $line.Trim(); $script:MenuEnter = (-not $c); if (-not $c) { $c = $Default }
            if ($c -ieq 'esc' -and $back) { $script:MenuHome = $true; $c = $back.Key }
        }
        if ($c.Length -eq 1 -and $Valid.Contains($c)) {
            Write-Host $c
            # Swallow an Enter typed out of habit so it does not reach the next prompt
            Start-Sleep -Milliseconds 300
            try { while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) } } catch {}
            return $c
        }
    }
}
# Moves the White key from row Old to row New (-1 = none) and shows New's key in the prompt; false if the console cannot
function Write-MenuPick($Rows, [int]$Old, [int]$New, [string]$Prompt, [int]$Top) {
    try {
        foreach ($i in $Old, $New) {
            if ($i -lt 0) { continue }
            [Console]::SetCursorPosition(0, $Rows[$i].Top)
            Write-MenuRow $Rows[$i].Show $Rows[$i].Text ($i -eq $New)
        }
        $text = "  $Prompt [$($Rows[$New].Show)]: "
        [Console]::SetCursorPosition(0, $Top)
        Write-Host $text -ForegroundColor White -NoNewline
        [Console]::SetCursorPosition($text.Length, $Top)
        return $true
    } catch { return $false }
}
# -Ver: the version, dimmed after the title (main menu only)
function Write-Banner([string]$Title, [string]$Ver) {
    $script:MenuRows.Clear()
    $line = '  ' + ('=' * 45)
    Write-Host ''
    Write-Host $line -ForegroundColor Cyan
    Write-Host "  $Title" -ForegroundColor Cyan -NoNewline
    if ($Ver) { Write-Host "  v$Ver" -ForegroundColor DarkGray } else { Write-Host '' }
    Write-Host $line -ForegroundColor Cyan
    Write-Host ''
}
# "  [ 1 ] Text   [value]": key as a DarkGray block (Read-MenuKey turns the key Enter picks White),
# a trailing [value] in DarkGray ([on ...] in Green); Back, More and Exit dimmed. Back shows < and More >
# in place of their key (Left/Esc and Right pick them), unless $script:MenuTyped (typed menus keep the key)
function Write-Option([string]$Key, [string]$Text) {
    $show = $Key
    if (-not $script:MenuTyped) { if ($Text -eq 'Back') { $show = '<' } elseif ($Text -eq 'More') { $show = '>' } }
    # A screen with Back shows "Esc Main menu" on the row above "0 Exit"
    if ($Key -eq '0' -and @($script:MenuRows | Where-Object { $_.Text -eq 'Back' }).Count) { Write-MenuRow 'Esc' 'Main menu' $false }
    # Top stays -1 where the console has no cursor position (output redirected): no row is redrawn then
    $top = -1; try { $top = [Console]::CursorTop } catch {}
    if ($Key -ne '0') { [void]$script:MenuRows.Add([pscustomobject]@{ Key = $Key; Show = $show; Text = $Text; Top = $top }) }
    Write-MenuRow $show $Text $false
}
function Write-MenuRow([string]$Key, [string]$Text, [bool]$On) {
    Write-Host '  ' -NoNewline
    # The key block is 5 wide with the key centred, so Esc fits the same column
    $block = $Key.PadLeft([int][math]::Floor((5 + $Key.Length) / 2)).PadRight(5)
    if ($On) { Write-Host $block -BackgroundColor White -ForegroundColor Black -NoNewline }
    else     { Write-Host $block -BackgroundColor DarkGray -ForegroundColor White -NoNewline }
    $label = $Text; $value = ''
    if ($Text -match '^(.*?\S)(\s+\[[^\]]*\])\s*$') { $label = $Matches[1]; $value = $Matches[2] }
    Write-Host " $label" -ForegroundColor $(if ($Text -in 'Back', 'More', 'Main menu', 'Exit') { 'DarkGray' } else { 'White' }) -NoNewline
    Write-Host $value -ForegroundColor $(if ($value -match '^\s+\[on\b') { 'Green' } elseif ($value -match '^\s+\[remove\]') { 'Red' } else { 'DarkGray' })
}
# End of a result screen: rule, then < Back (Enter, Left arrow and 1 too: shows the menu again),
# Esc Main menu and 0 Exit. Returns '0' for Exit, else '1'
function Read-Footer {
    Write-Host ''
    Write-Host ('  ' + ('-' * 45)) -ForegroundColor DarkGray
    $script:MenuRows.Clear()
    Write-Option '<' 'Back'
    Write-Option '0' 'Exit'
    Write-Host ''
    # Keys pressed while the result was coming would skip it
    try { while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) } } catch {}
    if ((Read-MenuKey 'Choose 0' '0<1' '<') -eq '0') { return '0' }
    return '1'
}
# 'Choose 0-4', or 'Choose 0-9, a-d' for a list of more than 9 rows
function Get-MenuRange([int]$Count) {
    if ($Count -le 9) { return "Choose 0-$Count" }
    return "Choose 0-9, a-$($RowKeys[$Count - 1])"
}
# Critical y/N (delete, replace, uninstall): typed and confirmed with Enter; only y or yes is a yes
function Read-Confirm([string]$Prompt) {
    Write-Host "  $Prompt [y/N]: " -ForegroundColor Red -NoNewline
    return ("$(Read-Host)".Trim() -in 'y', 'yes')
}
# <<< menukey

# =====================================================================
#  STATE
# =====================================================================
function Get-Packs($a) { return @($Addins | Where-Object { $_.Parent -eq $a.Name }) }
function Get-Tops { return @($Addins | Where-Object { -not $_.Parent }) }
function Get-DestDir($a) {
    if ($a.App -eq 'Word') { return (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP') }
    return (Join-Path $env:APPDATA 'Microsoft\AddIns')
}
function Get-Dest($a) { return (Join-Path (Get-DestDir $a) $a.File) }
function Test-Installed($a) { return (Test-Path -LiteralPath (Get-Dest $a)) }

# The version this script last installed, '' when unknown (installed another way)
function Get-InstalledVersion($a) {
    try {
        $s = Get-Content -LiteralPath $StateFile -Raw -ErrorAction Stop | ConvertFrom-Json
        return "$($s.($a.Name))"
    } catch { return '' }
}
function Set-InstalledVersion($a, [string]$Ver) {
    $h = @{}
    try {
        $s = Get-Content -LiteralPath $StateFile -Raw -ErrorAction Stop | ConvertFrom-Json
        foreach ($p in $s.PSObject.Properties) { $h[$p.Name] = "$($p.Value)" }
    } catch {}
    if ($Ver) { $h[$a.Name] = $Ver } else { $h.Remove($a.Name) }
    try {
        New-Item -ItemType Directory -Path $ToolDir -Force -ErrorAction Stop | Out-Null
        ($h | ConvertTo-Json) | Set-Content -LiteralPath $StateFile -Encoding ASCII -ErrorAction Stop
    } catch {}
}

# The latest release, read once; $null when GitHub cannot be reached or has none
$script:Release = $null
function Get-Release {
    if ($null -ne $script:Release) { return $script:Release }
    $best = $null; $bestV = $null
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
        $list = Invoke-Live 'Looking up the latest release' {
            Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/releases?per_page=100" -Headers @{ 'User-Agent' = 'addin-setup' } -TimeoutSec 20 -ErrorAction Stop
        }
        foreach ($r in $list) {
            if ($r.draft -or $r.prerelease -or "$($r.tag_name)" -notmatch '^v(\d+\.\d+\.\d+)$') { continue }
            $v = [version]$Matches[1]
            if ($null -eq $bestV -or $v -gt $bestV) { $best = $r; $bestV = $v }
        }
    } catch {}
    $script:Release = $best
    return $best
}
# The release's version and its one download, which holds this installer and every add-in (folder addins)
function Get-Latest {
    $r = Get-Release
    if (-not $r) { return $null }
    foreach ($as in $r.assets) {
        if ($as.name -eq $Package) { return [pscustomobject]@{ Version = "$($r.tag_name)"; Url = "$($as.browser_download_url)" } }
    }
    return $null
}
# Downloads and unpacks it, once per run; returns the folder with the add-ins, throws when that fails
$script:AddinDir = ''
function Get-AddinDir($Latest) {
    if ($script:AddinDir) { return $script:AddinDir }
    $zip = Join-Path $ToolDir 'download.zip'
    $dir = Join-Path $ToolDir 'download'
    New-Item -ItemType Directory -Path $ToolDir -Force -ErrorAction Stop | Out-Null
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction Stop }
    Invoke-Live "Downloading the add-ins  $($Latest.Version)" {
        Invoke-WebRequest -Uri $Latest.Url -OutFile $zip -UseBasicParsing -ErrorAction Stop
        try { Expand-Archive -LiteralPath $zip -DestinationPath $dir -Force -ErrorAction Stop }
        finally { Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue }
    }
    Ok "Downloaded the add-ins  $($Latest.Version)  $script:LiveTime"
    $script:AddinDir = Join-Path $dir 'addins'
    return $script:AddinDir
}
function Clear-Download {
    Remove-Item -LiteralPath (Join-Path $ToolDir 'download') -Recurse -Force -ErrorAction SilentlyContinue
}
function Get-StatusText($a) {
    if (-not (Test-Installed $a)) { return 'not installed' }
    $latest = Get-Latest
    $have = Get-InstalledVersion $a
    $t = "installed $have".Trim()
    if ($latest -and $have -ne $latest.Version) { $t += ', update available' }
    return $t
}

# =====================================================================
#  REGISTRY (Excel loads an add-in at start from an OPEN, OPEN1, ... value)
# =====================================================================
function Get-OpenValues([string]$RegPath) {
    $props = Get-ItemProperty -Path $RegPath -ErrorAction SilentlyContinue
    if (-not $props) { return }
    foreach ($pn in $props.PSObject.Properties.Name) {
        if ($pn -match '^OPEN\d*$') { [pscustomobject]@{ Name = $pn; Data = "$($props.$pn)" } }
    }
}
# File name in an OPEN value: '/R "C:\...\x.xlam"', a quoted or a bare path
function Get-FileLeaf([string]$Data) {
    $file = (($Data.Trim() -replace '^(/[A-Za-z]+\s*)+', '') -replace '\|.*$', '').Trim().Trim('"').Trim()
    if (-not $file) { return '' }
    try { return [IO.Path]::GetFileName($file) } catch { return '' }
}
function New-RegKey([string]$Path) {
    if (Test-Path -LiteralPath $Path) { return }
    New-RegKey ($Path -replace '\\[^\\]+$', '')
    New-Item -Path $Path -ErrorAction Stop | Out-Null
}
function Get-NextOpenName([string]$RegPath) {
    $used = @(Get-OpenValues $RegPath | ForEach-Object { $_.Name })
    if ($used -notcontains 'OPEN') { return 'OPEN' }
    $n = 1
    while ($used -contains "OPEN$n") { $n++ }
    return "OPEN$n"
}
# Renames the OPEN values in order to OPEN, OPEN1, OPEN2, ... with no gap: Excel stops reading at the first gap
function Update-OpenNumbers([string]$RegPath) {
    $vals = @(Get-OpenValues $RegPath | Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) } })
    for ($i = 0; $i -lt $vals.Count; $i++) {
        $want = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
        if ($vals[$i].Name -eq $want) { continue }
        Set-ItemProperty -LiteralPath $RegPath -Name $want -Value $vals[$i].Data -ErrorAction Stop
        Remove-ItemProperty -LiteralPath $RegPath -Name $vals[$i].Name -Force -ErrorAction Stop
    }
}
function Get-ExcelOptionKeys { foreach ($v in $OfficeVersions) { "HKCU:\Software\Microsoft\Office\$v\Excel\Options" } }
function Test-ExcelRegistered([string]$Leaf) {
    foreach ($k in @(Get-ExcelOptionKeys)) {
        foreach ($o in @(Get-OpenValues $k)) { if ((Get-FileLeaf $o.Data) -ieq $Leaf) { return $true } }
    }
    return $false
}
# Adds the OPEN value under the newest Office version on this PC (16.0 when none is found)
function Register-Excel([string]$Dest) {
    if (Test-ExcelRegistered ([IO.Path]::GetFileName($Dest))) { return }
    $keys = @(Get-ExcelOptionKeys)
    $key = $keys[0]
    foreach ($k in $keys) { if (Test-Path -Path ($k -replace '\\[^\\]+$', '')) { $key = $k; break } }
    New-RegKey $key
    # The full path in quotes, as Excel writes it
    Set-ItemProperty -LiteralPath $key -Name (Get-NextOpenName $key) -Value "`"$Dest`"" -ErrorAction Stop
}
function Unregister-Excel([string]$Leaf) {
    foreach ($k in @(Get-ExcelOptionKeys)) {
        $hit = $false
        foreach ($o in @(Get-OpenValues $k)) {
            if ((Get-FileLeaf $o.Data) -ieq $Leaf) {
                Remove-ItemProperty -LiteralPath $k -Name $o.Name -Force -ErrorAction Stop
                $hit = $true
            }
        }
        if ($hit) { Update-OpenNumbers $k }
    }
}
# PowerPoint loads an add-in at start from AddIns\<name>: Path (full path) and AutoLoad = 1
function Get-PptKeys { foreach ($v in $OfficeVersions) { "HKCU:\Software\Microsoft\Office\$v\PowerPoint\AddIns" } }
function Register-Ppt([string]$Dest) {
    $keys = @(Get-PptKeys)
    $root = $keys[0]
    foreach ($k in $keys) { if (Test-Path -Path ($k -replace '\\[^\\]+$', '')) { $root = $k; break } }
    $key = Join-Path $root ([IO.Path]::GetFileNameWithoutExtension($Dest))
    New-RegKey $key
    New-ItemProperty -LiteralPath $key -Name 'Path' -Value $Dest -PropertyType String -Force -ErrorAction Stop | Out-Null
    New-ItemProperty -LiteralPath $key -Name 'AutoLoad' -Value 1 -PropertyType DWord -Force -ErrorAction Stop | Out-Null
}
function Unregister-Ppt([string]$Leaf) {
    foreach ($root in @(Get-PptKeys)) {
        if (-not (Test-Path -Path $root)) { continue }
        foreach ($sub in @(Get-ChildItem -Path $root -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -Path $sub.PSPath -ErrorAction SilentlyContinue
            if ($p.Path -and ((Get-FileLeaf "$($p.Path)") -ieq $Leaf)) { Remove-Item -Path $sub.PSPath -Recurse -Force -ErrorAction Stop }
        }
    }
}
# The add-in folder as a trusted location of the app, in every Office version that has the key
function Add-TrustedLocation($a) {
    $want = (Get-DestDir $a).TrimEnd('\') + '\'
    foreach ($ver in $OfficeVersions) {
        $base = "HKCU:\Software\Microsoft\Office\$ver\$($a.App)\Security\Trusted Locations"
        if (-not (Test-Path -Path $base)) { continue }
        $found = $false
        foreach ($loc in @(Get-ChildItem -Path $base -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -Path $loc.PSPath -ErrorAction SilentlyContinue
            if ($p.Path -and (("$($p.Path)".TrimEnd('\') + '\') -ieq $want)) { $found = $true }
        }
        if ($found) { continue }
        $n = 1
        while (Test-Path -Path "$base\Location$n") { $n++ }
        $k = "$base\Location$n"
        New-Item -Path $k -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $k -Name Path -Value $want -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name AllowSubFolders -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $k -Name Description -Value "$($a.Name) Add-in" -PropertyType String -Force | Out-Null
    }
}
# Removes the trusted location this script added, unless another of these add-ins still uses the folder
function Remove-TrustedLocation($a) {
    $dir = Get-DestDir $a
    foreach ($other in $Addins) {
        if ($other.Name -ne $a.Name -and $other.App -eq $a.App -and (Get-DestDir $other) -eq $dir -and (Test-Installed $other)) { return }
    }
    $want = $dir.TrimEnd('\') + '\'
    $ours = @($Addins | ForEach-Object { "$($_.Name) Add-in" })
    foreach ($ver in $OfficeVersions) {
        $base = "HKCU:\Software\Microsoft\Office\$ver\$($a.App)\Security\Trusted Locations"
        if (-not (Test-Path -Path $base)) { continue }
        foreach ($loc in @(Get-ChildItem -Path $base -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -Path $loc.PSPath -ErrorAction SilentlyContinue
            if ($p.Path -and (("$($p.Path)".TrimEnd('\') + '\') -ieq $want) -and ($ours -contains "$($p.Description)")) {
                Remove-Item -Path $loc.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

# =====================================================================
#  INSTALL / REMOVE
# =====================================================================
function Test-AppRunning($a) { return [bool](Get-Process -Name $a.Process -ErrorAction SilentlyContinue) }

# Waits while the Office app is running; returns 'ok', 'back' or 'quit'
function Wait-AppClosed([string]$Screen, $a) {
    while ($true) {
        if (-not (Test-AppRunning $a)) { return 'ok' }
        Clear-Host
        Write-Banner $Screen
        Warn "Close $($a.App) first, or the change is lost"
        Write-Host ''
        Write-Option '1' 'Retry'
        Write-Option '<' 'Back'
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = Read-MenuKey 'Choose 0-1' '01<' '1'
        if ($k -eq '<') { return 'back' }
        if ($k -eq '0') { return 'quit' }
    }
}

# True when the add-in is in place and set to load
function Install-Addin($a) {
    if (Test-AppRunning $a) { Fail "Close $($a.App) first."; return $false }
    Ok "$($a.App) is closed"
    $latest = Get-Latest
    if (-not $latest) { Fail "Cannot reach GitHub, or the release has no $Package."; return $false }
    $ver = $latest.Version
    $dir = Get-DestDir $a
    $dest = Get-Dest $a
    try {
        $src = Join-Path (Get-AddinDir $latest) $a.File
        if (-not (Test-Path -LiteralPath $src)) { throw "$($a.File) is not in the release" }
    } catch {
        Fail "Download: $($_.Exception.Message)"
        return $false
    }
    try {
        New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        Copy-Item -LiteralPath $src -Destination $dest -Force -ErrorAction Stop
        Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue
        Ok "Copied $($a.File) to $dir"
        # A pack loads after its add-in: Excel puts the group of the last one loaded at the right end of the tab
        if ($a.Parent) { Unregister-Excel $a.File }
        if ($a.App -eq 'Excel') { Register-Excel $dest }
        elseif ($a.App -eq 'PowerPoint') { Register-Ppt $dest }
        Add-TrustedLocation $a
        Ok "Set to load when $($a.App) starts"
    } catch {
        Fail "$($_.Exception.Message)"
        return $false
    }
    Set-InstalledVersion $a $ver
    # Its packs: one that is on is updated too; an older add-in a pack replaces is removed and that pack switched on
    $ok = $true
    foreach ($p in @(Get-Packs $a)) {
        $on = Test-Installed $p
        if (Test-Legacy $p) { if (Remove-Legacy $p) { $on = $true } else { $ok = $false } }
        if ($on -and -not (Install-Addin $p)) { $ok = $false }
    }
    if (-not $a.Parent) { Info "Open $($a.App): $($a.Where)" }
    return $ok
}

# The older add-in a pack replaces (Replaces = its file name): its file in the add-in folder, or an entry that
# loads it at start from any folder
function Test-Legacy($p) {
    if (-not $p.Replaces) { return $false }
    if (Test-Path -LiteralPath (Join-Path (Get-DestDir $p) $p.Replaces)) { return $true }
    return ($p.App -eq 'Excel' -and (Test-ExcelRegistered $p.Replaces))
}
# Deletes that file from the add-in folder and every entry that loads it; a copy kept elsewhere is left alone
function Remove-Legacy($p) {
    try {
        $old = Join-Path (Get-DestDir $p) $p.Replaces
        if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force -ErrorAction Stop }
        if ($p.App -eq 'Excel') { Unregister-Excel $p.Replaces }
        Ok "Removed the old $($p.Replaces) (now the $($p.Label) pack)"
        return $true
    } catch {
        Fail "Could not remove the old $($p.Replaces): $($_.Exception.Message)"
        return $false
    }
}

function Remove-Addin($a) {
    if (Test-AppRunning $a) { Fail "Close $($a.App) first."; return $false }
    try {
        $dest = Get-Dest $a
        $had = Test-Path -LiteralPath $dest
        if ($had) { Remove-Item -LiteralPath $dest -Force -ErrorAction Stop }
        if ($a.App -eq 'Excel') { Unregister-Excel $a.File }
        elseif ($a.App -eq 'PowerPoint') { Unregister-Ppt $a.File }
        Remove-TrustedLocation $a
        Set-InstalledVersion $a ''
        if (Test-Installed $a) { throw "could not delete $dest" }
        if ($had) { Ok "$($a.File) removed" } else { Info "$($a.File) is not installed" }
        return $true
    } catch {
        Fail "$($_.Exception.Message)"
        return $false
    }
}

# What an add-in file found on this PC is: a pack, an old one a pack replaced, or '' (the rest)
function Get-Note([string]$Leaf, [string]$App) {
    foreach ($x in $Addins) {
        if ($x.App -ne $App) { continue }
        if ($x.File -ieq $Leaf) { if ($x.Parent) { return "$($x.Label) pack" } else { return '' } }
        if ($x.Replaces -and $x.Replaces -ieq $Leaf) { return "old, now the $($x.Label) pack" }
    }
    return ''
}
# Add-ins of the app that this user can remove: the files in its add-in folder (Path set), and the entries that
# load an add-in at start from another folder (Path '', From = that folder)
function Get-Removable([string]$App) {
    $exts = $AddinExts[$App]
    $dir = Get-DestDir ([pscustomobject]@{ App = $App })
    $items = @()
    $seen = @{}
    if (Test-Path -LiteralPath $dir) {
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
            if ($exts -notcontains $f.Extension.ToLower()) { continue }
            $seen[$f.Name.ToLower()] = $true
            $items += [pscustomobject]@{ Leaf = $f.Name; Path = $f.FullName; From = ''; App = $App; Note = (Get-Note $f.Name $App) }
        }
    }
    $loaded = @()
    if ($App -eq 'Excel') {
        foreach ($k in @(Get-ExcelOptionKeys)) { foreach ($o in @(Get-OpenValues $k)) { $loaded += $o.Data } }
    } elseif ($App -eq 'PowerPoint') {
        foreach ($root in @(Get-PptKeys)) {
            if (-not (Test-Path -Path $root)) { continue }
            foreach ($sub in @(Get-ChildItem -Path $root -ErrorAction SilentlyContinue)) {
                $p = Get-ItemProperty -Path $sub.PSPath -ErrorAction SilentlyContinue
                if ($p.Path) { $loaded += "$($p.Path)" }
            }
        }
    }
    foreach ($data in $loaded) {
        $leaf = Get-FileLeaf $data
        if (-not $leaf -or $seen.ContainsKey($leaf.ToLower())) { continue }
        $ext = ''
        try { $ext = [IO.Path]::GetExtension($leaf).ToLower() } catch {}
        if ($exts -notcontains $ext) { continue }
        $seen[$leaf.ToLower()] = $true
        $from = ''
        try { $from = [IO.Path]::GetDirectoryName((($data.Trim() -replace '^(/[A-Za-z]+\s*)+', '').Trim().Trim('"'))) } catch {}
        $items += [pscustomobject]@{ Leaf = $leaf; Path = ''; From = "$from"; App = $App; Note = (Get-Note $leaf $App) }
    }
    return $items
}
# Removes one found add-in cleanly: its file in the add-in folder and every entry that loads it at start.
# A file kept in another folder is left there; only its entry goes
function Remove-Found($it) {
    $own = $Addins | Where-Object { $_.App -eq $it.App -and $_.File -ieq $it.Leaf } | Select-Object -First 1
    if ($own) { return (Remove-Addin $own) }
    try {
        if ($it.Path) { Remove-Item -LiteralPath $it.Path -Force -ErrorAction Stop }
        if ($it.App -eq 'Excel') { Unregister-Excel $it.Leaf }
        elseif ($it.App -eq 'PowerPoint') { Unregister-Ppt $it.Leaf }
        Ok "$($it.Leaf) removed"
        return $true
    } catch {
        Fail "$($it.Leaf): $($_.Exception.Message)"
        return $false
    }
}

# =====================================================================
#  MENUS
# =====================================================================
# Remove: a checklist of every add-in of Excel, Word and PowerPoint found on this PC. A key or Space marks one,
# Enter (or Done) removes the marked ones, after asking. Returns 'quit' on Exit
function Show-Remove([string]$Screen) {
    $per = 20; $page = 0; $last = '1'
    $marked = @{}
    $tops = @(Get-Tops)
    while ($true) {
        $items = @(foreach ($a in $tops) { Get-Removable $a.App })
        $pages = [math]::Max(1, [int][math]::Ceiling($items.Count / $per))
        if ($page -ge $pages) { $page = $pages - 1 }
        Clear-Host
        Write-Banner $Screen
        if (-not $items.Count) {
            Info 'No add-ins found on this PC'
            if ((Read-Footer) -eq '0') { return 'quit' }
            return
        }
        # A long list pages: More is the next page, Back the previous one
        $shown = @($items | Select-Object -Skip ($page * $per) -First $per)
        Info "A key marks an add-in. Enter removes the marked ones.$(if ($pages -gt 1) { " Page $($page + 1) of $pages" })"
        Write-Host ''
        $notes = @($shown | ForEach-Object { (@($_.App, $_.Note, $(if (-not $_.Path) { 'other folder' })) | Where-Object { $_ }) -join ', ' })
        $w1 = ($shown | ForEach-Object { $_.Leaf.Length } | Measure-Object -Maximum).Maximum
        $w2 = ($notes | ForEach-Object { $_.Length } | Measure-Object -Maximum).Maximum
        $valid = '0<'
        for ($i = 0; $i -lt $shown.Count; $i++) {
            $state = if ($marked["$($shown[$i].App)|$($shown[$i].Leaf)"]) { 'remove' } else { 'keep' }
            Write-Option "$($RowKeys[$i])" "$($shown[$i].Leaf.PadRight($w1))   $($notes[$i].PadRight($w2))    [$state]"
            $valid += "$($RowKeys[$i])"
        }
        $done = "$($RowKeys[$shown.Count])"
        Write-Option $done 'Done'
        $valid += $done
        if ($page -lt $pages - 1) { Write-Option '>' 'More'; $valid += '>' }
        Write-Option '<' 'Back'
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = Read-MenuKey (Get-MenuRange ($shown.Count + 1)) $valid $last
        if ($k -eq '0') { return 'quit' }
        if ($k -eq '>') { $page++; $last = '1'; continue }
        if ($k -eq '<') {
            if ($page -gt 0 -and -not $script:MenuHome) { $page--; $last = '1'; continue }
            return
        }
        $picked = @($items | Where-Object { $marked["$($_.App)|$($_.Leaf)"] })
        if ($k -ne $done -and -not ($script:MenuEnter -and $picked.Count)) {
            $it = $shown[$RowKeys.IndexOf($k)]
            $id = "$($it.App)|$($it.Leaf)"
            $marked[$id] = -not $marked[$id]
            $last = $k
            continue
        }
        if (-not $picked.Count) { continue }
        $w = 'ok'
        foreach ($a in $tops) {
            if ($w -eq 'ok' -and @($picked | Where-Object { $_.App -eq $a.App }).Count) { $w = Wait-AppClosed $Screen $a }
        }
        if ($w -eq 'quit') { return 'quit' }
        if ($w -eq 'back') { continue }
        Clear-Host
        Write-Banner $Screen
        foreach ($it in $picked) {
            if ($it.Path) { Info $it.Leaf } else { Info "$($it.Leaf): $($it.App) stops loading it, the file stays in $($it.From)" }
        }
        Write-Host ''
        $what = if ($picked.Count -eq 1) { 'this add-in' } else { "these $($picked.Count) add-ins" }
        if (Read-Confirm "Remove $($what)?") {
            $n = 0
            foreach ($it in $picked) { if (Remove-Found $it) { $n++ } }
            if ($picked.Count -gt 1) {
                $msg = "Completed: $n add-in$(if ($n -ne 1) { 's' }) removed$(if ($n -lt $picked.Count) { ", $($picked.Count - $n) failed" })"
                if ($n -eq $picked.Count) { Ok $msg } else { Warn $msg }
            }
        } else { Info 'Nothing removed' }
        $marked = @{}; $last = '1'
        if ((Read-Footer) -eq '0') { return 'quit' }
    }
}

# Packs of an add-in: a key switches that pack on (installs it) or off (removes it). Returns 'quit' on Exit
function Show-Packs($a, [string]$Head) {
    $packs = @(Get-Packs $a)
    $last = ''
    while ($true) {
        Clear-Host
        Write-Banner "$Head > Packs"
        Info 'A key switches a pack on or off'
        Write-Host ''
        $width = ($packs | ForEach-Object { $_.Label.Length } | Measure-Object -Maximum).Maximum
        $keys = ''
        for ($i = 0; $i -lt $packs.Count; $i++) {
            $p = $packs[$i]
            $state = 'off'
            if (Test-Installed $p) { $v = Get-InstalledVersion $p; $state = if ($v) { "on $v" } else { 'on' } }
            Write-Option "$($RowKeys[$i])" ("{0}      [{1}]" -f $p.Label.PadRight($width), $state)
            $keys += "$($RowKeys[$i])"
        }
        Write-Option '<' 'Back'
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = Read-MenuKey (Get-MenuRange $packs.Count) "0<$keys" $last
        if ($k -eq '0') { return 'quit' }
        if ($k -eq '<') { return }
        $last = $k
        $p = $packs[$RowKeys.IndexOf($k)]
        $screen = "$Head > Packs > $($p.Label)"
        $w = Wait-AppClosed $screen $p
        if ($w -eq 'quit') { return 'quit' }
        if ($w -eq 'back') { continue }
        Clear-Host
        Write-Banner $screen
        if (Test-Installed $p) { [void](Remove-Addin $p) } else { [void](Install-Addin $p) }
        if ((Read-Footer) -eq '0') { return 'quit' }
    }
}

# Installs or updates every add-in. Returns 'quit' on Exit
function Install-All([string]$Screen) {
    $tops = @(Get-Tops)
    foreach ($a in $tops) {
        $w = Wait-AppClosed $Screen $a
        if ($w -ne 'ok') { return $w }
    }
    Clear-Host
    Write-Banner $Screen
    $n = 0
    foreach ($a in $tops) {
        Say "  $($a.Name)" 'White'
        if (Install-Addin $a) { $n++ }
        Write-Host ''
    }
    $msg = "Completed: $n add-in$(if ($n -ne 1) { 's' }) installed$(if ($n -lt $tops.Count) { ", $($tops.Count - $n) failed" })"
    if ($n -eq $tops.Count) { Ok $msg } else { Warn $msg }
    if ((Read-Footer) -eq '0') { return 'quit' }
}

# Menu of one add-in. Returns 'quit' when Exit was chosen
function Show-Addin($a) {
    $last = '1'
    $head = "$Title > $($a.Name)"
    $packs = @(Get-Packs $a)
    while ($true) {
        $installed = Test-Installed $a
        $latest = Get-Latest
        $verb = if ($installed) { 'Update' } else { 'Install' }
        Clear-Host
        Write-Banner $head
        Info "$($a.App): $(Get-StatusText $a)"
        Write-Host ''
        # Rows in order; the key is the row number
        $rows = @('install')
        if ($packs.Count) { $rows += 'packs' }
        $keys = '0'
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $key = "$($i + 1)"; $keys += $key
            switch ($rows[$i]) {
                'install' { Write-Option $key ("$($verb.PadRight(7))$(if ($latest) { "      [$($latest.Version)]" })").TrimEnd() }
                'packs'   {
                    $on = @($packs | Where-Object { Test-Installed $_ } | ForEach-Object { $_.Label })
                    Write-Option $key "$('Packs'.PadRight(7))      [$(if ($on.Count) { $on -join ', ' } else { 'none' })]"
                }
            }
        }
        Write-Option '<' 'Back'; $keys += '<'
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = Read-MenuKey "Choose 0-$($rows.Count)" $keys $last
        if ($k -eq '0') { return 'quit' }
        if ($k -eq '<') { return }
        $what = $rows[[int]$k - 1]
        $last = $k
        if ($what -eq 'packs') {
            if ((Show-Packs $a $head) -eq 'quit') { return 'quit' }
            continue
        }
        $screen = "$head > $verb"
        $w = Wait-AppClosed $screen $a
        if ($w -eq 'quit') { return 'quit' }
        if ($w -eq 'back') { continue }
        Clear-Host
        Write-Banner $screen
        [void](Install-Addin $a)
        if ((Read-Footer) -eq '0') { return 'quit' }
    }
}

if ($Product) {
    # Removing all takes the packs too; installing an add-in brings the packs that are on
    $list = @(if ($Product -ieq 'all') { if ($Action -ieq 'remove') { $Addins } else { Get-Tops } } else { $Addins | Where-Object { $_.Name -ieq $Product } })
    if (-not $list.Count) { Fail "Unknown add-in '$Product'. Use: all, $(($Addins | ForEach-Object { $_.Name }) -join ', ')" }
    elseif ($Action -ieq 'remove') { foreach ($a in $list) { [void](Remove-Addin $a) } }
    elseif ($Action -ieq 'install' -or $Action -ieq 'update') { foreach ($a in $list) { [void](Install-Addin $a) } }
    else { Fail "Unknown action '$Action'. Use: install, remove" }
} else {
    try { $Host.UI.RawUI.WindowTitle = 'officeUI Setup' } catch {}
    $last = ''
    # Main menu
    while ($true) {
        Clear-Host
        Write-Banner $Title $Version
        $r = Get-Release
        if ($r) { Info "Latest release: $($r.tag_name)" } else { Warn 'Cannot reach GitHub: Remove works, installing does not' }
        Write-Host ''
        $tops = @(Get-Tops)
        $verb = if (@($tops | Where-Object { -not (Test-Installed $_) }).Count) { 'Install all' } else { 'Update all' }
        # One column of states, clear of the longest label
        $width = (@($tops | ForEach-Object { $_.Name.Length }) + $verb.Length | Measure-Object -Maximum).Maximum
        $all = "$($tops.Count + 1)"; $rem = "$($tops.Count + 2)"
        for ($i = 0; $i -lt $tops.Count; $i++) {
            Write-Option "$($i + 1)" ("{0}      [{1}]" -f $tops[$i].Name.PadRight($width), (Get-StatusText $tops[$i]))
        }
        Write-Option $all $verb
        Write-Option $rem 'Remove'
        Write-Option '0' 'Exit'
        Write-Host ''
        $choice = Read-MenuKey "Choose 0-$rem" '0123456789'.Substring(0, [int]$rem + 1) $last
        if ($choice -eq '0') { break }
        $last = $choice
        $result = if ($choice -eq $all) { Install-All "$Title > $verb" } elseif ($choice -eq $rem) { Show-Remove "$Title > Remove" } else { Show-Addin $tops[[int]$choice - 1] }
        if (@($result) -contains 'quit') { break }
    }
}
Clear-Download
