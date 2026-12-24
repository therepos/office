# Compile check for the add-ins in this repository. Run it on a Windows PC that has Office.
# It downloads the sources of a branch, loads every .bas/.cls/.frm of an add-in into a throwaway copy
# of it, runs the VBA editor's "Compile VBAProject" and reports PASS or the failing line.
# Nothing is saved, installed or changed; the copy is deleted afterwards.
#
# Usage (paste into PowerShell):
#   irm https://raw.githubusercontent.com/therepos/office/main/scripts/compile-check.ps1 | iex
# Another branch, some add-ins only, or a local checkout instead of a download:
#   & ([scriptblock]::Create((irm https://raw.githubusercontent.com/therepos/office/main/scripts/compile-check.ps1))) -Branch my-branch -Product excelUI, wordUI
#   .\scripts\compile-check.ps1 -Path .
#
# Needs, once per Office app: File > Options > Trust Center > Trust Center Settings > Macro Settings >
# "Trust access to the VBA project object model". An add-in whose Office app is not installed fails.
# -Unattended (automatic when CI=true) keeps the app hidden and gives up after -TimeoutSeconds.
param(
    [string]$Branch = "main",
    [string]$Path = "",
    [string[]]$Product = @(),
    [switch]$Unattended,
    [int]$TimeoutSeconds = 120
)

& {
    param($Branch, $Path, $Product, $Unattended, $TimeoutSeconds)
    $ErrorActionPreference = "Stop"
    $ProgressPreference = "SilentlyContinue"

    # ---- What this repository builds ------------------------------------------
    # Each pack folder under excelUI/packs is added as "excelUI-<pack>" once the sources are there.
    $repo = "therepos/office"
    $targets = @(
        @{ Name = "excelUI"; App = "Excel"; Src = "excelUI"; Shell = "excelUI/excelUI.xlam" },
        @{ Name = "wordUI"; App = "Word"; Src = "wordUI"; Shell = "wordUI/wordUI.dotm" },
        @{ Name = "deckUI"; App = "PowerPoint"; Src = "deckUI"; Shell = "deckUI/deckUI.pptm" }
    )
    $packRoot = "excelUI/packs"
    # ---------------------------------------------------------------------------

    $procNames = @{ Excel = "EXCEL"; Word = "WINWORD"; PowerPoint = "POWERPNT" }
    if ($env:CI -eq "true") { $Unattended = $true }
    $ctStd = 1; $ctClass = 2; $ctForm = 3; $ctDocument = 100

    function Read-Modules($dir) {
        $files = @(Get-ChildItem -Path $dir -File | Where-Object { ".bas", ".cls", ".frm" -contains $_.Extension } | Sort-Object Name)
        if ($files.Count -eq 0) { throw "No .bas/.cls/.frm files in $dir" }
        $mods = @()
        foreach ($f in $files) {
            $text = [IO.File]::ReadAllText($f.FullName, (New-Object Text.UTF8Encoding($false)))
            $name = [regex]::Match($text, '(?m)^Attribute\s+VB_Name\s*=\s*"([^"]+)"').Groups[1].Value
            if (-not $name) { $name = $f.BaseName -replace '\W', '' }
            if ($f.Extension -ieq ".frm") { $kind = "form" }
            elseif ($text -match '(?m)^Attribute\s+VB_Base') { $kind = "doc" }
            elseif ($f.Extension -ieq ".cls") { $kind = "class" }
            else { $kind = "std" }
            $all = @($text -split "`r`n|`n|`r")
            $first = 0                                   # a form's code starts after its header
            if ($kind -eq "form") { while ($all[$first] -notmatch '^Attribute VB_') { $first++ } }
            $keep = @($all | Select-Object -Skip $first | Where-Object { $_ -notmatch '^Attribute VB_' })
            $mods += New-Object psobject -Property @{
                Name = $name; Kind = $kind; File = $f.Name
                Offset = ($all.Count - $keep.Count)      # header and Attribute lines the editor does not show
                Code = (($keep -join "`r`n").TrimEnd())
            }
        }
        return , $mods
    }

    function Test-Target($t, $root) {
        $srcDir = Join-Path $root $t.Src
        $shell = Join-Path $root $t.Shell
        if (-not (Test-Path $srcDir)) { throw "Source folder not found: $srcDir" }
        if (-not (Test-Path $shell)) { throw "Add-in not found: $shell" }
        $mods = Read-Modules $srcDir
        $app = $t.App
        $procName = $procNames[$app]
        $work = Join-Path $temp ($t.Name + "-check-" + [guid]::NewGuid().ToString("N").Substring(0, 8) + [IO.Path]::GetExtension($shell))
        Copy-Item $shell $work

        $before = @(Get-Process $procName -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        $office = New-Object -ComObject "$app.Application"
        Start-Sleep -Milliseconds 500
        $mine = @(Get-Process $procName -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })

        # PowerPoint has one instance only: when it was already open it is the person's, and is left running
        $shared = ($app -eq "PowerPoint" -and $before.Count -gt 0)
        $doc = $null
        $failed = $true
        $detail = ""
        try {
            if ($app -eq "Excel") { $office.Visible = $false; $office.DisplayAlerts = $false }
            elseif ($app -eq "Word") { $office.Visible = $false; $office.DisplayAlerts = 0 }
            elseif (-not $shared) { try { $office.DisplayAlerts = 1 } catch {} }
            if (-not $shared) { try { $office.AutomationSecurity = 3 } catch {} }     # do not run the add-in's own macros
            if ($app -eq "Excel") { $doc = $office.Workbooks.Open($work, 0, $false) }
            elseif ($app -eq "Word") { $doc = $office.Documents.Open($work, $false, $false, $false) }
            else { $doc = $office.Presentations.Open($work, 0, 0, 0) }     # no window
            try { $proj = $doc.VBProject; [void]$proj.VBComponents.Count } catch {
                throw "Cannot reach the VBA project. In ${app}: File > Options > Trust Center > Trust Center Settings > Macro Settings > tick 'Trust access to the VBA project object model', then run this again."
            }

            # Make the project hold exactly the source modules (document modules stay).
            $want = @{}
            foreach ($m in $mods) { $want[$m.Name] = $true }
            $stale = @()
            foreach ($c in $proj.VBComponents) {
                if (($ctStd, $ctClass, $ctForm -contains $c.Type) -and -not $want.ContainsKey($c.Name)) { $stale += $c }
            }
            foreach ($c in $stale) { $proj.VBComponents.Remove($c) }
            foreach ($m in $mods) {
                $comp = $null
                foreach ($c in $proj.VBComponents) { if ($c.Name -ieq $m.Name) { $comp = $c } }
                if ($m.Kind -eq "doc") {
                    if (-not $comp -or $comp.Type -ne $ctDocument) { throw "Document module '$($m.Name)' ($($m.File)) is not in $($t.Shell)." }
                } else {
                    $wantType = @{ class = $ctClass; form = $ctForm; std = $ctStd }[$m.Kind]
                    if ($comp -and $comp.Type -ne $wantType) { $proj.VBComponents.Remove($comp); $comp = $null }
                    if (-not $comp) {
                        $comp = $proj.VBComponents.Add($wantType)
                        $comp.Name = $m.Name
                    }
                }
                $cm = $comp.CodeModule
                if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
                if ($m.Code) { $cm.AddFromString($m.Code) }
            }

            # Compile. A compile error opens a message box: shown to the person, or,
            # when unattended, ended by a watchdog that closes the hidden application.
            $vbe = $office.VBE
            try { $vbe.ActiveVBProject = $proj } catch {}
            $compile = $vbe.CommandBars.FindControl(1, 578)
            if (-not $compile) { throw "Could not find the VBA editor's Compile command." }
            $watchdog = $null
            if ($Unattended) {
                $watchdog = Start-Job -ArgumentList $TimeoutSeconds, $mine -ScriptBlock {
                    param($s, $ids)
                    Start-Sleep -Seconds $s
                    foreach ($id in $ids) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
                }
            } else {
                try { if ($app -eq "PowerPoint") { $office.Visible = -1 } else { $office.Visible = $true } } catch {}
                try { $vbe.MainWindow.Visible = $true } catch {}
                Write-Host "  Compiling $($mods.Count) modules. If $app shows a 'Compile error' box, read it and click OK."
            }
            try {
                if ($compile.Enabled) { $compile.Execute() }
                $failed = [bool]$compile.Enabled
            } catch {
                $failed = $true
                $detail = "no answer from $app within $TimeoutSeconds s (a compile error box was open)"
            } finally {
                if ($watchdog) {
                    Stop-Job $watchdog -ErrorAction SilentlyContinue
                    Remove-Job $watchdog -Force -ErrorAction SilentlyContinue
                }
            }

            if ($failed -and -not $detail) {
                $detail = "compile error"
                try {
                    $pane = $vbe.ActiveCodePane
                    $sl = 0; $sc = 0; $el = 0; $ec = 0
                    $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
                    $modName = $pane.CodeModule.Parent.Name
                    $lineText = ([string]$pane.CodeModule.Lines($sl, 1)).Trim()
                    $hit = $mods | Where-Object { $_.Name -ieq $modName } | Select-Object -First 1
                    if ($hit) { $detail = "$($t.Src)/$($hit.File) line $($sl + $hit.Offset): $lineText" }
                    else { $detail = "module $modName line ${sl}: $lineText" }
                } catch {}
                if (-not $Unattended) {
                    Write-Host "  FAIL $detail" -ForegroundColor Red
                    [void](Read-Host "  The line is highlighted in the VBA editor. Press Enter here to close $app")
                }
            }
        } finally {
            try {
                if ($doc) {
                    if ($app -eq "Excel") { $doc.Close($false) }
                    elseif ($app -eq "Word") { $doc.Close(0) }
                    else { $doc.Saved = -1; $doc.Close() }
                }
            } catch {}
            try { if ($app -eq "Word") { $office.Quit(0) } elseif (-not $shared) { $office.Quit() } } catch {}
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($office) } catch {}
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            Start-Sleep -Seconds 2
            foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
        }
        return New-Object psobject -Property @{ Name = $t.Name; Passed = (-not $failed); Detail = $detail; Count = $mods.Count }
    }

    $temp = Join-Path ([IO.Path]::GetTempPath()) ("compile-check-" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $temp | Out-Null
    $results = @()
    try {
        if ($Path) {
            $root = (Resolve-Path $Path).Path
            Write-Host "Checking the sources in $root"
        } else {
            Write-Host "Downloading $repo ($Branch) ..."
            try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
            $zip = Join-Path $temp "src.zip"
            Invoke-WebRequest -Uri "https://codeload.github.com/$repo/zip/refs/heads/$Branch" -OutFile $zip -UseBasicParsing
            Expand-Archive -Path $zip -DestinationPath (Join-Path $temp "src")
            $root = (Get-ChildItem (Join-Path $temp "src") -Directory | Select-Object -First 1).FullName
        }
        $packDir = Join-Path $root $packRoot
        if (Test-Path $packDir) {
            foreach ($d in @(Get-ChildItem -Path $packDir -Directory | Sort-Object Name)) {
                $targets += @{ Name = "excelUI-$($d.Name)"; App = "Excel"; Src = "$packRoot/$($d.Name)"; Shell = "$packRoot/$($d.Name)/excelUI-$($d.Name).xlam" }
            }
        }
        $todo = @($targets | Where-Object { $Product.Count -eq 0 -or $Product -contains $_.Name })
        if ($todo.Count -eq 0) { throw "Nothing to check. Products: $(($targets | ForEach-Object { $_.Name }) -join ', ')" }
        foreach ($t in $todo) {
            Write-Host "$($t.Name) ($($t.App)):"
            try { $results += Test-Target $t $root }
            catch { $results += New-Object psobject -Property @{ Name = $t.Name; Passed = $false; Detail = $_.Exception.Message; Count = 0 } }
        }
    } finally {
        Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue
    }

    Write-Host ""
    foreach ($r in $results) {
        if ($r.Passed) { Write-Host "PASS  $($r.Name): $($r.Count) modules compile" -ForegroundColor Green }
        else { Write-Host "FAIL  $($r.Name): $($r.Detail)" -ForegroundColor Red }
    }
    $bad = @($results | Where-Object { -not $_.Passed })
    if ($bad.Count -gt 0 -and $Unattended) { throw "Compile check failed: $(($bad | ForEach-Object { $_.Name }) -join ', ')" }
} -Branch $Branch -Path $Path -Product $Product -Unattended ([bool]$Unattended) -TimeoutSeconds $TimeoutSeconds
