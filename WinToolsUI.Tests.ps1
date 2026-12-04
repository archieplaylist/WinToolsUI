$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path $PSScriptRoot 'WinToolsUI.ps1'
$passed = 0
$failed = 0

function Assert-Test {
    param([string]$Name, [scriptblock]$Check)
    try {
        $ok = & $Check
        if ($ok) {
            Write-Host "[PASS] $Name" -ForegroundColor Green
            $script:passed++
        } else {
            Write-Host "[FAIL] $Name" -ForegroundColor Red
            $script:failed++
        }
    } catch {
        Write-Host "[FAIL] $Name -> $($_.Exception.Message)" -ForegroundColor Red
        $script:failed++
    }
}

Write-Host "=== WinToolsUI Optimize & Customize Verification Suite ===" -ForegroundColor Cyan

# 1. PowerShell 5.1 AST Syntax Check
$tokens = $null
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
Assert-Test "PowerShell AST parses WinToolsUI.ps1 with zero syntax errors" {
    if ($parseErrors.Count -gt 0) {
        $parseErrors | ForEach-Object { Write-Host "  Line $($_.Extent.StartLineNumber): $($_.Message)" -ForegroundColor Yellow }
        return $false
    }
    return $true
}

# 2. Extract and load pure helper functions (everything before '#region Bootstrap & Pre-Flight Checks')
$rawScript = [System.IO.File]::ReadAllText($scriptPath, [System.Text.Encoding]::UTF8)
$splitMarker = '#region Bootstrap & Pre-Flight Checks'
$idx = $rawScript.IndexOf($splitMarker)
if ($idx -lt 0) { throw "Could not locate '$splitMarker' in WinToolsUI.ps1" }
$pureCode = $rawScript.Substring(0, $idx)
Invoke-Expression $pureCode

# 3. Headless WPF XAML Load & Control Name Verification
Assert-Test "WPF XAML parses cleanly and contains all Optimize tab controls" {
    Add-Type -AssemblyName PresentationFramework
    $xamlMatch = [regex]::Match($rawScript, '\[xml\]\$xaml\s*=\s*@"\s*([\s\S]*?)\r?\n"@')
    if (-not $xamlMatch.Success) { throw "Could not locate XAML block in WinToolsUI.ps1" }
    [xml]$xamlXml = $xamlMatch.Groups[1].Value
    $reader = New-Object System.Xml.XmlNodeReader $xamlXml
    $win = [Windows.Markup.XamlReader]::Load($reader)
    $requiredNames = @(
        'OptimizeSearchBox','OptimizeSearchClearBtn','OptimizeFilterCombo',
        'BtnOptExport','BtnOptImport','BtnOptRestartExplorer',
        'BtnOptWinhanceRec','BtnOptResetCat','BtnPrivacyMinimal','BtnPrivacyStandard','BtnPrivacyMaximal',
        'OptimizeAdminWarning','OptimizeSidebarPanel','OptimizeCatTitle','OptimizeCatDesc','OptimizeCatCount',
        'OptimizeSettingsScroll','OptimizeSettingsPanel','OptimizePendingLabel',
        'CreateRestorePointOptimizeCheck','DiscardOptimizeBtn','RefreshOptimizeBtn','ApplyOptimizeBtn',
        'InstalledFilterCombo','SyncNativePinCheck','HoldToggleBtn','InstalledMenuHoldToggle','WindowsAppsMenuHoldToggle'
    )
    foreach ($n in $requiredNames) {
        if ($null -eq $win.FindName($n)) { throw "Missing XAML control: $n" }
    }
    return $true
}

# 4. Catalog Integrity Tests
$cat = Get-OptimizeCatalog -ForceReload
Assert-Test "Catalog loads 507 settings (493 Winhance v26.11.27 + 14 O&O) with zero duplicate IDs" {
    ($cat.Version -eq '26.11.27') -and ($cat.Settings.Count -eq 507) -and ($cat.ById.Count -eq 507)
}

Assert-Test "All 12 Optimize & Customize categories are populated" {
    $cats = Get-OptimizeCategoryDefinitions
    if ($cats.Count -ne 12) { return $false }
    foreach ($c in $cats) {
        if (-not $cat.ByFeature.ContainsKey($c.Id) -or $cat.ByFeature[$c.Id].Count -eq 0) {
            throw "Empty category: $($c.Id)"
        }
    }
    return $true
}

Assert-Test "All 14 preserved WinToolsUI O&O privacy settings exist in catalog" {
    $ooIds = @(
        'oo-app-camera','oo-app-mic','oo-app-account-info','oo-app-contacts',
        'oo-app-calendar','oo-app-email','oo-app-call-history','oo-app-tasks',
        'oo-app-messages','oo-defender-telemetry','oo-smartscreen','oo-ceip',
        'oo-handwriting','oo-edge-search-ads'
    )
    foreach ($id in $ooIds) {
        if (-not $cat.ById.ContainsKey($id)) { throw "Missing O&O setting: $id" }
    }
    return $true
}

# 5. OS Build Availability & Win10/Win11 Matrix Resolution
Assert-Test "OS matrix resolution selects m10 on Win10 (19045) and m on Win11 (26100)" {
    $withWin10 = $cat.Settings | Where-Object { $null -ne (Get-OptProp $_ 'm10') } | Select-Object -First 1
    if ($null -eq $withWin10) { return $false }
    $m10 = Resolve-OptimizeSettingMatrix -Setting $withWin10 -Build 19045
    $m11 = Resolve-OptimizeSettingMatrix -Setting $withWin10 -Build 26100
    return ([object]::ReferenceEquals($m10, (Get-OptProp $withWin10 'm10')) -and [object]::ReferenceEquals($m11, (Get-OptProp $withWin10 'm')))
}

# 6. Registry Path Conversion, Cell Parsing & Value Comparers
Assert-Test "ConvertTo-PSRegistryPath normalizes HKCU/HKLM/HKCR/HKU paths" {
    (ConvertTo-PSRegistryPath 'HKEY_CURRENT_USER\Software\Test') -eq 'HKCU:\Software\Test' -and
    (ConvertTo-PSRegistryPath 'HKEY_LOCAL_MACHINE\SYSTEM\Test') -eq 'HKLM:\SYSTEM\Test' -and
    (ConvertTo-PSRegistryPath 'HKEY_CLASSES_ROOT\*\shell') -eq 'Registry::HKEY_CLASSES_ROOT\*\shell'
}

Assert-Test "Parse-OptimizeCellSpec & Compare-OptimizeRegistryValue handle DWord, -1/0xFFFFFFFF, Binary, Delete, and (or not set)" {
    $s1 = Parse-OptimizeCellSpec '1 (or not set)'
    $s2 = Parse-OptimizeCellSpec 'deletes value'
    $s3 = Parse-OptimizeCellSpec 'deletes key'
    $s4 = Parse-OptimizeCellSpec '4294967295'
    $s5 = Parse-OptimizeCellSpec '01 0A FF'

    $ok1 = Compare-OptimizeRegistryValue -ActualValue $null -ValueExists $false -KeyExists $true -ValueType 'DWord' -Spec $s1
    $ok2 = Compare-OptimizeRegistryValue -ActualValue $null -ValueExists $false -KeyExists $true -ValueType 'DWord' -Spec $s2
    $ok3 = Compare-OptimizeRegistryValue -ActualValue $null -ValueExists $false -KeyExists $false -ValueType 'None' -Spec $s3
    $ok4 = Compare-OptimizeRegistryValue -ActualValue (-1) -ValueExists $true -KeyExists $true -ValueType 'DWord' -Spec $s4
    $ok5 = Compare-OptimizeRegistryValue -ActualValue ([byte[]]@(0x01,0x0A,0xFF)) -ValueExists $true -KeyExists $true -ValueType 'Binary' -Spec $s5
    return ($ok1 -and $ok2 -and $ok3 -and $ok4 -and $ok5)
}

# 7. Diff-Only Plan Verification (Bug #1 Regression Test)
Assert-Test "Get-OptimizeDiffPlan emits ONLY modified settings and ignores unchanged ones" {
    $cur = @{ 'theme-mode-apps' = 'Off'; 'theme-mode-system' = 'Off'; 'privacy-diagnostics' = 'Off' }
    $pend = @{ 'theme-mode-apps' = 'Off'; 'theme-mode-system' = 'On' }
    $plan = Get-OptimizeDiffPlan -CurrentStates $cur -PendingChanges $pend -Build 22631
    return ($plan.Count -eq 1 -and $plan[0].Id -eq 'theme-mode-system' -and $plan[0].NewValue -eq 'On')
}

# 8. Privacy Templates Integrity
Assert-Test "Privacy Templates (Minimal, Standard, Maximal) reference valid catalog IDs and options" {
    foreach ($tplName in @('Minimal', 'Standard', 'Maximal')) {
        $tpl = Get-OptimizePrivacyTemplateIds -Template $tplName
        if ($tpl.Count -lt 10) { throw "Template $tplName too small ($($tpl.Count))" }
        foreach ($k in $tpl.Keys) {
            if (-not $cat.ById.ContainsKey($k)) { throw "Template $tplName references unknown ID: $k" }
        }
    }
    return $true
}

# 9. Job Conflict Group Verification
Assert-Test "ScanOptimizeStates runs in 'None' conflict group (non-blocking)" {
    (Get-JobConflictGroup -Action 'ScanOptimizeStates') -eq 'None'
}

# 10. Live Read-Only State Detection Smoke Test
Assert-Test "Live read-only state detection works across Registry, PowerPlan, and ScheduledTask" {
    $pCache = Get-ActivePowerSettingsCache
    $tCache = Get-ScheduledTasksStateCache -TaskPaths $cat.TaskPaths
    $stTheme = Get-OptimizeSettingState -Setting $cat.ById['theme-mode-apps'] -PowerCache $pCache -TaskCache $tCache
    $stPlan  = Get-OptimizeSettingState -Setting $cat.ById['power-plan-selection'] -PowerCache $pCache -TaskCache $tCache
    return ($null -ne $stTheme -and $null -ne $stPlan)
}

# 11. Performance & Memory Hygiene Assertions
Assert-Test "Fast JavaScriptSerializer catalog load completes in <250 ms" {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $null = Get-OptimizeCatalog -ForceReload
    $sw.Stop()
    Write-Host "  (Catalog load: $($sw.ElapsedMilliseconds) ms)" -ForegroundColor DarkGray
    return ($sw.ElapsedMilliseconds -lt 250)
}

Assert-Test "Direct .NET Registry scan of Privacy category (111 settings) completes in <2000 ms" {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $b = Get-WindowsBuildNumber
    foreach ($s in @($cat.ByFeature['Privacy'])) {
        if (Test-OptimizeSettingAvailable -Setting $s -Build $b) {
            $null = Get-OptimizeSettingState -Setting $s -Build $b
        }
    }
    $sw.Stop()
    Write-Host "  (Privacy category scan: $($sw.ElapsedMilliseconds) ms)" -ForegroundColor DarkGray
    return ($sw.ElapsedMilliseconds -lt 2000)
}

Assert-Test "Optimize scanning never imports heavy ScheduledTasks or CimCmdlets modules" {
    $loaded = @(Get-Module | Select-Object -ExpandProperty Name)
    return (-not ($loaded -contains 'ScheduledTasks') -and -not ($loaded -contains 'CimCmdlets'))
}

# 12. App Update Hold Feature Tests
Assert-Test "Get-HeldAppsConfig & Save-HeldAppsConfig round-trip and handle missing/corrupt files" {
    $tmpDir = Join-Path $env:TEMP ("wintoolsui_hold_test_" + [Guid]::NewGuid().ToString('N'))
    $tmpPath = Join-Path $tmpDir 'held-apps.json'
    try {
        $missing = Get-HeldAppsConfig -Path $tmpPath
        if ($missing.SyncNativePin -ne $false -or $missing.HeldApps.Count -ne 0) { return $false }

        $cfgToSave = [PSCustomObject]@{
            Version       = 1
            SyncNativePin = $true
            HeldApps      = @(
                [PSCustomObject]@{ Id = 'Mozilla.Firefox'; Manager = 'Winget'; Name = 'Mozilla Firefox'; HeldAt = '2026-12-04T00:00:00Z' }
            )
        }
        Save-HeldAppsConfig -Config $cfgToSave -Path $tmpPath | Out-Null
        $loaded = Get-HeldAppsConfig -Path $tmpPath
        $okRoundTrip = ($loaded.SyncNativePin -eq $true -and $loaded.HeldApps.Count -eq 1 -and $loaded.HeldApps[0].Id -eq 'Mozilla.Firefox' -and $loaded.HeldApps[0].Manager -eq 'Winget')

        [System.IO.File]::WriteAllText($tmpPath, '{not-valid-json', [System.Text.UTF8Encoding]::new($false))
        $corrupt = Get-HeldAppsConfig -Path $tmpPath
        $okCorrupt = ($corrupt.SyncNativePin -eq $false -and $corrupt.HeldApps.Count -eq 0)

        return ($okRoundTrip -and $okCorrupt)
    } finally {
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

Assert-Test "ConvertFrom-WingetPinOutput parses pinned packages and handles empty output" {
    $emptyPins = ConvertFrom-WingetPinOutput @("There are no pins configured.")
    if ($emptyPins.Count -ne 0) { return $false }

    $raw = @(
        "Name            Id               Version  Source Pin type"
        "---------------------------------------------------------"
        "Mozilla Firefox Mozilla.Firefox  125.0    winget Pinning"
        "7-Zip           7zip.7zip        24.05    winget Blocking"
    )
    $pins = ConvertFrom-WingetPinOutput $raw
    return ($pins.Count -eq 2 -and $pins['mozilla.firefox'] -eq 'Pinning' -and $pins['7zip.7zip'] -eq 'Blocking')
}

Assert-Test "ConvertFrom-ChocoPinOutput parses choco pin list -r lines" {
    $raw = @(
        "git|2.45.0"
        "nodejs|20.12.2"
        ""
        "NotAPinLine"
    )
    $pins = ConvertFrom-ChocoPinOutput $raw
    return ($pins.Count -eq 2 -and $pins['git'] -eq '2.45.0' -and $pins['nodejs'] -eq '20.12.2')
}

Assert-Test "Apply-HeldStateToApps sets Held, Pinned (Native), and Held + Pinned statuses accurately" {
    $apps = @(
        [PSCustomObject]@{ Name = 'Firefox'; Id = 'Mozilla.Firefox'; Manager = 'Winget'; HasUpdate = $true; IsPinnedNative = $false }
        [PSCustomObject]@{ Name = '7-Zip';   Id = '7zip.7zip';       Manager = 'Winget'; HasUpdate = $true; IsPinnedNative = $false }
        [PSCustomObject]@{ Name = 'Git';     Id = 'git';             Manager = 'Chocolatey'; HasUpdate = $true; IsPinnedNative = $false }
        [PSCustomObject]@{ Name = 'VLC';     Id = 'VideoLAN.VLC';    Manager = 'Winget'; HasUpdate = $false; IsPinnedNative = $false }
    )
    $cfg = [PSCustomObject]@{
        Version       = 1
        SyncNativePin = $false
        HeldApps      = @(
            [PSCustomObject]@{ Id = 'Mozilla.Firefox'; Manager = 'Winget'; Name = 'Firefox'; HeldAt = '' }
            [PSCustomObject]@{ Id = 'git'; Manager = 'Chocolatey'; Name = 'Git'; HeldAt = '' }
        )
    }
    $wPins = @{ '7zip.7zip' = 'Pinning' }
    $cPins = @{ 'git' = '2.45.0' }

    Apply-HeldStateToApps -Apps $apps -HeldConfig $cfg -NativeWingetPins $wPins -NativeChocoPins $cPins | Out-Null
    return (
        $apps[0].IsHeld -eq $true  -and $apps[0].HoldStatus -eq 'Held' -and
        $apps[1].IsHeld -eq $true  -and $apps[1].HoldStatus -eq 'Pinned (Native)' -and
        $apps[2].IsHeld -eq $true  -and $apps[2].HoldStatus -eq 'Held + Pinned' -and
        $apps[3].IsHeld -eq $false -and $apps[3].HoldStatus -eq ''
    )
}

Assert-Test "Resolve-UpdateTargets skips held and natively pinned apps for Update Selected and Update All" {
    $apps = @(
        [PSCustomObject]@{ Name = 'Firefox'; Id = 'Mozilla.Firefox'; Manager = 'Winget'; HasUpdate = $true;  IsHeld = $true }
        [PSCustomObject]@{ Name = 'Chrome';  Id = 'Google.Chrome';   Manager = 'Winget'; HasUpdate = $true;  IsHeld = $false }
        [PSCustomObject]@{ Name = 'VLC';     Id = 'VideoLAN.VLC';    Manager = 'Winget'; HasUpdate = $false; IsHeld = $false }
    )
    $resAll = Resolve-UpdateTargets -Candidates $apps -RequireHasUpdate
    $resSel = Resolve-UpdateTargets -Candidates @($apps[0], $apps[1])
    $resOnlyHeld = Resolve-UpdateTargets -Candidates @($apps[0])

    return (
        $resAll.Updatable.Count -eq 1 -and $resAll.Updatable[0].Id -eq 'Google.Chrome' -and $resAll.SkippedHeld.Count -eq 1 -and
        $resSel.Updatable.Count -eq 1 -and $resSel.SkippedHeld.Count -eq 1 -and
        $resOnlyHeld.Updatable.Count -eq 0 -and $resOnlyHeld.SkippedHeld.Count -eq 1
    )
}

Assert-Test "Get-FilteredInstalledApps filters by All, Updates, Held and search text" {
    $apps = @(
        [PSCustomObject]@{ Name = 'Mozilla Firefox'; Id = 'Mozilla.Firefox'; HasUpdate = $true;  IsHeld = $true }
        [PSCustomObject]@{ Name = 'Google Chrome';   Id = 'Google.Chrome';   HasUpdate = $true;  IsHeld = $false }
        [PSCustomObject]@{ Name = 'VLC Player';      Id = 'VideoLAN.VLC';    HasUpdate = $false; IsHeld = $false }
    )
    $all = Get-FilteredInstalledApps -Apps $apps -FilterMode 'All'
    $upd = Get-FilteredInstalledApps -Apps $apps -FilterMode 'Updates'
    $hld = Get-FilteredInstalledApps -Apps $apps -FilterMode 'Held'
    $src = Get-FilteredInstalledApps -Apps $apps -FilterMode 'Updates' -SearchText 'chrome'
    return ($all.Count -eq 3 -and $upd.Count -eq 2 -and $hld.Count -eq 1 -and $src.Count -eq 1 -and $src[0].Id -eq 'Google.Chrome')
}

Assert-Test "PinSync runs in 'PackageManager' conflict group" {
    (Get-JobConflictGroup -Action 'PinSync') -eq 'PackageManager'
}

Write-Host "`n=== Results: $passed passed, $failed failed ===" -ForegroundColor $(if ($failed -eq 0) { 'Green' } else { 'Red' })
if ($failed -gt 0) { exit 1 }
