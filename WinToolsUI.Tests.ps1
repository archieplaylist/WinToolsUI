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
        'InstalledFilterCombo','SyncNativePinCheck','HoldToggleBtn','InstalledMenuHoldToggle','WindowsAppsMenuHoldToggle',
        'InstalledMenuUninstall','InstalledMenuUninstallInteractive','InstalledMenuForceUninstall',
        'WindowsAppsMenuUninstall','WindowsAppsMenuUninstallInteractive','WindowsAppsMenuForceUninstall',
        'RemoveProvisionedAppxCheck',
        'UtilWslRefreshBtn','WslStatusBadge','WslFeatureStatusText','WslInstalledSummaryText',
        'UtilWslSetupBtn','UtilWslUpdateBtn','UtilWslShutdownBtn','UtilWslConfigBtn','UtilWslDisableBtn',
        'UtilWslDistroCombo','UtilWslInstallDistroBtn','UtilWslInstalledCombo','UtilWslUnregisterBtn'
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

# 13. WSL2 Utilities Parser & Helper Tests
Assert-Test "Format-WslText strips UTF-16LE null bytes, BOM, and ANSI escapes" {
    $esc = [char]0x1B
    $nullPadded = ([char]0xFEFF) + "U`0b`0u`0n`0t`0u`0`r`0`n`0" + "$esc[32mReady$esc[0m"
    $lines = Format-WslText -RawInput $nullPadded
    return ($lines.Count -eq 2 -and $lines[0] -eq 'Ubuntu' -and $lines[1] -eq 'Ready')
}

Assert-Test "Get-WslCuratedDistros returns curated Linux distributions" {
    $distros = Get-WslCuratedDistros
    $names = @($distros | ForEach-Object { $_.Name })
    return ($distros.Count -ge 6 -and ($names -contains 'Ubuntu') -and ($names -contains 'Debian') -and ($names -contains 'Alpine'))
}

Assert-Test "ConvertFrom-WslListVerbose parses default, state, version, and null-padded output" {
    $raw = @(
        "  N`0A`0M`0E`0                   S`0T`0A`0T`0E`0           V`0E`0R`0S`0I`0O`0N`0"
        "* Ubuntu-24.04           Running         2"
        "  Debian                 Stopped         2"
        "  LegacyBox              Stopped         1"
    )
    $parsed = ConvertFrom-WslListVerbose -RawLines $raw
    $wrapped = @(ConvertFrom-WslListVerbose -RawLines $raw)
    $empty  = @(ConvertFrom-WslListVerbose -RawLines @("Windows Subsystem for Linux has no installed distributions."))
    return (
        $parsed.Count -eq 3 -and
        $wrapped.Count -eq 3 -and
        $wrapped[1].Name -eq 'Debian' -and
        $parsed[0].Name -eq 'Ubuntu-24.04' -and $parsed[0].State -eq 'Running' -and $parsed[0].Version -eq 2 -and $parsed[0].IsDefault -eq $true -and
        $parsed[1].Name -eq 'Debian' -and $parsed[1].State -eq 'Stopped' -and $parsed[1].Version -eq 2 -and $parsed[1].IsDefault -eq $false -and
        $parsed[2].Name -eq 'LegacyBox' -and $parsed[2].Version -eq 1 -and
        $empty.Count -eq 0
    )
}

Assert-Test "ConvertFrom-WslListOnline parses online distribution catalog" {
    $raw = @(
        "The following is a list of valid distributions that can be installed."
        "Install using 'wsl.exe --install <Distro>'."
        ""
        "NAME                            FRIENDLY NAME"
        "Ubuntu                          Ubuntu"
        "Debian                          Debian GNU/Linux"
        "kali-linux                      Kali Linux Rolling"
    )
    $parsed = ConvertFrom-WslListOnline -RawLines $raw
    $wrapped = @(ConvertFrom-WslListOnline -RawLines $raw)
    return (
        $parsed.Count -eq 3 -and
        $wrapped.Count -eq 3 -and
        $wrapped[2].Name -eq 'kali-linux' -and
        $parsed[0].Name -eq 'Ubuntu' -and $parsed[0].FriendlyName -eq 'Ubuntu' -and
        $parsed[1].Name -eq 'Debian' -and $parsed[1].FriendlyName -eq 'Debian GNU/Linux' -and
        $parsed[2].Name -eq 'kali-linux' -and $parsed[2].FriendlyName -eq 'Kali Linux Rolling'
    )
}

Assert-Test "ConvertFrom-WslStatusOutput extracts DefaultVersion, DefaultDistribution, and KernelVersion" {
    $raw = @(
        "Default Distribution: Ubuntu-24.04"
        "Default Version: 2"
        "Kernel version: 5.15.153.1-2"
    )
    $st = ConvertFrom-WslStatusOutput -RawLines $raw
    return ($st.DefaultVersion -eq 2 -and $st.DefaultDistribution -eq 'Ubuntu-24.04' -and $st.KernelVersion -eq '5.15.153.1-2')
}

Assert-Test "ConvertFrom-DismFeatureState and Test-DismRebootRequired parse DISM states and exit codes" {
    $enabledRaw = @(
        "Feature Information:"
        "Feature Name : VirtualMachinePlatform"
        "State : Enabled"
    )
    $pendingRaw = @("State : Enable Pending")
    return (
        (ConvertFrom-DismFeatureState $enabledRaw) -eq 'Enabled' -and
        (ConvertFrom-DismFeatureState $pendingRaw) -eq 'Enable Pending' -and
        (ConvertFrom-DismFeatureState @("No state line")) -eq 'Unknown' -and
        (Test-DismRebootRequired 3010) -eq $true -and
        (Test-DismRebootRequired 1641) -eq $true -and
        (Test-DismRebootRequired 0) -eq $false
    )
}

Assert-Test "WSL2 job conflict groups isolate read-only status from mutating actions" {
    (Get-JobConflictGroup -Action 'UtilWslStatus') -eq 'None' -and
    (Get-JobConflictGroup -Action 'UtilWslSetup') -eq 'SystemMaintenance' -and
    (Get-JobConflictGroup -Action 'UtilWslInstallDistro') -eq 'SystemMaintenance' -and
    (Get-JobConflictGroup -Action 'UtilWslUnregisterDistro') -eq 'SystemMaintenance' -and
    (Get-JobConflictGroup -Action 'UtilWslDisable') -eq 'SystemMaintenance'
}

Assert-Test "ConvertFrom-CbsPackageState & ConvertFrom-WmiFeatureInstallState map states accurately" {
    (ConvertFrom-CbsPackageState @(64, 112))     -eq 'Enabled' -and
    (ConvertFrom-CbsPackageState @(64, 80, 112)) -eq 'Enabled' -and
    (ConvertFrom-CbsPackageState @(64, 128))     -eq 'Enabled' -and
    (ConvertFrom-CbsPackageState @(64, 96))      -eq 'Enable Pending' -and
    (ConvertFrom-CbsPackageState @(64, 101))     -eq 'Enable Pending' -and
    (ConvertFrom-CbsPackageState @(5, 112))      -eq 'Disable Pending' -and
    (ConvertFrom-CbsPackageState @(69, 112))     -eq 'Disable Pending' -and
    (ConvertFrom-CbsPackageState @(64, 80))      -eq 'Disabled' -and
    (ConvertFrom-CbsPackageState @(64, 0))       -eq 'Disabled' -and
    (ConvertFrom-WmiFeatureInstallState 1)       -eq 'Enabled' -and
    (ConvertFrom-WmiFeatureInstallState 2)       -eq 'Disabled'
}

Assert-Test "Get-WslFeatureStatesFast completes in <1500 ms without calling DISM" {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $st = Get-WslFeatureStatesFast -IsAdmin $false
    $sw.Stop()
    Write-Host "  (WSL feature status scan: $($sw.ElapsedMilliseconds) ms; WSL=$($st.WslFeatureState), VMP=$($st.VmpFeatureState))" -ForegroundColor DarkGray
    return ($sw.ElapsedMilliseconds -lt 1500 -and $st.WslFeatureState -ne 'Unknown' -and $st.VmpFeatureState -ne 'Unknown')
}

# 14. .wslconfig Configurator Tests
Assert-Test ".wslconfig dialog XAML loads cleanly and contains all required controls" {
    [xml]$dlgXml = Get-WslConfigDialogXaml
    $dlgReader = New-Object System.Xml.XmlNodeReader $dlgXml
    $dlg = [Windows.Markup.XamlReader]::Load($dlgReader)
    $names = @(
        'WslCfgPathText','WslCfgHostText',
        'WslCfgPresetLightBtn','WslCfgPresetBalancedBtn','WslCfgPresetHeavyBtn','WslCfgPresetDefaultsBtn',
        'WslCfgMemoryBox','WslCfgProcessorsBox','WslCfgSwapBox',
        'WslCfgLocalhostCombo','WslCfgNestedVirtCombo','WslCfgGuiAppsCombo',
        'WslCfgNetModeCombo','WslCfgDnsTunnelCombo','WslCfgFirewallCombo','WslCfgAutoProxyCombo',
        'WslCfgReclaimCombo','WslCfgSparseVhdCombo','WslCfgHostLoopbackCombo',
        'WslCfgPreviewBox','WslCfgValidationText',
        'WslCfgCancelBtn','WslCfgSaveBtn','WslCfgSaveRestartBtn'
    )
    foreach ($n in $names) {
        if ($null -eq $dlg.FindName($n)) { throw "Missing .wslconfig dialog control: $n" }
    }
    return $true
}

Assert-Test "Get-WslHostHardwareInfo detects RAM and CPUs without importing CimCmdlets" {
    $hw = Get-WslHostHardwareInfo
    $loaded = @(Get-Module | Select-Object -ExpandProperty Name)
    return ($hw.TotalRamGB -ge 1 -and $hw.LogicalCpus -ge 1 -and -not ($loaded -contains 'CimCmdlets'))
}

Assert-Test "Get-WslConfigPreset computes Light, Balanced, Heavy, and Defaults while preserving custom keys" {
    $base = New-EmptyWslConfig
    $base.ExtraWsl2['kernel'] = 'C:\\custom\\bzImage'
    $light = Get-WslConfigPreset -Preset 'Light' -TotalRamGB 32 -LogicalCpus 16 -BaseConfig $base
    $bal   = Get-WslConfigPreset -Preset 'Balanced' -TotalRamGB 32 -LogicalCpus 16 -BaseConfig $base
    $heavy = Get-WslConfigPreset -Preset 'Heavy' -TotalRamGB 32 -LogicalCpus 16 -BaseConfig $base
    $def   = Get-WslConfigPreset -Preset 'Defaults' -TotalRamGB 32 -LogicalCpus 16 -BaseConfig $base
    return (
        $light.Memory -eq '8GB' -and $light.Processors -eq '4' -and $light.AutoMemoryReclaim -eq 'gradual' -and
        $bal.Memory -eq '16GB' -and $bal.Processors -eq '8' -and $bal.Swap -eq '4GB' -and
        $heavy.Memory -eq '24GB' -and $heavy.Processors -eq '12' -and $heavy.AutoMemoryReclaim -eq 'disabled' -and
        $def.Memory -eq '' -and $def.Processors -eq '' -and
        $bal.ExtraWsl2['kernel'] -eq 'C:\\custom\\bzImage' -and $def.ExtraWsl2['kernel'] -eq 'C:\\custom\\bzImage'
    )
}

Assert-Test "Test-WslConfigValues validates memory, processors, and swap formats" {
    $okCfg = New-EmptyWslConfig
    $okCfg.Memory = '8GB'; $okCfg.Processors = '4'; $okCfg.Swap = '0'
    $r1 = Test-WslConfigValues -Config $okCfg

    $badCfg = New-EmptyWslConfig
    $badCfg.Memory = '8gigs'; $badCfg.Processors = '0'; $badCfg.Swap = '-1GB'
    $r2 = Test-WslConfigValues -Config $badCfg

    return ($r1.IsValid -eq $true -and $r2.IsValid -eq $false -and $r2.Errors.Count -eq 3)
}

Assert-Test "Read/Save-WslConfigFile round-trips, preserves unknown keys/sections, writes UTF-8 no-BOM, and creates .bak" {
    $tmpDir = Join-Path $env:TEMP ("wintoolsui_wslcfg_test_" + [Guid]::NewGuid().ToString('N'))
    $tmpPath = Join-Path $tmpDir '.wslconfig'
    try {
        New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
        $initial = @"
[wsl2]
memory=6GB
processors=4
networkingMode=mirrored
customKernelOption=42

[experimental]
autoMemoryReclaim=gradual
bestEffortDnsParsing=true

[customSection]
foo=bar
"@
        [System.IO.File]::WriteAllText($tmpPath, $initial, [System.Text.UTF8Encoding]::new($false))
        $parsed = Read-WslConfigFile -Path $tmpPath
        if (-not $parsed.Exists -or $parsed.Memory -ne '6GB' -or $parsed.NetworkingMode -ne 'mirrored' -or $parsed.ExtraWsl2['customKernelOption'] -ne '42') { return $false }

        $parsed.Memory = '12GB'
        $parsed.SparseVhd = 'true'
        $saved = Save-WslConfigFile -Config $parsed -Path $tmpPath -CreateBackup

        $bakExists = (Test-Path -LiteralPath "$tmpPath.bak")
        $rawBytes = [System.IO.File]::ReadAllBytes($tmpPath)
        $hasBom = ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF)

        $reloaded = Read-WslConfigFile -Path $tmpPath
        return (
            $bakExists -and (-not $hasBom) -and
            $reloaded.Memory -eq '12GB' -and
            $reloaded.Processors -eq '4' -and
            $reloaded.NetworkingMode -eq 'mirrored' -and
            $reloaded.SparseVhd -eq 'true' -and
            $reloaded.ExtraWsl2['customKernelOption'] -eq '42' -and
            $reloaded.ExtraExperimental['bestEffortDnsParsing'] -eq 'true' -and
            $reloaded.ExtraSections['customSection']['foo'] -eq 'bar'
        )
    } finally {
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# 14. Robust Uninstaller Feature Tests
Assert-Test "Test-SafeInstallLocation allows valid app folders and blocks system/root/shared paths" {
    $good1 = Test-SafeInstallLocation -Path 'C:\Program Files\AcmeApp'
    $good2 = Test-SafeInstallLocation -Path 'D:\Apps\MyTool\'
    $bad1  = Test-SafeInstallLocation -Path 'C:\'
    $bad2  = Test-SafeInstallLocation -Path 'C:\Program Files'
    $bad3  = Test-SafeInstallLocation -Path 'C:\Windows\System32'
    $bad4  = Test-SafeInstallLocation -Path 'C:\Program Files\Common Files'
    $bad5  = Test-SafeInstallLocation -Path $env:LOCALAPPDATA
    return ($good1 -and $good2 -and (-not $bad1) -and (-not $bad2) -and (-not $bad3) -and (-not $bad4) -and (-not $bad5))
}

Assert-Test "Merge-InstalledAppsWithRegistry enriches Winget apps and appends unmatched Registry-only apps" {
    $wingetApps = @(
        [PSCustomObject]@{ Name = 'Acme Tool'; Id = 'Acme.Tool'; Version = '1.0'; Extra = ''; Source = 'winget'; HasUpdate = $false; Manager = 'Winget'; UninstallCommand = $null }
        [PSCustomObject]@{ Name = 'MSI App'; Id = 'ARP\Machine\X64\{11111111-2222-3333-4444-555555555555}'; Version = '2.0'; Extra = ''; Source = ''; HasUpdate = $false; Manager = 'Winget'; UninstallCommand = $null }
    )
    $regEntries = @(
        [PSCustomObject]@{
            Name = 'Acme Tool'; KeyName = 'AcmeTool_is1'; RegistryKeyPath = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\AcmeTool_is1'
            Version = '1.0'; Publisher = 'Acme Corp'; InstallLocation = 'C:\Program Files\AcmeTool'
            UninstallString = '"C:\Program Files\AcmeTool\unins000.exe"'; QuietUninstallString = '"C:\Program Files\AcmeTool\unins000.exe" /VERYSILENT'
            WindowsInstaller = $false; ProductCode = $null; EstimatedSizeKB = 12000
        }
        [PSCustomObject]@{
            Name = 'MSI App'; KeyName = '{11111111-2222-3333-4444-555555555555}'; RegistryKeyPath = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{11111111-2222-3333-4444-555555555555}'
            Version = '2.0'; Publisher = 'Contoso'; InstallLocation = 'C:\Program Files\MsiApp'
            UninstallString = 'MsiExec.exe /X{11111111-2222-3333-4444-555555555555}'; QuietUninstallString = ''
            WindowsInstaller = $true; ProductCode = '{11111111-2222-3333-4444-555555555555}'; EstimatedSizeKB = 5000
        }
        [PSCustomObject]@{
            Name = 'Legacy Utility'; KeyName = 'LegacyUtil'; RegistryKeyPath = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\LegacyUtil'
            Version = '0.9'; Publisher = 'OldDev'; InstallLocation = 'C:\Tools\LegacyUtil'
            UninstallString = '"C:\Tools\LegacyUtil\uninstall.exe"'; QuietUninstallString = ''
            WindowsInstaller = $false; ProductCode = $null; EstimatedSizeKB = 800
        }
    )
    $merged = @(Merge-InstalledAppsWithRegistry -Apps $wingetApps -RegistryEntries $regEntries)
    $acme   = $merged | Where-Object { $_.Name -eq 'Acme Tool' } | Select-Object -First 1
    $msi    = $merged | Where-Object { $_.Name -eq 'MSI App' } | Select-Object -First 1
    $legacy = $merged | Where-Object { $_.Name -eq 'Legacy Utility' } | Select-Object -First 1
    return (
        $merged.Count -eq 3 -and
        $acme.InstallLocation -eq 'C:\Program Files\AcmeTool' -and
        $acme.QuietUninstallString -match '/VERYSILENT' -and
        $msi.ProductCode -eq '{11111111-2222-3333-4444-555555555555}' -and
        $legacy.Manager -eq 'Native' -and
        $legacy.Source -eq 'Registry (Native)'
    )
}

Assert-Test "Get-UninstallExitCodeInfo classifies 0, 3010, 1641, 1605, 1602, 1223, and failures accurately" {
    $c0    = Get-UninstallExitCodeInfo -ExitCode 0
    $c3010 = Get-UninstallExitCodeInfo -ExitCode 3010
    $c1641 = Get-UninstallExitCodeInfo -ExitCode 1641
    $c1605 = Get-UninstallExitCodeInfo -ExitCode 1605
    $c1602 = Get-UninstallExitCodeInfo -ExitCode 1602
    $c1223 = Get-UninstallExitCodeInfo -ExitCode 1223
    $cFail = Get-UninstallExitCodeInfo -ExitCode 1603
    return (
        ($c0.Success -and -not $c0.RebootRequired -and $c0.Status -eq 'Succeeded') -and
        ($c3010.Success -and $c3010.RebootRequired -and $c3010.Status -eq 'Reboot Required') -and
        ($c1641.Success -and $c1641.RebootRequired) -and
        ($c1605.Success -and $c1605.Status -eq 'Already Removed') -and
        ((-not $c1602.Success) -and $c1602.Status -eq 'Cancelled') -and
        ((-not $c1223.Success) -and $c1223.Status -eq 'Cancelled') -and
        ((-not $cFail.Success) -and $cFail.Status -eq 'Failed')
    )
}

Assert-Test "Build-UninstallPlan builds Silent fallback chain, Interactive plan, Store fallback, and Force plan" {
    $desktopApp = [PSCustomObject]@{
        Id = 'Acme.Tool'; Name = 'Acme Tool'; Manager = 'Winget'; Source = 'winget'
        ProductCode = '{11111111-2222-3333-4444-555555555555}'
        QuietUninstallString = '"C:\Program Files\AcmeTool\unins000.exe" /SILENT'
        UninstallCommand = '"C:\Program Files\AcmeTool\unins000.exe"'
    }
    $silentPlan = @(Build-UninstallPlan -App $desktopApp -Mode 'Silent')
    $interPlan  = @(Build-UninstallPlan -App $desktopApp -Mode 'Interactive')
    $forcePlan  = @(Build-UninstallPlan -App $desktopApp -Mode 'Force')

    $storeApp = [PSCustomObject]@{
        Id = 'Microsoft.WindowsCalculator_8wekyb3d8bbwe'; Name = 'Calculator'; Manager = 'Winget'; Source = 'msstore'
        ProductCode = $null; QuietUninstallString = ''; UninstallCommand = ''
    }
    $storePlan = @(Build-UninstallPlan -App $storeApp -Mode 'Silent')

    return (
        ($silentPlan.Count -eq 4 -and $silentPlan[0].Method -eq 'WingetSilent' -and $silentPlan[1].Method -eq 'MsiSilent' -and $silentPlan[2].Method -eq 'NativeQuiet' -and $silentPlan[3].Method -eq 'NativeInteractive') -and
        ($interPlan[0].Method -eq 'WingetInteractive' -and ($interPlan[0].Arguments -contains '--interactive') -and -not ($interPlan[0].Arguments -contains '--disable-interactivity')) -and
        ($forcePlan.Count -eq 1 -and $forcePlan[0].Method -eq 'ForceRemove') -and
        ($storePlan.Count -eq 2 -and $storePlan[0].Method -eq 'WingetSilent' -and $storePlan[1].Method -eq 'NativeAppx')
    )
}

Assert-Test "Find-RunningAppProcesses matches by InstallLocation and ignores system processes" {
    $apps = @(
        [PSCustomObject]@{ Name = 'Acme Tool'; InstallLocation = 'C:\Program Files\AcmeTool'; UninstallCommand = '"C:\Program Files\AcmeTool\unins000.exe"' }
    )
    $fakeProcs = @(
        [PSCustomObject]@{ Id = 1001; ProcessName = 'acme'; Path = 'C:\Program Files\AcmeTool\acme.exe'; MainWindowTitle = 'Acme' }
        [PSCustomObject]@{ Id = 1002; ProcessName = 'explorer'; Path = 'C:\Windows\explorer.exe'; MainWindowTitle = '' }
        [PSCustomObject]@{ Id = 1003; ProcessName = 'unins000'; Path = 'C:\Program Files\AcmeTool\unins000.exe'; MainWindowTitle = '' }
    )
    $found = @(Find-RunningAppProcesses -Apps $apps -ProcessList $fakeProcs)
    return ($found.Count -eq 1 -and $found[0].Id -eq 1001 -and $found[0].ProcessName -eq 'acme')
}

Assert-Test "Get-SafeLeftoverPaths detects High confidence InstallLocation, Publisher\App, Shortcut, ScheduledTask, and Medium folders" {
    $tmpRoot = Join-Path $env:TEMP ("wintoolsui_leftover_test_" + [Guid]::NewGuid().ToString('N'))
    try {
        $instDir   = Join-Path $tmpRoot 'Apps\AcmeWidget'
        $baseDir   = Join-Path $tmpRoot 'LocalAppData'
        $pubAppDir = Join-Path $baseDir 'AcmeCorp\AcmeWidget'
        $medDir    = Join-Path $baseDir 'AcmeWidget'
        $scDir     = Join-Path $tmpRoot 'Shortcuts'
        New-Item -ItemType Directory -Path $instDir, $pubAppDir, $medDir, $scDir -Force | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $instDir 'app.dat'), 'hello world')

        # Create a real .lnk shortcut pointing into InstallLocation
        $wsh = New-Object -ComObject WScript.Shell
        try {
            $lnk = $wsh.CreateShortcut((Join-Path $scDir 'AcmeWidget.lnk'))
            $lnk.TargetPath = (Join-Path $instDir 'app.dat')
            $lnk.Save()
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh)
        }

        $fakeTasks = @(
            [PSCustomObject]@{ TaskPath = '\AcmeWidgetUpdater'; ExecutePaths = @((Join-Path $instDir 'updater.exe')) }
            [PSCustomObject]@{ TaskPath = '\OtherTask'; ExecutePaths = @('C:\Windows\System32\notepad.exe') }
        )

        $res = @(Get-SafeLeftoverPaths `
            -AppId 'AcmeCorp.AcmeWidget' `
            -AppName 'AcmeWidget' `
            -Manager 'Winget' `
            -Publisher 'AcmeCorp' `
            -InstallLocation $instDir `
            -BaseDirs @($baseDir) `
            -RegBases @() `
            -IncludeShortcuts $true `
            -IncludeRunKeys $false `
            -IncludeScheduledTasks $true `
            -ShortcutDirs @($scDir) `
            -ScheduledTaskList $fakeTasks)

        $hasInst = @($res | Where-Object { $_.Confidence -eq 'High' -and $_.Type -eq 'Folder' -and $_.Path -eq $instDir }).Count -eq 1
        $hasPub  = @($res | Where-Object { $_.Confidence -eq 'High' -and $_.Type -eq 'Folder' -and $_.Path -eq $pubAppDir }).Count -eq 1
        $hasSc   = @($res | Where-Object { $_.Confidence -eq 'High' -and $_.Type -eq 'Shortcut' }).Count -eq 1
        $hasTask = @($res | Where-Object { $_.Confidence -eq 'High' -and $_.Type -eq 'ScheduledTask' -and $_.Path -eq '\AcmeWidgetUpdater' }).Count -eq 1
        $hasMed  = @($res | Where-Object { $_.Confidence -eq 'Medium' -and $_.Type -eq 'Folder' -and $_.Path -eq $medDir }).Count -eq 1
        $sortedHighFirst = ($res.Count -gt 0 -and $res[0].Confidence -eq 'High')

        # Also test Remove-LeftoverItemSafe permanent delete on the temp shortcut & folder
        $scItem = $res | Where-Object { $_.Type -eq 'Shortcut' } | Select-Object -First 1
        $rmSc   = Remove-LeftoverItemSafe -Item $scItem -UseRecycleBin $false
        $rmDone = ($rmSc.Success -and -not (Test-Path -LiteralPath $scItem.Path))

        return ($hasInst -and $hasPub -and $hasSc -and $hasTask -and $hasMed -and $sortedHighFirst -and $rmDone)
    } finally {
        if (Test-Path -LiteralPath $tmpRoot) { Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

Write-Host "`n=== Results: $passed passed, $failed failed ===" -ForegroundColor $(if ($failed -eq 0) { 'Green' } else { 'Red' })
if ($failed -gt 0) { exit 1 }
