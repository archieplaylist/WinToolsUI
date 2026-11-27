#Requires -Version 5.1
param(
    [switch]$RunHidden,
    [switch]$LoadFunctionsOnly
)

#region Pure Helpers & Parsers

function Format-WingetLogLine {
    param([Parameter(Mandatory = $false)]$RawLine)
    if ($null -eq $RawLine) { return [PSCustomObject]@{ Skip = $true; IsProgress = $false; Progress = $null; Text = $null } }
    $str = $RawLine.ToString()

    # 1. Strip ANSI escape sequences
    $str = $str -replace "\x1B\[[0-9;]*[a-zA-Z]", ""

    # 2. Catch Winget's raw download output with units (e.g., "512 KB / 10.5 MB")
    if ($str -match '(?<curr>\d+(?:\.\d+)?)\s*(?<currUnit>[KMG]?B)\s*/\s*(?<tot>\d+(?:\.\d+)?)\s*(?<totUnit>[KMG]?B)') {
        try {
            $unitMap = @{ 'B' = 1.0; 'KB' = 1024.0; 'MB' = 1048576.0; 'GB' = 1073741824.0 }
            $currUnit = $matches['currUnit'].ToUpperInvariant()
            $totUnit  = $matches['totUnit'].ToUpperInvariant()
            $cBytes = [double]$matches['curr'] * $unitMap[$currUnit]
            $tBytes = [double]$matches['tot']  * $unitMap[$totUnit]
            if ($tBytes -gt 0) {
                $pct = [int][math]::Round(($cBytes / $tBytes) * 100)
                if ($pct -gt 100) { $pct = 100 }
                if ($pct -lt 0) { $pct = 0 }

                $barCount = [math]::Floor($pct / 5)
                $bars = ([char]0x2588).ToString() * $barCount
                $spaces = ([char]0x2592).ToString() * (20 - $barCount)

                return [PSCustomObject]@{
                    Skip       = $false
                    IsProgress = $true
                    Progress   = $pct
                    Text       = "[PROGRESS] Downloading: [$bars$spaces] $pct% ($($matches['curr']) $currUnit / $($matches['tot']) $totUnit)"
                }
            }
        } catch {}
        return [PSCustomObject]@{ Skip = $true; IsProgress = $false; Progress = $null; Text = $null }
    }

    # 3. Extract Percentage (only when it looks like a progress line, clamped 0..100)
    if ($str -match '(?:^|[\s\[\(])(?<pct>\d{1,3})(?:\.\d+)?\s*%(?:$|[\s\]\)])') {
        $pct = [int]$matches['pct']
        if ($pct -ge 0 -and $pct -le 100) {
            $barCount = [math]::Floor($pct / 5)
            $bars = ([char]0x2588).ToString() * $barCount
            $spaces = ([char]0x2592).ToString() * (20 - $barCount)

            return [PSCustomObject]@{
                Skip       = $false
                IsProgress = $true
                Progress   = $pct
                Text       = "[PROGRESS] Progress: [$bars$spaces] $pct%"
            }
        }
    }

    # 4. Strip Control Characters (Backspaces, Carriage Returns)
    $str = $str -replace "[\b\r]", ""
    $str = $str.Trim()

    if ([string]::IsNullOrWhiteSpace($str)) {
        return [PSCustomObject]@{ Skip = $true; IsProgress = $false; Progress = $null; Text = $null }
    }

    # 5. Ignore isolated spinner characters and stray raw progress blocks
    if ($str -in @('\', '|', '/', '-')) {
        return [PSCustomObject]@{ Skip = $true; IsProgress = $false; Progress = $null; Text = $null }
    }
    if ($str -match '[\u2588\u2591\u2592\u2593]') {
        return [PSCustomObject]@{ Skip = $true; IsProgress = $false; Progress = $null; Text = $null }
    }

    return [PSCustomObject]@{
        Skip       = $false
        IsProgress = $false
        Progress   = $null
        Text       = $str
    }
}

function ConvertFrom-WingetOutput {
    param($RawLines)
    $parsed = [System.Collections.Generic.List[psobject]]::new()
    if (-not $RawLines) { return @() }

    # Normalize lines (strip CR and trailing spinner prefix before header)
    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($r in @($RawLines)) {
        if ($null -ne $r) {
            $clean = ($r.ToString() -replace "\x1B\[[0-9;]*[a-zA-Z]", "")
            if ($clean.Contains("`r")) {
                $segments = $clean -split "`r"
                $clean = $segments[$segments.Count - 1]
            }
            $lines.Add($clean)
        }
    }

    # 1. Find the header line and dashes line
    $headerIdx = -1
    for ($i = 1; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match "^-{5,}") {
            $headerIdx = $i - 1
            break
        }
    }

    if ($headerIdx -lt 0) { return @() }

    $headerLine = $lines[$headerIdx]

    # 2. Find column start indices (split on 2+ spaces, plus single-space adjacent 'Available Source' / 'Version Source')
    $colIndices = [System.Collections.Generic.List[int]]::new()
    $colNames   = [System.Collections.Generic.List[string]]::new()
    $headerMatches = [regex]::Matches($headerLine, '\S+(?: \S+)*')
    foreach ($m in $headerMatches) {
        $textVal = $m.Value
        $splitMatch = [regex]::Match($textVal, '^(.+?)\s+(Source|Quelle|Origen|Origine|Match)$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($splitMatch.Success) {
            $firstPart  = $splitMatch.Groups[1].Value
            $secondPart = $splitMatch.Groups[2].Value
            $colIndices.Add($m.Index)
            $colNames.Add($firstPart.Trim().ToLowerInvariant())
            $colIndices.Add($m.Index + $splitMatch.Groups[2].Index)
            $colNames.Add($secondPart.Trim().ToLowerInvariant())
        } else {
            $colIndices.Add($m.Index)
            $colNames.Add($textVal.Trim().ToLowerInvariant())
        }
    }

    if ($colIndices.Count -lt 3) { return @() }

    # Determine semantic column indices (supports header-name lookup with positional fallback)
    $availCol  = -1
    $sourceCol = -1
    for ($c = 3; $c -lt $colNames.Count; $c++) {
        $h = $colNames[$c]
        if ($availCol -lt 0 -and $h -match 'avail|verf|disp|aktual') { $availCol = $c }
        elseif ($sourceCol -lt 0 -and $h -match 'source|quelle|origen|origine|match') { $sourceCol = $c }
    }
    if ($availCol -lt 0 -and $sourceCol -lt 0) {
        if ($colIndices.Count -ge 5) { $availCol = 3; $sourceCol = 4 }
        elseif ($colIndices.Count -eq 4) { $sourceCol = 3 }
    } elseif ($availCol -ge 0 -and $sourceCol -lt 0 -and $colIndices.Count -gt ($availCol + 1)) {
        $sourceCol = $availCol + 1
    }

    # 3. Parse data lines using fixed-width indexing
    for ($i = $headerIdx + 2; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -match "^[0-9]+ upgrades available") { continue }
        if ($line -match "^The following packages have an upgrade") { continue }

        $cols = [System.Collections.Generic.List[string]]::new()
        for ($c = 0; $c -lt $colIndices.Count; $c++) {
            $start = $colIndices[$c]
            if ($start -ge $line.Length) {
                $cols.Add("")
            } else {
                $len = if ($c -eq $colIndices.Count - 1) { $line.Length - $start } else { $colIndices[$c + 1] - $start }
                if ($start + $len -gt $line.Length) { $len = $line.Length - $start }

                $val = $line.Substring($start, $len).Trim()
                # Strip ellipsis and OEM encoding artifacts safely using Regex Unicode Hex
                $val = $val -replace '(\u0393\u00C7\u00AA)+$', ''
                $val = $val -replace '(\u0393\u00C7\u00F6)+$', ''
                $val = $val -replace '\u2026+$', ''
                $cols.Add($val.Trim())
            }
        }

        if ($cols.Count -ge 3 -and -not [string]::IsNullOrWhiteSpace($cols[1])) {
            $extra  = if ($availCol -ge 0 -and $availCol -lt $cols.Count) { $cols[$availCol] } else { "" }
            $source = if ($sourceCol -ge 0 -and $sourceCol -lt $cols.Count) { $cols[$sourceCol] } else { "" }
            $hasUpdate = (-not [string]::IsNullOrWhiteSpace($extra) -and $extra -ne "Unknown" -and $extra -notmatch "^<")

            $parsed.Add([PSCustomObject]@{
                Name             = $cols[0]
                Id               = $cols[1]
                Version          = $cols[2]
                Extra            = $extra
                Source           = $source
                HasUpdate        = $hasUpdate
                Manager          = "Winget"
                UninstallCommand = $null
                IsSelected       = $false
            })
        }
    }
    return @($parsed)
}

function ConvertFrom-ChocoOutput {
    param($RawLines)
    $parsed = [System.Collections.Generic.List[psobject]]::new()
    foreach ($line in @($RawLines)) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -notmatch '\|') { continue }
        $parts = $line -split '\|'
        if ($parts.Count -ge 2 -and -not [string]::IsNullOrWhiteSpace($parts[0])) {
            $parsed.Add([PSCustomObject]@{
                Name             = $parts[0].Trim()
                Id               = $parts[0].Trim()
                Version          = $parts[1].Trim()
                Extra            = ""
                Source           = "chocolatey"
                HasUpdate        = $false
                Manager          = "Chocolatey"
                UninstallCommand = $null
                IsSelected       = $false
            })
        }
    }
    return @($parsed)
}

function ConvertFrom-ChocoOutdated {
    param($RawLines)
    # choco outdated -r output: Name|Current Version|Available Version|Pinned
    $updates = @{}
    foreach ($line in @($RawLines)) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -notmatch '\|') { continue }
        $parts = $line -split '\|'
        if ($parts.Count -ge 3) {
            $updates[$parts[0].Trim()] = $parts[2].Trim()
        }
    }
    return $updates
}

function Split-InstalledApps {
    param($Apps)
    $desktop = [System.Collections.Generic.List[psobject]]::new()
    $windows = [System.Collections.Generic.List[psobject]]::new()
    foreach ($app in @($Apps)) {
        if ($null -eq $app) { continue }
        $isStore = ($app.Source -eq 'msstore') -or ($app.Manager -eq 'NativeAppx') -or ($app.Id -match '_[a-zA-Z0-9]{13}$') -or ($app.Id -match '^MSIX\\')
        if ($isStore) { $windows.Add($app) } else { $desktop.Add($app) }
    }
    return [PSCustomObject]@{
        DesktopApps = @($desktop)
        WindowsApps = @($windows)
    }
}

function Split-CommandLine {
    param([string]$CommandLine)
    if ([string]::IsNullOrWhiteSpace($CommandLine)) { return $null }
    $trimmed = $CommandLine.Trim()
    if ($trimmed.StartsWith('"')) {
        $endQuote = $trimmed.IndexOf('"', 1)
        if ($endQuote -gt 1) {
            $exe = $trimmed.Substring(1, $endQuote - 1)
            $args = $trimmed.Substring($endQuote + 1).Trim()
            return [PSCustomObject]@{ FilePath = $exe; Arguments = $args }
        }
    }
    if ($trimmed -match '^(?<exe>[^\s"]+\.(?:exe|msi|bat|cmd))(?:\s+(?<args>.*))?$') {
        return [PSCustomObject]@{ FilePath = $matches['exe']; Arguments = ($matches['args'] -as [string]) }
    }
    return $null
}

function Test-OdbcRegFile {
    param([string]$FilePath)
    $nonOdbcKeys = [System.Collections.Generic.List[string]]::new()
    if (-not (Test-Path -LiteralPath $FilePath)) {
        return [PSCustomObject]@{ IsValid = $false; IsOdbcOnly = $false; NonOdbcKeys = @(); Error = "File not found." }
    }
    try {
        $lines = Get-Content -LiteralPath $FilePath -ErrorAction Stop
        $hasHeader = $false
        foreach ($line in $lines) {
            $t = $line.Trim()
            if ($t -match '^(Windows Registry Editor Version 5\.00|REGEDIT4)$') { $hasHeader = $true; continue }
            if ($t -match '^\[(-?HKEY_[^\]]+)\]$') {
                $key = $matches[1].TrimStart('-')
                if ($key -notmatch '^HKEY_(LOCAL_MACHINE\\SOFTWARE\\(WOW6432Node\\)?ODBC\\ODBC\.INI|CURRENT_USER\\Software\\ODBC\\ODBC\.INI)(\\|$)') {
                    $nonOdbcKeys.Add($key)
                }
            }
        }
        return [PSCustomObject]@{
            IsValid     = $hasHeader
            IsOdbcOnly  = ($hasHeader -and $nonOdbcKeys.Count -eq 0)
            NonOdbcKeys = @($nonOdbcKeys)
            Error       = if ($hasHeader) { $null } else { "Missing valid .reg header." }
        }
    } catch {
        return [PSCustomObject]@{ IsValid = $false; IsOdbcOnly = $false; NonOdbcKeys = @(); Error = $_.Exception.Message }
    }
}

function Get-SafeLeftoverPaths {
    param(
        [string]$AppId,
        [string]$AppName,
        [string]$Manager = "Winget",
        [string[]]$BaseDirs = @($env:LOCALAPPDATA, $env:APPDATA, $env:ProgramData, $env:ProgramFiles, ${env:ProgramFiles(x86)}),
        [string[]]$RegBases = @("HKCU:\SOFTWARE", "HKLM:\SOFTWARE")
    )

    $terms = [System.Collections.Generic.List[string]]::new()

    # Do not derive path tokens from Native registry uninstall commands or Appx PackageFullNames
    if ($Manager -notin @('Native', 'NativeAppx') -and -not [string]::IsNullOrWhiteSpace($AppId)) {
        if ($AppId -notmatch '[:*?"<>|]' -and $AppId -notmatch '\.\.') {
            $parts = $AppId -split '\.'
            if ($parts.Count -ge 2) {
                $terms.Add("$($parts[0])\$($parts[1])")
                $terms.Add($parts[1])
            } else {
                $terms.Add($AppId)
            }
        }
    }

    # Extract the first distinct safe word of the App Name
    if (-not [string]::IsNullOrWhiteSpace($AppName)) {
        $nameWord = ($AppName -split '\s+') | Where-Object { $_.Length -gt 3 -and $_ -match '^[a-zA-Z0-9_-]+$' } | Select-Object -First 1
        if ($nameWord) { $terms.Add($nameWord) }
    }

    # Strict blacklist to prevent matching OS/Shared components or generic words
    $unsafe = @(
        'microsoft','windows','intel','amd','nvidia','system','software','common','program','programs',
        'google','apple','adobe','oracle','java','video','music','documents','desktop','downloads',
        'users','admin','local','roaming','temp','open','free','smart','driver','update','runtime',
        'redistributable','visual','studio','office','driver','tools','utility','client','server'
    )

    $validTerms = $terms | Where-Object {
        $t = $_
        if ([string]::IsNullOrWhiteSpace($t) -or $t.Length -le 3) { return $false }
        if ($t -match '(\.\.|[:*?"<>|\[\]])') { return $false }
        $segments = $t.ToLowerInvariant() -split '\\'
        if ($segments[-1] -in $unsafe) { return $false }
        if ($t.ToLowerInvariant() -in $unsafe) { return $false }
        return $true
    } | Select-Object -Unique

    $leftovers = [System.Collections.Generic.List[psobject]]::new()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($term in $validTerms) {
        foreach ($dir in $BaseDirs) {
            if ([string]::IsNullOrWhiteSpace($dir)) { continue }
            $p = Join-Path $dir $term
            if ($p.Length -gt ($dir.Length + 2) -and (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
                if ($seen.Add($p)) {
                    $leftovers.Add([PSCustomObject]@{ Selected = $false; Type = "Folder"; Path = $p })
                }
            }
        }
        foreach ($reg in $RegBases) {
            if ([string]::IsNullOrWhiteSpace($reg)) { continue }
            $p = Join-Path $reg $term
            if ($p.Length -gt ($reg.Length + 2) -and (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
                if ($seen.Add($p)) {
                    $leftovers.Add([PSCustomObject]@{ Selected = $false; Type = "Registry"; Path = $p })
                }
            }
        }
    }
    return @($leftovers)
}

#endregion

#region Data-Driven Optimize Registry Table

function Get-OptimizeRegistryMap {
    return @(
        # --- CUSTOMIZATION ---
        @{ Key = 'DarkSystem';          Control = 'ChkDarkSystem';          Category = 'Customization'; Label = 'Dark Mode for Windows';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize'; Name = 'SystemUsesLightTheme'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'DarkApps';            Control = 'ChkDarkApps';            Category = 'Customization'; Label = 'Dark Mode for Apps';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize'; Name = 'AppsUseLightTheme'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'DisableTransparency'; Control = 'ChkDisableTransparency'; Category = 'Customization'; Label = 'Disable Transparency Effects';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize'; Name = 'EnableTransparency'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'TaskbarAccent';       Control = 'ChkTaskbarAccent';       Category = 'Customization'; Label = 'Taskbar Accent Color';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize'; Name = 'ColorPrevalence'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'TitlebarAccent';      Control = 'ChkTitlebarAccent';      Category = 'Customization'; Label = 'Titlebar Accent Color';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\DWM'; Name = 'ColorPrevalence'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'TaskbarLeft';         Control = 'ChkTaskbarLeft';         Category = 'Customization'; Label = 'Align Taskbar Left';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'TaskbarAl'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'HideSearch';          Control = 'ChkHideSearch';          Category = 'Customization'; Label = 'Hide Taskbar Search';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Search'; Name = 'SearchboxTaskbarMode'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'HideTaskView';        Control = 'ChkHideTaskView';        Category = 'Customization'; Label = 'Hide Task View Button';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'ShowTaskViewButton'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'HideChat';            Control = 'ChkHideChat';            Category = 'Customization'; Label = 'Hide Chat Button';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'TaskbarMn'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'StartMorePins';       Control = 'ChkStartMorePins';       Category = 'Customization'; Label = 'Start Menu More Pins';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'Start_Layout'; Type = 'DWord'; On = 1; Off = $null }) }
        @{ Key = 'StartHideRecentApps'; Control = 'ChkStartHideRecentApps'; Category = 'Customization'; Label = 'Hide Recently Added Apps';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Explorer'; Name = 'HideRecentlyAddedApps'; Type = 'DWord'; On = 1; Off = $null }) }
        @{ Key = 'StartHideMostUsed';   Control = 'ChkStartHideMostUsed';   Category = 'Customization'; Label = 'Hide Most Used Apps';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Explorer'; Name = 'ShowOrHideMostUsedApps'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'StartHideRecentDocs'; Control = 'ChkStartHideRecentDocs'; Category = 'Customization'; Label = 'Hide Recommended/Recent Files';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'Start_TrackDocs'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'ExpHidden';           Control = 'ChkExpHidden';           Category = 'Customization'; Label = 'Show Hidden Files';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'Hidden'; Type = 'DWord'; On = 1; Off = 2 }) }
        @{ Key = 'ExpExt';              Control = 'ChkExpExt';              Category = 'Customization'; Label = 'Show File Extensions';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'HideFileExt'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'ExpThisPC';           Control = 'ChkExpThisPC';           Category = 'Customization'; Label = 'Open Explorer to This PC';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'LaunchTo'; Type = 'DWord'; On = 1; Off = 2 }) }
        @{ Key = 'ExpCompact';          Control = 'ChkExpCompact';          Category = 'Customization'; Label = 'Explorer Compact View';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'UseCompactMode'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'ExpClassicMenu';      Control = 'ChkExpClassicMenu';      Category = 'Customization'; Label = 'Classic Context Menu';
           Mode = 'ClassicMenuKey'; KeyPath = 'HKCU:\Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}'; Entries = @() }

        # --- PRIVACY & ADS ---
        @{ Key = 'Telemetry';     Control = 'ChkTelemetry';     Category = 'Privacy'; Label = 'Disabling Windows Telemetry (DiagTrack)';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection'; Name = 'AllowTelemetry'; Type = 'DWord'; On = 0; Off = 3 },
               @{ Path = 'HKLM:\SYSTEM\CurrentControlSet\Services\DiagTrack'; Name = 'Start'; Type = 'DWord'; On = 4; Off = 2 }
           ) }
        @{ Key = 'Activity';      Control = 'ChkActivity';      Category = 'Privacy'; Label = 'Disabling Activity History';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\System'; Name = 'EnableActivityFeed'; Type = 'DWord'; On = 0; Off = 1 },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\System'; Name = 'PublishUserActivities'; Type = 'DWord'; On = 0; Off = 1 }
           ) }
        @{ Key = 'TailoredExp';   Control = 'ChkTailoredExp';   Category = 'Privacy'; Label = 'Disabling Tailored Experiences';
           Entries = @(@{ Path = 'HKCU:\Software\Policies\Microsoft\Windows\CloudContent'; Name = 'DisableTailoredExperiencesWithDiagnosticData'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'StartAds';      Control = 'ChkStartAds';      Category = 'Privacy'; Label = 'Disabling Start Menu Suggested Apps';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'; Name = 'SubscribedContent-338388Enabled'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'LockScreenAds'; Control = 'ChkLockScreenAds'; Category = 'Privacy'; Label = 'Disabling Lock Screen Tips';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'; Name = 'SubscribedContent-338387Enabled'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'ExplorerAds';   Control = 'ChkExplorerAds';   Category = 'Privacy'; Label = 'Disabling File Explorer Notifications';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'ShowSyncProviderNotifications'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'WelcomeExp';    Control = 'ChkWelcomeExp';    Category = 'Privacy'; Label = 'Disabling Windows Welcome Experience';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager'; Name = 'SubscribedContent-310093Enabled'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'AdId';          Control = 'ChkAdId';          Category = 'Privacy'; Label = 'Disabling Advertising ID';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\AdvertisingInfo'; Name = 'Enabled'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'Consumer';      Control = 'ChkConsumer';      Category = 'Privacy'; Label = 'Disabling Windows Consumer Features';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CloudContent'; Name = 'DisableWindowsConsumerFeatures'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'WER';           Control = 'ChkWER';           Category = 'Privacy'; Label = 'Disabling Windows Error Reporting';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Error Reporting'; Name = 'Disabled'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'Feedback';      Control = 'ChkFeedback';      Category = 'Privacy'; Label = 'Disabling Feedback Prompts';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Policies\Microsoft\Windows\DataCollection'; Name = 'DoNotShowFeedbackNotifications'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'BingSearch';    Control = 'ChkBingSearch';    Category = 'Privacy'; Label = 'Disabling Bing Web Search in Start Menu';
           Entries = @(@{ Path = 'HKCU:\SOFTWARE\Policies\Microsoft\Windows\Explorer'; Name = 'DisableSearchBoxSuggestions'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'Copilot';       Control = 'ChkCopilot';       Category = 'Privacy'; Label = 'Disabling Windows Copilot & AI Features';
           Entries = @(@{ Path = 'HKCU:\Software\Policies\Microsoft\Windows\WindowsCopilot'; Name = 'TurnOffWindowsCopilot'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'Widgets';       Control = 'ChkWidgets';       Category = 'Privacy'; Label = 'Disabling Taskbar Widgets / News & Interests';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh'; Name = 'AllowNewsAndInterests'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'WifiSense';     Control = 'ChkWifiSense';     Category = 'Privacy'; Label = 'Disabling Wi-Fi Sense';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Microsoft\WcmSvc\wifinetworkmanager\config'; Name = 'AutoConnectAllowedOEM'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'Location';      Control = 'ChkLocation';      Category = 'Privacy'; Label = 'Disabling System-wide Location Services';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\LocationAndSensors'; Name = 'DisableLocation'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'AppLaunch';     Control = 'ChkAppLaunch';     Category = 'Privacy'; Label = 'Disabling App Launch Tracking';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced'; Name = 'Start_TrackProgs'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'Language';      Control = 'ChkLanguage';      Category = 'Privacy'; Label = 'Disabling Language List Website Access';
           Entries = @(@{ Path = 'HKCU:\Control Panel\International\User Profile'; Name = 'HttpAcceptLanguageOptOut'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'Speech';        Control = 'ChkSpeech';        Category = 'Privacy'; Label = 'Disabling Online Speech Recognition';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Speech_OneCore\Settings\OnlineSpeechPrivacy'; Name = 'HasAccepted'; Type = 'DWord'; On = 0; Off = 1 }) }
        @{ Key = 'Workplace';     Control = 'ChkWorkplace';     Category = 'Privacy'; Label = 'Blocking Workplace Join Prompts';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin'; Name = 'BlockAADWorkplaceJoin'; Type = 'DWord'; On = 1; Off = $null }) }
        @{ Key = 'OneDrive';      Control = 'ChkOneDrive';      Category = 'Privacy'; Label = 'Disabling OneDrive Automatic Folder Backups';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\OneDrive'; Name = 'KFMBlockOptIn'; Type = 'DWord'; On = 1; Off = $null }) }
        @{ Key = 'BitLocker';     Control = 'ChkBitLocker';     Category = 'Privacy'; Label = 'Preventing BitLocker Auto-Encryption';
           Entries = @(@{ Path = 'HKLM:\SYSTEM\CurrentControlSet\Control\BitLocker'; Name = 'PreventDeviceEncryption'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'Maintenance';   Control = 'ChkMaintenance';   Category = 'Privacy'; Label = 'Disabling Automatic System Maintenance';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Schedule\Maintenance'; Name = 'MaintenanceDisabled'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'RemoteAssist';  Control = 'ChkRemoteAssist';  Category = 'Privacy'; Label = 'Disabling Remote Assistance Connections';
           Entries = @(@{ Path = 'HKLM:\SYSTEM\CurrentControlSet\Control\Remote Assistance'; Name = 'fAllowToGetHelp'; Type = 'DWord'; On = 0; Off = 1 }) }

        # --- ADVANCED PRIVACY (O&O) ---
        @{ Key = 'AppCamera';         Control = 'ChkAppCamera';         Category = 'Privacy'; Label = 'Denying Apps Access to Camera';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessCamera'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppMic';            Control = 'ChkAppMic';            Category = 'Privacy'; Label = 'Denying Apps Access to Microphone';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessMicrophone'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppAccountInfo';    Control = 'ChkAppAccountInfo';    Category = 'Privacy'; Label = 'Denying Apps Access to Account Info';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessAccountInfo'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppContacts';       Control = 'ChkAppContacts';       Category = 'Privacy'; Label = 'Denying Apps Access to Contacts';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessContacts'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppCalendar';       Control = 'ChkAppCalendar';       Category = 'Privacy'; Label = 'Denying Apps Access to Calendar';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessCalendar'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppEmail';          Control = 'ChkAppEmail';          Category = 'Privacy'; Label = 'Denying Apps Access to Email';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessEmail'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppCallHistory';    Control = 'ChkAppCallHistory';    Category = 'Privacy'; Label = 'Denying Apps Access to Call History';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessCallHistory'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppTasks';          Control = 'ChkAppTasks';          Category = 'Privacy'; Label = 'Denying Apps Access to Tasks';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessTasks'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'AppMessages';       Control = 'ChkAppMessages';       Category = 'Privacy'; Label = 'Denying Apps Access to Messages';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsAccessMessaging'; Type = 'DWord'; On = 2; Off = $null }) }
        @{ Key = 'DefenderTelemetry'; Control = 'ChkDefenderTelemetry'; Category = 'Privacy'; Label = 'Disabling Windows Defender Telemetry (Spynet)';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender\Spynet'; Name = 'SpynetReporting'; Type = 'DWord'; On = 0; Off = $null },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows Defender\Spynet'; Name = 'SubmitSamplesConsent'; Type = 'DWord'; On = 2; Off = $null }
           ) }
        @{ Key = 'SmartScreen';       Control = 'ChkSmartScreen';       Category = 'Privacy'; Label = 'Disabling SmartScreen Filter';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\System'; Name = 'EnableSmartScreen'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'P2PUpdate';         Control = 'ChkP2PUpdate';         Category = 'Privacy'; Label = 'Disabling Windows Update Peer-to-Peer';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DeliveryOptimization'; Name = 'DODownloadMode'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'Cortana';           Control = 'ChkCortana';           Category = 'Privacy'; Label = 'Disabling Cortana';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Search'; Name = 'AllowCortana'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'CEIP';              Control = 'ChkCEIP';              Category = 'Privacy'; Label = 'Disabling Customer Experience Improvement Program';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\SQMClient\Windows'; Name = 'CEIPEnable'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'Handwriting';       Control = 'ChkHandwriting';       Category = 'Privacy'; Label = 'Disabling Typing and Inking Telemetry';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\TabletPC'; Name = 'PreventHandwritingDataSharing'; Type = 'DWord'; On = 1; Off = $null },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\InputPersonalization'; Name = 'AllowInputPersonalization'; Type = 'DWord'; On = 0; Off = $null },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\InputPersonalization'; Name = 'RestrictImplicitTextCollection'; Type = 'DWord'; On = 1; Off = $null }
           ) }
        @{ Key = 'AutoDriverUpdate';  Control = 'ChkAutoDriverUpdate';  Category = 'Privacy'; Label = 'Disabling Automatic Driver Updates';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'; Name = 'ExcludeWUDriversInQualityUpdate'; Type = 'DWord'; On = 1; Off = $null }) }
        @{ Key = 'EdgeTelemetry';     Control = 'ChkEdgeTelemetry';     Category = 'Privacy'; Label = 'Disabling Microsoft Edge Telemetry';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'; Name = 'DiagnosticData'; Type = 'DWord'; On = 0; Off = $null },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'; Name = 'SendSiteInfoToImproveServices'; Type = 'DWord'; On = 0; Off = $null }
           ) }
        @{ Key = 'EdgeCopilot';       Control = 'ChkEdgeCopilot';       Category = 'Privacy'; Label = 'Disabling Microsoft Edge Copilot & Sidebar';
           Entries = @(@{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'; Name = 'HubsSidebarEnabled'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'EdgeSearchAds';     Control = 'ChkEdgeSearchAds';     Category = 'Privacy'; Label = 'Disabling Microsoft Edge Search Suggestions';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'; Name = 'SearchSuggestEnabled'; Type = 'DWord'; On = 0; Off = $null },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'; Name = 'ResolveNavigationErrorsUseWebService'; Type = 'DWord'; On = 0; Off = $null }
           ) }

        # --- PERFORMANCE & GAMING ---
        @{ Key = 'GameMode';          Control = 'ChkGameMode';          Category = 'Performance'; Label = 'Enabling Windows Game Mode';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\GameBar'; Name = 'AutoGameModeEnabled'; Type = 'DWord'; On = 1; Off = 0 }) }
        @{ Key = 'CpuPriority';       Control = 'ChkCpuPriority';       Category = 'Performance'; Label = 'Optimizing CPU/GPU Priority & Responsiveness';
           Entries = @(
               @{ Path = 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile\Tasks\Games'; Name = 'Priority'; Type = 'DWord'; On = 6; Off = 2 },
               @{ Path = 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile\Tasks\Games'; Name = 'Scheduling Category'; Type = 'String'; On = 'High'; Off = 'Medium' },
               @{ Path = 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile\Tasks\Games'; Name = 'GPU Priority'; Type = 'DWord'; On = 8; Off = 2 },
               @{ Path = 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile'; Name = 'SystemResponsiveness'; Type = 'DWord'; On = 10; Off = 20 }
           ) }
        @{ Key = 'HwSchMode';         Control = 'ChkHwSchMode';         Category = 'Performance'; Label = 'Enabling Hardware-Accelerated GPU Scheduling';
           Entries = @(@{ Path = 'HKLM:\System\CurrentControlSet\Control\GraphicsDrivers'; Name = 'HwSchMode'; Type = 'DWord'; On = 2; Off = 1 }) }
        @{ Key = 'FSO';               Control = 'ChkFSO';               Category = 'Performance'; Label = 'Disabling Fullscreen Optimizations';
           Entries = @(@{ Path = 'HKCU:\System\GameConfigStore'; Name = 'GameDVR_FSEBehaviorMode'; Type = 'DWord'; On = 2; Off = 0 }) }
        @{ Key = 'GameDVR';           Control = 'ChkGameDVR';           Category = 'Performance'; Label = 'Disabling Xbox Game DVR & Game Bar';
           Entries = @(
               @{ Path = 'HKCU:\System\GameConfigStore'; Name = 'GameDVR_Enabled'; Type = 'DWord'; On = 0; Off = 1 },
               @{ Path = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\GameConfigStore'; Name = 'GameDVR_Enabled'; Type = 'DWord'; On = 0; Off = 1 },
               @{ Path = 'HKLM:\Software\Policies\Microsoft\Windows\GameDVR'; Name = 'AllowGameDVR'; Type = 'DWord'; On = 0; Off = $null },
               @{ Path = 'HKCU:\Software\Microsoft\GameBar'; Name = 'UseNexusForGameBarEnabled'; Type = 'DWord'; On = 0; Off = 1 },
               @{ Path = 'HKCU:\Software\Microsoft\GameBar'; Name = 'ShowStartupPanel'; Type = 'DWord'; On = 0; Off = 1 }
           ) }
        @{ Key = 'MouseAccel';        Control = 'ChkMouseAccel';        Category = 'Performance'; Label = 'Disabling Enhance Pointer Precision';
           Entries = @(
               @{ Path = 'HKCU:\Control Panel\Mouse'; Name = 'MouseSpeed'; Type = 'String'; On = '0'; Off = '1' },
               @{ Path = 'HKCU:\Control Panel\Mouse'; Name = 'MouseThreshold1'; Type = 'String'; On = '0'; Off = '6' },
               @{ Path = 'HKCU:\Control Panel\Mouse'; Name = 'MouseThreshold2'; Type = 'String'; On = '0'; Off = '10' }
           ) }
        @{ Key = 'MenuDelay';         Control = 'ChkMenuDelay';         Category = 'Performance'; Label = 'Disabling Menu Show Delay';
           Entries = @(@{ Path = 'HKCU:\Control Panel\Desktop'; Name = 'MenuShowDelay'; Type = 'String'; On = '0'; Off = '400' }) }
        @{ Key = 'StartupDelay';      Control = 'ChkStartupDelay';      Category = 'Performance'; Label = 'Disabling Startup Delay for Apps';
           Entries = @(@{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Serialize'; Name = 'StartupDelayInMSec'; Type = 'DWord'; On = 0; Off = $null }) }
        @{ Key = 'BackgroundApps';    Control = 'ChkBackgroundApps';    Category = 'Performance'; Label = 'Disabling Apps Running in Background';
           Entries = @(
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsRunInBackground'; Type = 'DWord'; On = 2; Off = $null },
               @{ Path = 'HKCU:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy'; Name = 'LetAppsRunInBackground'; Type = 'DWord'; On = 2; Off = $null }
           ) }
        @{ Key = 'NetworkThrottling'; Control = 'ChkNetworkThrottling'; Category = 'Performance'; Label = 'Disabling Network Throttling for Gaming';
           Entries = @(@{ Path = 'HKLM:\Software\Microsoft\Windows NT\CurrentVersion\Multimedia\SystemProfile'; Name = 'NetworkThrottlingIndex'; Type = 'DWord'; On = -1; Off = 10; ReadValues = @('-1', '4294967295') }) }
        @{ Key = 'StorageSense';      Control = 'ChkStorageSense';      Category = 'Performance'; Label = 'Enabling Storage Sense';
           Entries = @(
               @{ Path = 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\StorageSense\Parameters\StoragePolicy'; Name = '01'; Type = 'DWord'; On = 1; Off = 0 },
               @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\StorageSense'; Name = 'AllowStorageSenseGlobal'; Type = 'DWord'; On = 1; Off = 0 }
           ) }
    )
}

#endregion

if ($LoadFunctionsOnly) { return }

#region Bootstrap & Pre-Flight Checks

$isActualAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

# --- Auto-Elevate and Self-Relaunch to Hide Console ---
if (-not $RunHidden) {
    $quotedScript = "`"$PSCommandPath`""
    $psArgs = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $quotedScript, "-RunHidden")
    if (-not $isActualAdmin) {
        try {
            # Ask for Admin permission
            Start-Process powershell.exe -Verb RunAs -WindowStyle Hidden -ArgumentList $psArgs
            exit
        } catch {
            # User clicked 'No' on the UAC prompt. Fall back to standard user mode.
            Start-Process powershell.exe -WindowStyle Hidden -ArgumentList $psArgs
            exit
        }
    } else {
        # Already Admin, just hide the console window
        Start-Process powershell.exe -WindowStyle Hidden -ArgumentList $psArgs
        exit
    }
}
# ------------------------------------------

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms

# --- Pre-flight Check: Ensure Winget is Installed ---
$script:WingetMissing = $false
if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
    $msgResult = [System.Windows.MessageBox]::Show("Windows Package Manager (Winget) was not found on this system.`n`nWould you like to automatically download and install it now?", "Winget Missing", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    
    if ($msgResult -eq 'Yes') {
        # Create a mini Dark Mode popup to show while downloading
        $dlWindowXaml = @"
        <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Installing Winget..." Width="400" Height="120" WindowStartupLocation="CenterScreen" WindowStyle="ToolWindow" Background="#1E1E1E" Foreground="#D4D4D4">
            <StackPanel VerticalAlignment="Center" Margin="20">
                <TextBlock Text="Downloading and installing Winget..." Margin="0,0,0,10" HorizontalAlignment="Center" FontSize="14" FontWeight="SemiBold"/>
                <ProgressBar IsIndeterminate="True" Height="15" Background="#2D2D30" Foreground="#007ACC" BorderThickness="0"/>
            </StackPanel>
        </Window>
"@
        $dlReader = (New-Object System.Xml.XmlNodeReader ([xml]$dlWindowXaml))
        $dlWindow = [Windows.Markup.XamlReader]::Load($dlReader)
        $dlWindow.Show()
        
        # Force the UI to draw on the screen before the thread freezes for the download
        try { $dlWindow.Dispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::Render) } catch {}
        
        try {
            $ProgressPreference = 'SilentlyContinue'
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            
            $bundlePath = Join-Path $env:TEMP "winget.msixbundle"
            
            # Download the latest offline installer bundle directly from Microsoft's GitHub
            Invoke-WebRequest -Uri "https://github.com/microsoft/winget-cli/releases/latest/download/Microsoft.DesktopAppInstaller_8wekyb3d8bbwe.msixbundle" -OutFile $bundlePath -UseBasicParsing
            
            # Install the Appx Package
            Add-AppxPackage -Path $bundlePath
            Remove-Item -LiteralPath $bundlePath -ErrorAction SilentlyContinue
            
            $dlWindow.Close()
            [System.Windows.MessageBox]::Show("Winget was installed successfully! Starting WinToolsUI...", "Success", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information)
        } catch {
            $dlWindow.Close()
            [System.Windows.MessageBox]::Show("Failed to install Winget. Error: $($_.Exception.Message)`n`nPlease install 'App Installer' manually from the Microsoft Store.`n`nWinToolsUI will launch with Discovery features disabled.", "Install Failed", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
            $script:WingetMissing = $true
        }
    } else {
        # User clicked No, flag winget as missing to disable UI features
        $script:WingetMissing = $true
    }
}
#endregion

#region WPF XAML Definition

# 1. Define the UI layout using XAML
[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="WinToolsUI" Height="620" Width="870" WindowStartupLocation="CenterScreen">
    <Window.Resources>
        <!-- Dark Theme Dictionary -->
        <SolidColorBrush x:Key="WindowBackground" Color="#1E1E1E"/>
        <SolidColorBrush x:Key="TextForeground" Color="#D4D4D4"/>
        <SolidColorBrush x:Key="ControlBackground" Color="#2D2D30"/>
        <SolidColorBrush x:Key="ControlBorder" Color="#3F3F46"/>
        <SolidColorBrush x:Key="AccentColor" Color="#007ACC"/>
        
        <Style TargetType="Window">
            <Setter Property="Background" Value="{StaticResource WindowBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
        </Style>
        
        <Style TargetType="TabControl">
            <Setter Property="Background" Value="{StaticResource WindowBackground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
        </Style>
        
        <Style TargetType="TabItem">
            <Setter Property="Background" Value="{StaticResource ControlBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="Padding" Value="15,8"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border Name="TabBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1,1,1,0" Margin="0,0,2,0">
                            <ContentPresenter ContentSource="Header" HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="TabBorder" Property="Background" Value="{StaticResource WindowBackground}"/>
                                <Setter Property="Foreground" Value="White"/>
                                <Setter Property="FontWeight" Value="SemiBold"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="TabBorder" Property="Background" Value="#1A1A1C"/>
                                <Setter Property="Foreground" Value="#666666"/>
                            </Trigger>
                            <MultiTrigger>
                                <MultiTrigger.Conditions>
                                    <Condition Property="IsMouseOver" Value="True"/>
                                    <Condition Property="IsSelected" Value="False"/>
                                    <Condition Property="IsEnabled" Value="True"/>
                                </MultiTrigger.Conditions>
                                <Setter TargetName="TabBorder" Property="Background" Value="{StaticResource ControlBorder}"/>
                            </MultiTrigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="Button">
            <Setter Property="Background" Value="{StaticResource ControlBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="3">
                            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter Property="Background" Value="{StaticResource ControlBorder}"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter Property="Background" Value="{StaticResource AccentColor}"/>
                                <Setter Property="Foreground" Value="White"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter Property="Background" Value="#2D2D30"/>
                                <Setter Property="Foreground" Value="#666666"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style TargetType="TextBox">
            <Setter Property="Background" Value="{StaticResource ControlBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="CaretBrush" Value="{StaticResource TextForeground}"/>
        </Style>

        <Style TargetType="DataGrid">
            <Setter Property="Background" Value="{StaticResource WindowBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="RowBackground" Value="{StaticResource WindowBackground}"/>
            <Setter Property="AlternatingRowBackground" Value="#252526"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="HorizontalGridLinesBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="VerticalGridLinesBrush" Value="{StaticResource ControlBorder}"/>
        </Style>

        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="{StaticResource ControlBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
            <Setter Property="BorderThickness" Value="0,0,1,1"/>
            <Setter Property="Padding" Value="5"/>
        </Style>

        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="Transparent"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource AccentColor}"/>
                    <Setter Property="Foreground" Value="White"/>
                </Trigger>
            </Style.Triggers>
        </Style>

        <Style TargetType="ContextMenu">
            <Setter Property="Background" Value="{StaticResource ControlBackground}"/>
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="BorderBrush" Value="{StaticResource ControlBorder}"/>
        </Style>

        <Style TargetType="MenuItem">
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
        </Style>

        <Style TargetType="Expander">
            <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
        </Style>

        <Style TargetType="StatusBar">
            <Setter Property="Background" Value="{StaticResource AccentColor}"/>
            <Setter Property="Foreground" Value="White"/>
        </Style>
    </Window.Resources>
    <Grid Margin="10">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        
        <TabControl Name="MainTabs" Grid.Row="0" Margin="0,0,0,10">
            <!-- Discover Tab -->
            <TabItem Name="DiscoverTab" Header="Discover / Install">
                <Grid Margin="10">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="3*"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="2*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    
                    <TabControl Name="DiscoverSubTabs" Grid.Row="0" Margin="0,0,0,10" Background="Transparent" BorderThickness="0">
                        <!-- Sub Tab: Search -->
                        <TabItem Header="Search Winget">
                            <Grid Margin="0,10,0,0">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>
                                
                                <!-- Search Area -->
                                <StackPanel Orientation="Horizontal" Grid.Row="0" Margin="0,0,0,10">
                                    <TextBox Name="SearchBox" Width="400" Margin="0,0,10,0" Padding="5" VerticalContentAlignment="Center"/>
                                    <Button Name="SearchBtn" Content="Search" Width="120" Padding="5"/>
                                </StackPanel>
                                
                                <!-- Search Results Grid -->
                                <DataGrid Name="DiscoverGrid" Grid.Row="1" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Extended">
                                    <DataGrid.ContextMenu>
                                        <ContextMenu>
                                            <MenuItem Name="DiscoverMenuDetails" Header="Show App Details..." />
                                        </ContextMenu>
                                    </DataGrid.ContextMenu>
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="2*"/>
                                        <DataGridTextColumn Header="ID" Binding="{Binding Id}" Width="1.5*"/>
                                        <DataGridTextColumn Header="Version" Binding="{Binding Version}" Width="*"/>
                                        <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="*"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                                
                                <!-- Add To Queue Button -->
                                <StackPanel Orientation="Horizontal" Grid.Row="2" Margin="0,10,0,0" HorizontalAlignment="Right">
                                    <Button Name="AddToQueueBtn" Content="Add Selected to Install Queue &#x2193;" Padding="8" Width="250" FontWeight="Bold"/>
                                </StackPanel>
                            </Grid>
                        </TabItem>
                        
                        <!-- Sub Tab: Templates -->
                        <TabItem Header="Quick Templates">
                            <Grid Margin="0,10,0,0">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>
                                
                                <ScrollViewer Grid.Row="0" VerticalScrollBarVisibility="Auto" Padding="0,0,10,0">
                                    <Grid>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>
                                        
                                        <!-- Column 1 -->
                                        <StackPanel Grid.Column="0" VerticalAlignment="Top">
                                            <!-- Utilities -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Utilities" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplEverything" Content="Everything Search" Tag="Winget|voidtools.Everything" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplAnyDesk" Content="AnyDesk" Tag="Winget|AnyDesk.AnyDesk" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplTightVNC" Content="TightVNC" Tag="Winget|GlavSoft.TightVNC" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplWizTree" Content="WizTree" Tag="Winget|AntibodySoftware.WizTree" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplQBittorrent" Content="qBittorrent" Tag="Winget|qBittorrent.qBittorrent" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplLocalSend" Content="LocalSend" Tag="Winget|LocalSend.LocalSend" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplFileZilla" Content="FileZilla (Choco)" Tag="Chocolatey|filezilla" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplWinSCP" Content="WinSCP" Tag="Winget|WinSCP.WinSCP" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplHeidiSQL" Content="HeidiSQL" Tag="Winget|HeidiSQL.HeidiSQL" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplDBeaver" Content="DBeaver" Tag="Winget|DBeaver.DBeaver.Community" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplVSCode" Content="VS Code" Tag="Winget|Microsoft.VisualStudioCode" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplPython" Content="Python Manager" Tag="Winget|Python.PythonInstallManager" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplGit" Content="Git" Tag="Winget|Git.Git" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                        </StackPanel>
                                        
                                        <!-- Column 2 -->
                                        <StackPanel Grid.Column="1" VerticalAlignment="Top">
                                            <!-- Browsers -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Web Browsers" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplChrome" Content="Google Chrome" Tag="Winget|Google.Chrome" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplFirefox" Content="Firefox" Tag="Winget|Mozilla.Firefox" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplEdge" Content="Microsoft Edge" Tag="Winget|Microsoft.Edge" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplBrave" Content="Brave" Tag="Winget|Brave.Brave" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplVivaldi" Content="Vivaldi" Tag="Winget|Vivaldi.Vivaldi" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                            
                                            <!-- Media -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Media" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TpliTunes" Content="iTunes" Tag="Winget|Apple.iTunes" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplVLC" Content="VLC Media Player" Tag="Winget|VideoLAN.VLC" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplWinamp" Content="Winamp" Tag="Winget|Winamp.Winamp" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplAudacity" Content="Audacity" Tag="Winget|Audacity.Audacity" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplKLite" Content="K-Lite Codecs" Tag="Winget|CodecGuide.K-LiteCodecPack.Standard" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplHandBrake" Content="HandBrake" Tag="Winget|HandBrake.HandBrake" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                        </StackPanel>
                                        
                                        <!-- Column 3 -->
                                        <StackPanel Grid.Column="2" VerticalAlignment="Top">
                                            <!-- Documents -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Documents" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplLibreOffice" Content="LibreOffice" Tag="Winget|TheDocumentFoundation.LibreOffice" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplOnlyOffice" Content="OnlyOffice" Tag="Winget|ONLYOFFICE.DesktopEditors" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplOpenOffice" Content="OpenOffice" Tag="Winget|Apache.OpenOffice" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplPDF24" Content="PDF24 Creator" Tag="Winget|geeksoftwareGmbH.PDF24Creator" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                            
                                            <!-- Imaging -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Imaging" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplKrita" Content="Krita" Tag="Winget|KDE.Krita" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplPaintNet" Content="Paint.Net" Tag="Winget|dotPDN.PaintDotNet" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplGimp" Content="GIMP" Tag="Winget|GIMP.GIMP.3" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplInkscape" Content="Inkscape" Tag="Winget|Inkscape.Inkscape" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplFastStone" Content="FastStone Viewer" Tag="Winget|FastStone.Viewer" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>

                                            <!-- Compression -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Compression" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="Tpl7zip" Content="7-Zip" Tag="Winget|7zip.7zip" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplPeaZip" Content="PeaZip" Tag="Winget|Giorgiotani.Peazip" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplWinRAR" Content="WinRAR" Tag="Winget|RARLab.WinRAR" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                        </StackPanel>

                                        <!-- Column 4 -->
                                        <StackPanel Grid.Column="3" VerticalAlignment="Top">
                                            <!-- Messaging -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Messaging" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplZoom" Content="Zoom" Tag="Winget|Zoom.Zoom" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplDiscord" Content="Discord" Tag="Winget|Discord.Discord" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplTeams" Content="Microsoft Teams" Tag="Winget|Microsoft.Teams" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplThunderbird" Content="Thunderbird" Tag="Winget|Mozilla.Thunderbird" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>

                                            <!-- Gaming -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,10">
                                                <StackPanel>
                                                    <TextBlock Text="Gaming" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplSteam" Content="Steam" Tag="Winget|Valve.Steam" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplEpic" Content="Epic Games Launcher" Tag="Winget|EpicGames.EpicGamesLauncher" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplGOG" Content="GOG Galaxy" Tag="Winget|GOG.Galaxy" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                </StackPanel>
                                            </Border>
                                        </StackPanel>
                                    </Grid>
                                </ScrollViewer>
                            </Grid>
                        </TabItem>
                    </TabControl>
                    
                    <!-- Global Queue UI (Shared across sub-tabs) -->
                    <TextBlock Grid.Row="1" Text="Installation Queue" FontWeight="SemiBold" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                    <DataGrid Name="QueueGrid" Grid.Row="2" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Extended">
                        <DataGrid.ContextMenu>
                            <ContextMenu>
                                <MenuItem Name="QueueMenuDetails" Header="Show App Details..." />
                            </ContextMenu>
                        </DataGrid.ContextMenu>
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Queued App Name" Binding="{Binding Name}" Width="2*"/>
                            <DataGridTextColumn Header="ID" Binding="{Binding Id}" Width="1.5*"/>
                            <DataGridTextColumn Header="Target Version" Binding="{Binding Version}" Width="*"/>
                            <DataGridTextColumn Header="Manager" Binding="{Binding Manager}" Width="80"/>
                        </DataGrid.Columns>
                    </DataGrid>
                    
                    <!-- Final Actions -->
                    <WrapPanel Grid.Row="3" Margin="0,10,0,0" HorizontalAlignment="Right">
                        <CheckBox Name="CreateRestorePointInstallCheck" Content="Create Restore Point" IsChecked="False" VerticalAlignment="Center" Margin="0,0,15,5" Foreground="{StaticResource TextForeground}"/>
                        <CheckBox Name="AdminInstallCheck" Content="Install for All Users (Admin)" IsChecked="True" VerticalAlignment="Center" Margin="0,0,15,5" Foreground="{StaticResource TextForeground}"/>
                        <Button Name="ImportQueueBtn" Content="Import Queue" Padding="8" Width="110" Margin="0,0,10,5"/>
                        <Button Name="ExportQueueBtn" Content="Export Queue" Padding="8" Width="110" Margin="0,0,10,5"/>
                        <Button Name="RemoveFromQueueBtn" Content="Remove from Queue" Padding="8" Width="130" Margin="0,0,10,5"/>
                        <Button Name="InstallBtn" Content="Install Queued Packages" Padding="8" Width="180" FontWeight="Bold" Foreground="#73D96B" Margin="0,0,0,5"/>
                    </WrapPanel>
                </Grid>
            </TabItem>
            
            <!-- Combined Installed & Updates Tab -->
            <TabItem Header="Installed &amp; Updates">
                <Grid Margin="10">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    <StackPanel Orientation="Horizontal" Grid.Row="0" Margin="0,0,0,10">
                        <TextBox Name="SearchInstalledBox" Width="300" Margin="0,0,10,0" Padding="5" VerticalContentAlignment="Center"/>
                        <Button Name="RefreshInstalledBtn" Content="Load Installed &amp; Check Updates" Padding="5" Width="220" Margin="0,0,10,0"/>
                    </StackPanel>
                    
                    <TabControl Name="InstalledTabs" Grid.Row="1" Margin="0,5,0,0">
                        <TabItem Header="Desktop / External Apps">
                            <DataGrid Name="InstalledGrid" AutoGenerateColumns="False" IsReadOnly="False" SelectionMode="Extended" BorderThickness="0">
                                <DataGrid.RowStyle>
                                    <Style TargetType="DataGridRow" BasedOn="{StaticResource {x:Type DataGridRow}}">
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding HasUpdate}" Value="True">
                                                <Setter Property="Background" Value="#2A4032"/>
                                            </DataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGrid.RowStyle>
                                <DataGrid.Columns>
                                    <DataGridCheckBoxColumn Binding="{Binding IsSelected, UpdateSourceTrigger=PropertyChanged}" Width="40" Header="&#x2713;">
                                        <DataGridCheckBoxColumn.ElementStyle>
                                            <Style TargetType="CheckBox">
                                                <Setter Property="HorizontalAlignment" Value="Center"/>
                                                <Setter Property="VerticalAlignment" Value="Center"/>
                                            </Style>
                                        </DataGridCheckBoxColumn.ElementStyle>
                                    </DataGridCheckBoxColumn>
                                    <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="2*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="ID" Binding="{Binding Id}" Width="1.5*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Current Version" Binding="{Binding Version}" Width="*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Available Update" Binding="{Binding Extra}" Width="*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="*" IsReadOnly="True"/>
                                </DataGrid.Columns>
                                <DataGrid.ContextMenu>
                                    <ContextMenu>
                                        <MenuItem Name="InstalledMenuDetails" Header="Show App Details..." />
                                        <MenuItem Name="InstalledMenuCopyId" Header="Copy App ID" />
                                        <MenuItem Name="InstalledMenuUninstall" Header="Uninstall" />
                                    </ContextMenu>
                                </DataGrid.ContextMenu>
                            </DataGrid>
                        </TabItem>
                        <TabItem Header="Windows / Store Apps">
                            <DataGrid Name="WindowsAppsGrid" AutoGenerateColumns="False" IsReadOnly="False" SelectionMode="Extended" BorderThickness="0">
                                <DataGrid.RowStyle>
                                    <Style TargetType="DataGridRow" BasedOn="{StaticResource {x:Type DataGridRow}}">
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding HasUpdate}" Value="True">
                                                <Setter Property="Background" Value="#2A4032"/>
                                            </DataTrigger>
                                        </Style.Triggers>
                                    </Style>
                                </DataGrid.RowStyle>
                                <DataGrid.Columns>
                                    <DataGridCheckBoxColumn Binding="{Binding IsSelected, UpdateSourceTrigger=PropertyChanged}" Width="40" Header="&#x2713;">
                                        <DataGridCheckBoxColumn.ElementStyle>
                                            <Style TargetType="CheckBox">
                                                <Setter Property="HorizontalAlignment" Value="Center"/>
                                                <Setter Property="VerticalAlignment" Value="Center"/>
                                            </Style>
                                        </DataGridCheckBoxColumn.ElementStyle>
                                    </DataGridCheckBoxColumn>
                                    <DataGridTextColumn Header="Name" Binding="{Binding Name}" Width="2*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="ID" Binding="{Binding Id}" Width="1.5*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Current Version" Binding="{Binding Version}" Width="*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Available Update" Binding="{Binding Extra}" Width="*" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="*" IsReadOnly="True"/>
                                </DataGrid.Columns>
                                <DataGrid.ContextMenu>
                                    <ContextMenu>
                                        <MenuItem Name="WindowsAppsMenuDetails" Header="Show App Details..." />
                                        <MenuItem Name="WindowsAppsMenuCopyId" Header="Copy App ID" />
                                        <MenuItem Name="WindowsAppsMenuUninstall" Header="Uninstall" />
                                    </ContextMenu>
                                </DataGrid.ContextMenu>
                            </DataGrid>
                        </TabItem>
                    </TabControl>

                    <WrapPanel Grid.Row="2" Margin="0,10,0,0" HorizontalAlignment="Right">
                        <Button Name="SelectAllInstalledBtn" Content="Select All" Padding="8" Width="90" Margin="0,0,10,5"/>
                        <Button Name="DeselectAllInstalledBtn" Content="Deselect" Padding="8" Width="90" Margin="0,0,10,5"/>
                        <CheckBox Name="CreateRestorePointUpdateCheck" Content="Create Restore Point" IsChecked="False" VerticalAlignment="Center" Margin="0,0,15,5" Foreground="{StaticResource TextForeground}"/>
                        <Button Name="UninstallBtn" Content="Uninstall Selected" Padding="8" Width="140" Foreground="#FF6B6B" FontWeight="Bold" Margin="0,0,10,5"/>
                        <Button Name="UpdateBtn" Content="Update Selected" Padding="8" Width="140" Foreground="#6BA4FF" FontWeight="Bold" Margin="0,0,10,5"/>
                        <Button Name="UpdateAllBtn" Content="Update All Apps" Padding="8" Width="140" Foreground="#73D96B" FontWeight="Bold" Margin="0,0,0,5"/>
                    </WrapPanel>
                </Grid>
            </TabItem>
            
            <!-- Optimize Tab (Combines Privacy, Performance, Customization) -->
            <TabItem Header="Optimize">
                <Grid Margin="10">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>
                    
                    <TabControl Name="OptimizeSubTabs" Grid.Row="0" Margin="0,0,0,10" BorderThickness="0" Background="Transparent">
                        <!-- Customization & Theme Sub-Tab -->
                        <TabItem Header="Customization">
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Margin="5,10,5,15">
                                    <TextBlock Text="Theme &amp; Customization" FontWeight="Bold" FontSize="18" Foreground="{StaticResource AccentColor}" Margin="0,0,0,5"/>
                                    <TextBlock Text="Personalize Windows appearance and theming (System &amp; App level)." Foreground="#AAAAAA" Margin="0,0,0,10"/>
                                    
                                    <!-- Dark Mode Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Dark Mode &amp; Theme" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkDarkSystem" Content="Enable Dark Mode for Windows (Taskbar, Start Menu)" ToolTip="Forces the Windows OS UI elements to use dark theme." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkDarkApps" Content="Enable Dark Mode for Default Apps" ToolTip="Forces supported applications and Explorer to use dark theme." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>

                                    <!-- Visual Effects Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Visual Effects &amp; Colors" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkDisableTransparency" Content="Disable Transparency Effects" ToolTip="Disables acrylic/blur effects across Windows. This can improve UI performance." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkTaskbarAccent" Content="Show Accent Color on Start Menu, Taskbar, and Action Center" ToolTip="Applies your current accent color to the Start menu and Taskbar backgrounds." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkTitlebarAccent" Content="Show Accent Color on Title Bars and Window Borders" ToolTip="Applies your current accent color to application window title bars and borders." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- Taskbar Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Taskbar Preferences" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkTaskbarLeft" Content="Align Taskbar to the Left (Windows 11)" ToolTip="Moves the Windows 11 Start Menu and taskbar icons to the left side." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkHideSearch" Content="Hide Search on Taskbar" ToolTip="Removes the Search box or icon from the taskbar." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkHideTaskView" Content="Hide Task View Button" ToolTip="Removes the Task View (virtual desktops) button from the taskbar." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkHideChat" Content="Hide Chat Button (Windows 11)" ToolTip="Removes the Microsoft Teams Chat button from the taskbar." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- Start Menu Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Start Menu Preferences" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkStartMorePins" Content="Show More Pins (Windows 11)" ToolTip="Changes the Start Menu layout to show more pinned apps and fewer recommendations." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStartHideRecentApps" Content="Hide Recently Added Apps" ToolTip="Removes the 'Recently added' list from the Start Menu." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStartHideMostUsed" Content="Hide Most Used Apps" ToolTip="Removes the 'Most used' list from the Start Menu." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStartHideRecentDocs" Content="Hide Recommended/Recent Files" ToolTip="Hides recently opened items in the Start Menu, Jump Lists, and File Explorer." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- File Explorer Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="File Explorer Preferences" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkExpHidden" Content="Show Hidden Files, Folders, and Drives" ToolTip="Displays files and folders that are marked as hidden by the system." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkExpExt" Content="Show File Extensions for Known File Types" ToolTip="Displays the file extensions (like .txt, .exe) at the end of file names." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkExpThisPC" Content="Open File Explorer to 'This PC'" ToolTip="Changes the default opening folder of File Explorer from 'Home' or 'Quick Access' to 'This PC'." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkExpCompact" Content="Enable Compact View" ToolTip="Decreases space between items in File Explorer to show more files at once." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkExpClassicMenu" Content="Use Classic Context Menu (Windows 11)" ToolTip="Restores the classic Windows 10 full right-click menu in File Explorer (Requires Explorer restart)." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                </StackPanel>
                            </ScrollViewer>
                        </TabItem>

                        <!-- Privacy & Ads Sub-Tab -->
                        <TabItem Header="Privacy &amp; Ads">
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Margin="5,10,5,15">
                                    <TextBlock Text="Privacy &amp; Ad Blocker" FontWeight="Bold" FontSize="18" Foreground="{StaticResource AccentColor}" Margin="0,0,0,5"/>
                                    <TextBlock Text="Toggle the switches below to disable telemetry tracking and system-wide advertisements. Hover over an item for details." Foreground="#AAAAAA" Margin="0,0,0,10"/>
                                    <TextBlock Name="PrivacyAdminWarning" Text="Administrator privileges are required to apply system-level privacy settings." Foreground="#FF6B6B" FontWeight="SemiBold" Visibility="Collapsed" Margin="0,0,0,15"/>
                                    
                                    <!-- Templates Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Privacy Templates" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <TextBlock Text="Quickly apply predefined combinations of privacy settings." Foreground="#AAAAAA" Margin="0,0,0,10"/>
                                            <WrapPanel>
                                                <Button Name="BtnPrivacyMinimal" Content="Minimal" ToolTip="Disables basic telemetry and OS ads without breaking functionality." Padding="15,8" Margin="0,0,10,0"/>
                                                <Button Name="BtnPrivacyStandard" Content="Standard (Recommended)" ToolTip="Balances privacy and usability. Disables tracking, AI telemetry, and suggestions." Padding="15,8" Margin="0,0,10,0" Foreground="#6BA4FF"/>
                                                <Button Name="BtnPrivacyMaximal" Content="Maximal" ToolTip="Disables all tracking, telemetry, AI, app permissions, and background features." Padding="15,8" Foreground="#FF6B6B"/>
                                            </WrapPanel>
                                        </StackPanel>
                                    </Border>

                                    <!-- Telemetry Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Telemetry &amp; Data Collection" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkTelemetry" Content="Disable Diagnostic Data &amp; Telemetry (DiagTrack)" ToolTip="Stops Windows from sending diagnostic data, typing data, and usage metrics to Microsoft." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkLocation" Content="Disable System-wide Location Services" ToolTip="Prevents Windows and apps from accessing your device's geographical location." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkActivity" Content="Disable Activity History &amp; Timeline Tracking" ToolTip="Stops Windows from tracking the files you open and websites you visit in the Timeline." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppLaunch" Content="Disable App Launch Tracking (Start/Search history)" ToolTip="Prevents Windows from personalizing your Start menu based on the apps you launch." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkLanguage" Content="Disable Language List Website Access" ToolTip="Prevents websites from seeing your locally installed languages." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkSpeech" Content="Disable Online Speech Recognition" ToolTip="Disables cloud-based speech recognition services used for dictation and Cortana." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkTailoredExp" Content="Disable Tailored Experiences (Diagnostic data-based ads)" ToolTip="Stops Microsoft from using your diagnostic data to offer tailored tips, ads, and recommendations." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkWER" Content="Disable Windows Error Reporting (Prevent crash dump uploads)" ToolTip="Stops Windows from automatically uploading crash dumps and error logs to Microsoft." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkFeedback" Content="Disable Feedback Prompts (Stop Microsoft surveys)" ToolTip="Disables those annoying 'How likely are you to recommend Windows?' popup surveys." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>

                                    <!-- O&O App Privacy Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="App Permissions &amp; Hardware Access" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkAppCamera" Content="Deny Apps Access to Camera" ToolTip="Prevents Windows apps from using your camera." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppMic" Content="Deny Apps Access to Microphone" ToolTip="Prevents Windows apps from using your microphone." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppAccountInfo" Content="Deny Apps Access to Account Info" ToolTip="Prevents apps from accessing your account name, picture, and other info." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppContacts" Content="Deny Apps Access to Contacts" ToolTip="Prevents Windows apps from reading your contacts list." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppCalendar" Content="Deny Apps Access to Calendar" ToolTip="Prevents Windows apps from reading your calendar events." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppEmail" Content="Deny Apps Access to Email" ToolTip="Prevents Windows apps from accessing and reading your emails." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppCallHistory" Content="Deny Apps Access to Call History" ToolTip="Prevents Windows apps from accessing your phone call history." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppTasks" Content="Deny Apps Access to Tasks" ToolTip="Prevents Windows apps from accessing your task lists." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAppMessages" Content="Deny Apps Access to Messages" ToolTip="Prevents Windows apps from reading or sending SMS/MMS messages." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- O&O Security & Updates Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Security Telemetry &amp; Updates" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkDefenderTelemetry" Content="Disable Windows Defender Telemetry (MAPS/Spynet)" ToolTip="Stops Defender from sending telemetry and sample files to Microsoft." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkSmartScreen" Content="Disable SmartScreen Filter" ToolTip="Disables the SmartScreen filter which sends visited URLs and downloaded file hashes to Microsoft." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkP2PUpdate" Content="Disable Windows Update Peer-to-Peer (Delivery Optimization)" ToolTip="Stops your PC from uploading Windows Updates to other PCs on the internet." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkCortana" Content="Disable Cortana (Legacy)" ToolTip="Completely disables the Cortana assistant." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkCEIP" Content="Disable Customer Experience Improvement Program (CEIP)" ToolTip="Stops Windows and installed programs from participating in the CEIP data collection." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkHandwriting" Content="Disable Typing and Inking Telemetry" ToolTip="Stops Microsoft from collecting your handwriting, typing, and dictation samples." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAutoDriverUpdate" Content="Disable Automatic Driver Updates via Windows Update" ToolTip="Prevents Windows Update from automatically overwriting your hardware drivers." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- O&O Edge Privacy Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Microsoft Edge Privacy (O&amp;O)" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkEdgeTelemetry" Content="Disable Edge Telemetry &amp; Site Tracking" ToolTip="Stops MS Edge from sending browsing data and usage metrics to Microsoft." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkEdgeCopilot" Content="Disable Edge Copilot / Discover Sidebar" ToolTip="Removes the Bing Copilot 'B' icon and sidebar from Microsoft Edge." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkEdgeSearchAds" Content="Disable Edge Search Suggestions" ToolTip="Prevents your keystrokes in the address bar from being sent to the search engine for suggestions." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- Ads Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="System Annoyances &amp; Ads" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkWorkplace" Content="Block 'Allow organization to manage device' Prompts" ToolTip="Stops the 'Allow my organization to manage my device' prompt when signing into work/school accounts." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkOneDrive" Content="Disable OneDrive Automatic Folder Backups" ToolTip="Prevents OneDrive from automatically hijacking your Desktop, Documents, and Pictures folders for backup." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkBingSearch" Content="Disable Bing Web Search in Start Menu" ToolTip="Removes Bing web search results from the Start Menu, making local searches much faster and private." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStartAds" Content="Disable Start Menu Suggestions (Promoted apps)" ToolTip="Removes 'suggested' (promoted) apps from appearing in your Start Menu." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkLockScreenAds" Content="Disable Lock Screen Tips &amp; Fun Facts (Spotlight ads)" ToolTip="Disables tips, tricks, and promotional content on the Windows Lock Screen." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkExplorerAds" Content="Disable File Explorer Notifications (OneDrive/Office 365 banners)" ToolTip="Disables promotional banners (like Office 365 offers) inside File Explorer." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkWelcomeExp" Content="Disable Windows Welcome Experience (Post-update nagging)" ToolTip="Stops the 'Let's finish setting up your device' full-screen prompt after major Windows updates." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkAdId" Content="Disable Advertising ID (Targeted app ads)" ToolTip="Prevents apps from using a unique advertising ID to show you targeted ads." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>

                                    <!-- AI & Features Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Windows Features, Security &amp; AI" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkBitLocker" Content="Prevent BitLocker Auto-Encryption (Windows 11)" ToolTip="(Windows 11) Prevents Windows from automatically encrypting your drives, which can slightly reduce SSD performance." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkCopilot" Content="Disable Windows Copilot &amp; AI Features" ToolTip="Removes the Windows Copilot icon and disables its integrated AI features." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkWidgets" Content="Disable Taskbar Widgets / News &amp; Interests" ToolTip="Removes the News &amp; Interests or Widgets panel from the Taskbar." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkMaintenance" Content="Disable Automatic System Maintenance" ToolTip="Stops Windows from running defrags, scans, and updates while the PC is idle." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>

                                    <!-- Bloatware Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Automatic Installations" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkConsumer" Content="Disable Windows Consumer Features (Prevents Candy Crush/TikTok auto-installs)" ToolTip="Prevents Windows from automatically downloading bloatware like Candy Crush or TikTok on new accounts." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- Network Box -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Network &amp; Remote Access" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkWifiSense" Content="Disable Wi-Fi Sense (Stops background open-network connections)" ToolTip="Stops your PC from automatically connecting to suggested open hotspots." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkRemoteAssist" Content="Disable Remote Assistance Connections" ToolTip="Disables the legacy Remote Assistance feature to reduce background listening ports." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                </StackPanel>
                            </ScrollViewer>
                        </TabItem>
                        
                        <!-- Performance & Gaming Sub-Tab -->
                        <TabItem Header="Performance">
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Margin="5,10,5,15">
                                    <TextBlock Text="Gaming &amp; Performance" FontWeight="Bold" FontSize="18" Foreground="{StaticResource AccentColor}" Margin="0,0,0,5"/>
                                    <TextBlock Text="Maximize your system's hardware potential, reduce input lag, and eliminate stutters. Hover over an item for details." Foreground="#AAAAAA" Margin="0,0,0,10"/>
                                    <TextBlock Name="PerfAdminWarning" Text="Administrator privileges are required to apply system-level performance settings." Foreground="#FF6B6B" FontWeight="SemiBold" Visibility="Collapsed" Margin="0,0,0,15"/>
                                    
                                    <!-- Gaming & CPU -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Gaming &amp; Processing" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkGameMode" Content="Enable Windows Game Mode" ToolTip="Stops background activities (like Windows Update) and allocates more system resources to your active game." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkCpuPriority" Content="Optimize CPU/GPU Priority &amp; System Responsiveness for Gaming" ToolTip="Adjusts Windows thread scheduling to prioritize foreground gaming apps over background tasks." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkHwSchMode" Content="Enable Hardware-Accelerated GPU Scheduling (HAGS) (Requires Restart)" ToolTip="Offloads memory management from the CPU to the GPU, improving framerates and lowering latency." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkFSO" Content="Disable Fullscreen Optimizations (Fixes stutters in older games)" ToolTip="Disables Fullscreen Optimizations globally. This can fix micro-stutters and input lag in older DirectX 9/11 games." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkGameDVR" Content="Disable Xbox Game DVR &amp; Game Bar (Reduces background usage)" ToolTip="Disables the Xbox background recording service to free up CPU/GPU resources and reduce stuttering." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- Input & UI Responsiveness -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="Input &amp; UI Responsiveness" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkMouseAccel" Content="Disable Enhance Pointer Precision (Mouse Acceleration) (Requires Restart)" ToolTip="Disables 'Enhance Pointer Precision', ensuring 1:1 raw mouse input for consistent aiming in FPS games." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkMenuDelay" Content="Disable Menu Show Delay (Instant menus)" ToolTip="Changes the default 400ms delay to 0ms so right-click context menus and submenus open instantly." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStartupDelay" Content="Disable Startup Delay for Apps (Faster boot login)" ToolTip="Removes the default 10-second delay Windows adds before launching your startup apps, speeding up login." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                    
                                    <!-- System & Network -->
                                    <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                        <StackPanel>
                                            <TextBlock Text="System &amp; Network Background Tasks" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                            <CheckBox Name="ChkBackgroundApps" Content="Disable Apps Running in Background" ToolTip="Stops UWP (Store) apps from running, updating, and sending notifications in the background while closed." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkNetworkThrottling" Content="Disable Network Throttling for Gaming" ToolTip="Removes the default limit on network packet processing, improving latency and ping for online games." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                            <CheckBox Name="ChkStorageSense" Content="Enable Storage Sense (Auto-cleanup)" ToolTip="Automatically cleans up temporary files and the recycle bin when disk space runs low." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                        </StackPanel>
                                    </Border>
                                </StackPanel>
                            </ScrollViewer>
                        </TabItem>
                    </TabControl>
                    
                    <!-- Action Buttons -->
                    <StackPanel Grid.Row="1" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
                        <CheckBox Name="CreateRestorePointOptimizeCheck" Content="Create Restore Point" IsChecked="True" VerticalAlignment="Center" Margin="0,0,15,0" Foreground="{StaticResource TextForeground}"/>
                        <Button Name="RefreshOptimizeBtn" Content="Refresh Status" Padding="15,8" Margin="0,0,10,0"/>
                        <Button Name="ApplyOptimizeBtn" Content="Apply Optimizations" Padding="15,8" Width="200" FontWeight="Bold" Foreground="#FF6B6B"/>
                    </StackPanel>
                </Grid>
            </TabItem>

            <!-- Utilities Tab -->
            <TabItem Header="Utilities">
                <TabItem.Resources>
                    <!-- Make all utility buttons pop more by defining a custom ControlTemplate for them -->
                    <Style TargetType="Button">
                        <Setter Property="Background" Value="#3E3E42"/>
                        <Setter Property="Foreground" Value="{StaticResource TextForeground}"/>
                        <Setter Property="BorderBrush" Value="#555555"/>
                        <Setter Property="BorderThickness" Value="1"/>
                        <Setter Property="FontWeight" Value="SemiBold"/>
                        <Setter Property="Cursor" Value="Hand"/>
                        <Setter Property="Template">
                            <Setter.Value>
                                <ControlTemplate TargetType="Button">
                                    <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="3">
                                        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" Margin="{TemplateBinding Padding}"/>
                                    </Border>
                                    <ControlTemplate.Triggers>
                                        <Trigger Property="IsMouseOver" Value="True">
                                            <Setter Property="Background" Value="#54545C"/>
                                        </Trigger>
                                        <Trigger Property="IsPressed" Value="True">
                                            <Setter Property="Background" Value="{StaticResource AccentColor}"/>
                                            <Setter Property="Foreground" Value="White"/>
                                        </Trigger>
                                        <Trigger Property="IsEnabled" Value="False">
                                            <Setter Property="Background" Value="#2D2D30"/>
                                            <Setter Property="Foreground" Value="#666666"/>
                                        </Trigger>
                                    </ControlTemplate.Triggers>
                                </ControlTemplate>
                            </Setter.Value>
                        </Setter>
                    </Style>
                </TabItem.Resources>
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel Margin="15,20,15,15">
                        <TextBlock Text="System Utilities" FontWeight="Bold" FontSize="18" Foreground="{StaticResource AccentColor}" Margin="0,0,0,5"/>
                        <TextBlock Name="UtilAdminWarning" Text="Administrator privileges are required for these tools." Foreground="#FF6B6B" FontWeight="SemiBold" Visibility="Collapsed" Margin="0,0,0,15"/>
                        
                        <UniformGrid Columns="2">
                            <!-- Box 1 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,15">
                                <StackPanel>
                                    <TextBlock Text="System Repair &amp; Maintenance" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Run system corruption scans and fix damaged Windows components." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilSysScanBtn" Content="Run System Scan (SFC &amp; DISM)" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilResetWUBtn" Content="Reset Windows Update" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilRestorePointBtn" Content="Create System Restore Point" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilOpenRestoreBtn" Content="Open System Restore" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilLongPathBtn" Content="Enable Long Paths" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilDisableLongPathBtn" Content="Disable Long Paths" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>

                            <!-- Box 2 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="10,0,0,15">
                                <StackPanel>
                                    <TextBlock Text="App &amp; Package Managers" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Repair broken Store apps or reset Winget repositories." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilWingetRepairBtn" Content="Repair Winget Sources" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilStoreRepairBtn" Content="Repair Microsoft Store" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilInstallChocoBtn" Content="Install Chocolatey" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>

                            <!-- Box 3 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,15">
                                <StackPanel>
                                    <TextBlock Text="System Cleanup" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Free up disk space and remove unnecessary system logs." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilDiskCleanupBtn" Content="Deep Disk Cleanup" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilClearLogsBtn" Content="Clear Event Viewer Logs" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>

                            <!-- Box 4 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="10,0,0,15">
                                <StackPanel>
                                    <TextBlock Text="Desktop &amp; UI Repair" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Fix blank icons and broken image thumbnails by rebuilding the cache." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilIconCacheBtn" Content="Rebuild Icon &amp; Thumbnail Cache" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>

                            <!-- Box 5 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,15">
                                <StackPanel>
                                    <TextBlock Text="Network Tools" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Fix network connectivity issues or enable/disable sharing protocols." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilResetNetBtn" Content="Reset Network Adapters" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilSMBBtn" Content="Enable SMBv1" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilDisableSMBBtn" Content="Disable SMBv1" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilFileSharingBtn" Content="Enable File &amp; Printer Sharing" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilDisableFileSharingBtn" Content="Disable File &amp; Printer Sharing" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>
                            
                            <!-- Box 6 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="10,0,0,15">
                                <StackPanel>
                                    <TextBlock Text="Hardware &amp; Drivers" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Download missing or outdated hardware drivers via Microsoft Update or Snappy Driver Installer." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilDriverBtn" Content="Official Microsoft Drivers" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilSDIOBtn" Content="Snappy Driver Installer (SDIO)" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>

                            <!-- Box 7 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,10,15">
                                <StackPanel>
                                    <TextBlock Text="ODBC &amp; Database Tools" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Backup and restore 32-bit and 64-bit ODBC Data Sources (System &amp; User DSNs)." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <WrapPanel>
                                        <Button Name="UtilExportODBCBtn" Content="Export ODBC Data Sources" Padding="10,8" Margin="0,0,10,10"/>
                                        <Button Name="UtilImportODBCBtn" Content="Import ODBC Data Sources" Padding="10,8" Margin="0,0,10,10"/>
                                    </WrapPanel>
                                </StackPanel>
                            </Border>
                        </UniformGrid>
                        
                    </StackPanel>
                </ScrollViewer>
            </TabItem>
            
        </TabControl>
        
        <!-- Live Console Log Expander -->
        <Expander Name="LogExpander" Grid.Row="1" Header="Live Console Log" Margin="0,0,0,5">
            <TextBox Name="LogTextBox" Height="140" IsReadOnly="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12" Background="#0C0C0C" Foreground="#CCCCCC" BorderBrush="{StaticResource ControlBorder}" TextWrapping="NoWrap" Margin="0,5,0,0"/>
        </Expander>

        <StatusBar Grid.Row="2">
            <StatusBarItem>
                <ProgressBar Name="JobProgress" Width="150" Height="15" IsIndeterminate="False" Visibility="Hidden" Margin="0,0,10,0"/>
            </StatusBarItem>
            <StatusBarItem>
                <Button Name="StopJobBtn" Content="Stop" Padding="15,2" Background="#FF4444" Foreground="White" FontWeight="Bold" Visibility="Hidden" Margin="0,0,10,0"/>
            </StatusBarItem>
            <StatusBarItem>
                <TextBlock Name="StatusText" Text="Ready." FontWeight="SemiBold" Foreground="White"/>
            </StatusBarItem>
            <StatusBarItem HorizontalAlignment="Right" HorizontalContentAlignment="Right">
                <TextBlock Name="NetworkStatusText" Text="" FontWeight="Bold" Margin="15,0,10,0"/>
            </StatusBarItem>
        </StatusBar>
    </Grid>
</Window>
"@

#endregion

#region UI Initialization & Element Binding

# 2. Load the XAML into PowerShell
$reader = (New-Object System.Xml.XmlNodeReader $xaml)
$Window = [Windows.Markup.XamlReader]::Load($reader)

$script:OptimizeRegistryMap = Get-OptimizeRegistryMap

# Map XAML elements to PowerShell variables
$MainTabs = $Window.FindName("MainTabs")
$DiscoverTab = $Window.FindName("DiscoverTab")
$SearchBox = $Window.FindName("SearchBox")
$SearchBtn = $Window.FindName("SearchBtn")
$DiscoverGrid = $Window.FindName("DiscoverGrid")
$DiscoverMenuDetails = $Window.FindName("DiscoverMenuDetails")

$AddToQueueBtn = $Window.FindName("AddToQueueBtn")
$QueueGrid = $Window.FindName("QueueGrid")
$QueueMenuDetails = $Window.FindName("QueueMenuDetails")
$RemoveFromQueueBtn = $Window.FindName("RemoveFromQueueBtn")
$ImportQueueBtn = $Window.FindName("ImportQueueBtn")
$ExportQueueBtn = $Window.FindName("ExportQueueBtn")
$CreateRestorePointInstallCheck = $Window.FindName("CreateRestorePointInstallCheck")
$AdminInstallCheck = $Window.FindName("AdminInstallCheck")
$InstallBtn = $Window.FindName("InstallBtn")

# Fetch all template checkboxes programmatically
$TemplateNames = @(
    "TplChrome", "TplFirefox", "TplEdge", "TplBrave", "TplVivaldi",
    "TplLibreOffice", "TplOnlyOffice", "TplOpenOffice", "TplPDF24",
    "TplZoom", "TplDiscord", "TplTeams", "TplThunderbird",
    "Tpl7zip", "TplPeaZip", "TplWinRAR",
    "TpliTunes", "TplVLC", "TplWinamp", "TplAudacity", "TplKLite", "TplHandBrake",
    "TplKrita", "TplPaintNet", "TplGimp", "TplInkscape", "TplFastStone",
    "TplEverything", "TplAnyDesk", "TplTightVNC", "TplWizTree", "TplQBittorrent", "TplLocalSend", "TplFileZilla", "TplWinSCP", "TplHeidiSQL", "TplDBeaver", "TplVSCode", "TplPython", "TplGit",
    "TplSteam", "TplEpic", "TplGOG"
)

$TemplateCheckboxes = @()
foreach ($name in $TemplateNames) {
    $chk = $Window.FindName($name)
    if ($chk) { $TemplateCheckboxes += $chk }
}

# Utilities UI Map
$UtilAdminWarning = $Window.FindName("UtilAdminWarning")
$UtilSysScanBtn = $Window.FindName("UtilSysScanBtn")
$UtilResetWUBtn = $Window.FindName("UtilResetWUBtn")
$UtilRestorePointBtn = $Window.FindName("UtilRestorePointBtn")
$UtilOpenRestoreBtn = $Window.FindName("UtilOpenRestoreBtn")
$UtilLongPathBtn = $Window.FindName("UtilLongPathBtn")
$UtilDisableLongPathBtn = $Window.FindName("UtilDisableLongPathBtn")
$UtilResetNetBtn = $Window.FindName("UtilResetNetBtn")
$UtilSMBBtn = $Window.FindName("UtilSMBBtn")
$UtilDisableSMBBtn = $Window.FindName("UtilDisableSMBBtn")
$UtilFileSharingBtn = $Window.FindName("UtilFileSharingBtn")
$UtilDisableFileSharingBtn = $Window.FindName("UtilDisableFileSharingBtn")
$UtilDriverBtn = $Window.FindName("UtilDriverBtn")
$UtilSDIOBtn = $Window.FindName("UtilSDIOBtn")
$UtilWingetRepairBtn = $Window.FindName("UtilWingetRepairBtn")
$UtilStoreRepairBtn = $Window.FindName("UtilStoreRepairBtn")
$UtilInstallChocoBtn = $Window.FindName("UtilInstallChocoBtn")
$UtilDiskCleanupBtn = $Window.FindName("UtilDiskCleanupBtn")
$UtilClearLogsBtn = $Window.FindName("UtilClearLogsBtn")
$UtilIconCacheBtn = $Window.FindName("UtilIconCacheBtn")
$UtilExportODBCBtn = $Window.FindName("UtilExportODBCBtn")
$UtilImportODBCBtn = $Window.FindName("UtilImportODBCBtn")

# Privacy & Optimize UI Map
$PrivacyAdminWarning = $Window.FindName("PrivacyAdminWarning")
$PerfAdminWarning = $Window.FindName("PerfAdminWarning")

$BtnPrivacyMinimal = $Window.FindName("BtnPrivacyMinimal")
$BtnPrivacyStandard = $Window.FindName("BtnPrivacyStandard")
$BtnPrivacyMaximal = $Window.FindName("BtnPrivacyMaximal")

# Customization Checkboxes
$ChkDarkSystem = $Window.FindName("ChkDarkSystem")
$ChkDarkApps = $Window.FindName("ChkDarkApps")
$ChkDisableTransparency = $Window.FindName("ChkDisableTransparency")
$ChkTaskbarAccent = $Window.FindName("ChkTaskbarAccent")
$ChkTitlebarAccent = $Window.FindName("ChkTitlebarAccent")
$ChkTaskbarLeft = $Window.FindName("ChkTaskbarLeft")
$ChkHideSearch = $Window.FindName("ChkHideSearch")
$ChkHideTaskView = $Window.FindName("ChkHideTaskView")
$ChkHideChat = $Window.FindName("ChkHideChat")
$ChkStartMorePins = $Window.FindName("ChkStartMorePins")
$ChkStartHideRecentApps = $Window.FindName("ChkStartHideRecentApps")
$ChkStartHideMostUsed = $Window.FindName("ChkStartHideMostUsed")
$ChkStartHideRecentDocs = $Window.FindName("ChkStartHideRecentDocs")
$ChkExpHidden = $Window.FindName("ChkExpHidden")
$ChkExpExt = $Window.FindName("ChkExpExt")
$ChkExpThisPC = $Window.FindName("ChkExpThisPC")
$ChkExpCompact = $Window.FindName("ChkExpCompact")
$ChkExpClassicMenu = $Window.FindName("ChkExpClassicMenu")

# Privacy Checkboxes
$ChkTelemetry = $Window.FindName("ChkTelemetry")
$ChkLocation = $Window.FindName("ChkLocation")
$ChkActivity = $Window.FindName("ChkActivity")
$ChkAppLaunch = $Window.FindName("ChkAppLaunch")
$ChkLanguage = $Window.FindName("ChkLanguage")
$ChkSpeech = $Window.FindName("ChkSpeech")
$ChkTailoredExp = $Window.FindName("ChkTailoredExp")
$ChkWER = $Window.FindName("ChkWER")
$ChkFeedback = $Window.FindName("ChkFeedback")
$ChkWorkplace = $Window.FindName("ChkWorkplace")
$ChkOneDrive = $Window.FindName("ChkOneDrive")
$ChkBingSearch = $Window.FindName("ChkBingSearch")
$ChkStartAds = $Window.FindName("ChkStartAds")
$ChkLockScreenAds = $Window.FindName("ChkLockScreenAds")
$ChkExplorerAds = $Window.FindName("ChkExplorerAds")
$ChkWelcomeExp = $Window.FindName("ChkWelcomeExp")
$ChkAdId = $Window.FindName("ChkAdId")
$ChkBitLocker = $Window.FindName("ChkBitLocker")
$ChkCopilot = $Window.FindName("ChkCopilot")
$ChkWidgets = $Window.FindName("ChkWidgets")
$ChkMaintenance = $Window.FindName("ChkMaintenance")
$ChkConsumer = $Window.FindName("ChkConsumer")
$ChkWifiSense = $Window.FindName("ChkWifiSense")
$ChkRemoteAssist = $Window.FindName("ChkRemoteAssist")

# O&O Privacy Checkboxes
$ChkAppCamera = $Window.FindName("ChkAppCamera")
$ChkAppMic = $Window.FindName("ChkAppMic")
$ChkAppAccountInfo = $Window.FindName("ChkAppAccountInfo")
$ChkAppContacts = $Window.FindName("ChkAppContacts")
$ChkAppCalendar = $Window.FindName("ChkAppCalendar")
$ChkAppEmail = $Window.FindName("ChkAppEmail")
$ChkAppCallHistory = $Window.FindName("ChkAppCallHistory")
$ChkAppTasks = $Window.FindName("ChkAppTasks")
$ChkAppMessages = $Window.FindName("ChkAppMessages")
$ChkDefenderTelemetry = $Window.FindName("ChkDefenderTelemetry")
$ChkSmartScreen = $Window.FindName("ChkSmartScreen")
$ChkP2PUpdate = $Window.FindName("ChkP2PUpdate")
$ChkCortana = $Window.FindName("ChkCortana")
$ChkCEIP = $Window.FindName("ChkCEIP")
$ChkHandwriting = $Window.FindName("ChkHandwriting")
$ChkAutoDriverUpdate = $Window.FindName("ChkAutoDriverUpdate")
$ChkEdgeTelemetry = $Window.FindName("ChkEdgeTelemetry")
$ChkEdgeCopilot = $Window.FindName("ChkEdgeCopilot")
$ChkEdgeSearchAds = $Window.FindName("ChkEdgeSearchAds")

# Performance Checkboxes
$ChkGameMode = $Window.FindName("ChkGameMode")
$ChkCpuPriority = $Window.FindName("ChkCpuPriority")
$ChkHwSchMode = $Window.FindName("ChkHwSchMode")
$ChkFSO = $Window.FindName("ChkFSO")
$ChkGameDVR = $Window.FindName("ChkGameDVR")
$ChkMouseAccel = $Window.FindName("ChkMouseAccel")
$ChkMenuDelay = $Window.FindName("ChkMenuDelay")
$ChkStartupDelay = $Window.FindName("ChkStartupDelay")
$ChkBackgroundApps = $Window.FindName("ChkBackgroundApps")
$ChkNetworkThrottling = $Window.FindName("ChkNetworkThrottling")
$ChkStorageSense = $Window.FindName("ChkStorageSense")

$RefreshOptimizeBtn = $Window.FindName("RefreshOptimizeBtn")
$ApplyOptimizeBtn = $Window.FindName("ApplyOptimizeBtn")
$CreateRestorePointOptimizeCheck = $Window.FindName("CreateRestorePointOptimizeCheck")

$CreateRestorePointUpdateCheck = $Window.FindName("CreateRestorePointUpdateCheck")

# --- Privacy Templates Logic ---
$AllPrivacyChecks = @(
    $ChkTelemetry, $ChkLocation, $ChkActivity, $ChkAppLaunch, $ChkLanguage, $ChkSpeech, $ChkTailoredExp, 
    $ChkWER, $ChkFeedback, $ChkWorkplace, $ChkOneDrive, $ChkBingSearch, $ChkStartAds, $ChkLockScreenAds, 
    $ChkExplorerAds, $ChkWelcomeExp, $ChkAdId, $ChkBitLocker, $ChkCopilot, $ChkWidgets, $ChkMaintenance, 
    $ChkConsumer, $ChkWifiSense, $ChkRemoteAssist,
    $ChkAppCamera, $ChkAppMic, $ChkAppAccountInfo, $ChkAppContacts, $ChkAppCalendar, $ChkAppEmail, 
    $ChkAppCallHistory, $ChkAppTasks, $ChkAppMessages,
    $ChkDefenderTelemetry, $ChkSmartScreen, $ChkP2PUpdate, $ChkCortana, $ChkCEIP, $ChkHandwriting, 
    $ChkAutoDriverUpdate, $ChkEdgeTelemetry, $ChkEdgeCopilot, $ChkEdgeSearchAds
)

$BtnPrivacyMinimal.Add_Click({
    $MinimalChecks = @(
        $ChkTelemetry, $ChkTailoredExp, $ChkStartAds, $ChkLockScreenAds, $ChkExplorerAds, $ChkWelcomeExp, 
        $ChkAdId, $ChkConsumer, $ChkCEIP, $ChkEdgeTelemetry, $ChkEdgeSearchAds
    )
    foreach ($chk in $AllPrivacyChecks) { $chk.IsChecked = $false }
    foreach ($chk in $MinimalChecks) { $chk.IsChecked = $true }
    $StatusText.Text = "Minimal privacy template selected. Click 'Apply Optimizations' to save."
})

$BtnPrivacyStandard.Add_Click({
    $StandardChecks = @(
        $ChkTelemetry, $ChkTailoredExp, $ChkStartAds, $ChkLockScreenAds, $ChkExplorerAds, $ChkWelcomeExp, 
        $ChkAdId, $ChkConsumer, $ChkCEIP, $ChkEdgeTelemetry, $ChkEdgeSearchAds,
        $ChkLocation, $ChkActivity, $ChkAppLaunch, $ChkLanguage, $ChkSpeech, $ChkWER, $ChkFeedback, 
        $ChkBingSearch, $ChkWidgets, $ChkWifiSense, $ChkP2PUpdate, $ChkCortana, $ChkHandwriting
    )
    foreach ($chk in $AllPrivacyChecks) { $chk.IsChecked = $false }
    foreach ($chk in $StandardChecks) { $chk.IsChecked = $true }
    $StatusText.Text = "Standard privacy template selected. Click 'Apply Optimizations' to save."
})

$BtnPrivacyMaximal.Add_Click({
    $warnMsg = "The Maximal privacy template will also select security and hardware-impacting options:`n`n" +
               "- Disable SmartScreen Filter (reduces phishing/malware protection)`n" +
               "- Disable Windows Defender Telemetry (MAPS/Spynet)`n" +
               "- Prevent BitLocker Auto-Encryption`n" +
               "- Deny apps access to Camera and Microphone`n`n" +
               "Select all Maximal privacy options?"
    $res = [System.Windows.MessageBox]::Show($warnMsg, "Confirm Maximal Privacy Template", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($res -eq 'Yes') {
        foreach ($chk in $AllPrivacyChecks) { $chk.IsChecked = $true }
        $StatusText.Text = "Maximal privacy template selected. Click 'Apply Optimizations' to save."
    }
})

# --- Apply Admin Status to UI ---
if ($isActualAdmin) {
    $Window.Title = "WinToolsUI (Administrator)"
    $AdminInstallCheck.IsChecked = $true
    $AdminInstallCheck.IsEnabled = $true
    
    $CreateRestorePointInstallCheck.IsEnabled = $true
    $CreateRestorePointUpdateCheck.IsEnabled = $true
    $CreateRestorePointOptimizeCheck.IsEnabled = $true
} else {
    $Window.Title = "WinToolsUI (Standard User)"
    $AdminInstallCheck.IsChecked = $false
    $AdminInstallCheck.IsEnabled = $false
    $AdminInstallCheck.Content = "Install for Current User (No Admin)"
    $AdminInstallCheck.ToolTip = "You declined the Administrator prompt. Installations are limited to the current user."
    $AdminInstallCheck.Foreground = "#888888"
    
    $CreateRestorePointInstallCheck.IsEnabled = $false
    $CreateRestorePointInstallCheck.ToolTip = "Administrator privileges are required to create Restore Points."
    $CreateRestorePointInstallCheck.Foreground = "#888888"
    
    $CreateRestorePointUpdateCheck.IsEnabled = $false
    $CreateRestorePointUpdateCheck.ToolTip = "Administrator privileges are required to create Restore Points."
    $CreateRestorePointUpdateCheck.Foreground = "#888888"
    
    $CreateRestorePointOptimizeCheck.IsEnabled = $false
    $CreateRestorePointOptimizeCheck.ToolTip = "Administrator privileges are required to create Restore Points."
    $CreateRestorePointOptimizeCheck.Foreground = "#888888"
    
    # Disable Utilities if not admin
    $UtilAdminWarning.Visibility = 'Visible'
    $UtilSysScanBtn.IsEnabled = $false
    $UtilResetWUBtn.IsEnabled = $false
    $UtilRestorePointBtn.IsEnabled = $false
    $UtilOpenRestoreBtn.IsEnabled = $false
    $UtilLongPathBtn.IsEnabled = $false
    $UtilDisableLongPathBtn.IsEnabled = $false
    $UtilResetNetBtn.IsEnabled = $false
    $UtilSMBBtn.IsEnabled = $false
    $UtilDisableSMBBtn.IsEnabled = $false
    $UtilFileSharingBtn.IsEnabled = $false
    $UtilDisableFileSharingBtn.IsEnabled = $false
    $UtilDriverBtn.IsEnabled = $false
    $UtilSDIOBtn.IsEnabled = $false
    $UtilWingetRepairBtn.IsEnabled = $false
    $UtilStoreRepairBtn.IsEnabled = $false
    $UtilInstallChocoBtn.IsEnabled = $false
    $UtilDiskCleanupBtn.IsEnabled = $false
    $UtilClearLogsBtn.IsEnabled = $false
    $UtilIconCacheBtn.IsEnabled = $false
    $UtilExportODBCBtn.IsEnabled = $false
    $UtilImportODBCBtn.IsEnabled = $false
    
    # Disable Optimize (Privacy/Performance) if not admin
    $PrivacyAdminWarning.Visibility = 'Visible'
    $PerfAdminWarning.Visibility = 'Visible'
    $ApplyOptimizeBtn.IsEnabled = $false
}

# --- Apply Winget Missing Status to UI ---
if ($script:WingetMissing) {
    # Disable the Discover tab completely
    $DiscoverTab.IsEnabled = $false
    $DiscoverTab.Header = "Discover (Winget Required)"
    $DiscoverTab.ToolTip = "Winget is not installed on this system."
    
    # Switch the starting active tab to the 'Installed & Updates' tab
    $MainTabs.SelectedIndex = 1 
    
    # Disable the Winget repair utility button
    $UtilWingetRepairBtn.IsEnabled = $false
}

$RefreshInstalledBtn = $Window.FindName("RefreshInstalledBtn")
$SelectAllInstalledBtn = $Window.FindName("SelectAllInstalledBtn")
$DeselectAllInstalledBtn = $Window.FindName("DeselectAllInstalledBtn")
$UninstallBtn = $Window.FindName("UninstallBtn")
$UpdateBtn = $Window.FindName("UpdateBtn")
$UpdateAllBtn = $Window.FindName("UpdateAllBtn")
$SearchInstalledBox = $Window.FindName("SearchInstalledBox")
$InstalledTabs = $Window.FindName("InstalledTabs")
$InstalledGrid = $Window.FindName("InstalledGrid")
$InstalledMenuDetails = $Window.FindName("InstalledMenuDetails")
$InstalledMenuCopyId = $Window.FindName("InstalledMenuCopyId")
$InstalledMenuUninstall = $Window.FindName("InstalledMenuUninstall")

$WindowsAppsGrid = $Window.FindName("WindowsAppsGrid")
$WindowsAppsMenuDetails = $Window.FindName("WindowsAppsMenuDetails")
$WindowsAppsMenuCopyId = $Window.FindName("WindowsAppsMenuCopyId")
$WindowsAppsMenuUninstall = $Window.FindName("WindowsAppsMenuUninstall")

$LogExpander = $Window.FindName("LogExpander")
$LogTextBox = $Window.FindName("LogTextBox")

$JobProgress = $Window.FindName("JobProgress")
$StopJobBtn = $Window.FindName("StopJobBtn")
$StatusText = $Window.FindName("StatusText")
$NetworkStatusText = $Window.FindName("NetworkStatusText")

# --- Initialize the Observable Queue ---
$script:InstallQueue = New-Object System.Collections.ObjectModel.ObservableCollection[object]
$QueueGrid.ItemsSource = $script:InstallQueue

# --- Bind Quick Templates Checkboxes to Queue ---
foreach ($chk in $TemplateCheckboxes) {
    # When checked, add to queue
    $chk.Add_Checked({
        $source = $this
        $tagData = $source.Tag -split '\|'
        $mgr = $tagData[0]
        $id = $tagData[1]
        $name = $source.Content

        $exists = $false
        foreach ($q in $script:InstallQueue) {
            if ($q.Id -eq $id) { $exists = $true; break }
        }
        if (-not $exists) {
            $script:InstallQueue.Add([PSCustomObject]@{Name=$name; Id=$id; Version="Latest"; Manager=$mgr})
        }
    })

    # When unchecked, remove from queue
    $chk.Add_Unchecked({
        $source = $this
        $tagData = $source.Tag -split '\|'
        $id = $tagData[1]

        $toRemove = $null
        foreach ($q in $script:InstallQueue) {
            if ($q.Id -eq $id) {
                $toRemove = $q
                break
            }
        }
        if ($toRemove -ne $null) {
            $script:InstallQueue.Remove($toRemove) | Out-Null
        }
    })
}

#endregion

#region Background Runspace Engine

# 3. Setup the Background Runspace (The Backend Engine)
$syncHash = [hashtable]::Synchronized(@{})
$syncHash.LogQueue = [System.Collections.Concurrent.ConcurrentQueue[string]]::new()
$syncHash.AppPath = if ($PSCommandPath) { Split-Path -Parent $PSCommandPath } else { $PWD.Path }
$syncHash.IsOnline = $null
$syncHash.StopPoller = $false

function New-WorkerRunspace {
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $sharedFunctions = @(
        'Format-WingetLogLine',
        'ConvertFrom-WingetOutput',
        'ConvertFrom-ChocoOutput',
        'ConvertFrom-ChocoOutdated',
        'Split-CommandLine',
        'Get-OptimizeRegistryMap'
    )
    foreach ($fnName in $sharedFunctions) {
        $fnItem = Get-Item "Function:\$fnName" -ErrorAction SilentlyContinue
        if ($fnItem) {
            $iss.Commands.Add((New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($fnName, $fnItem.Definition)))
        }
    }
    $rs = [runspacefactory]::CreateRunspace($iss)
    $rs.Open()
    $rs.SessionStateProxy.SetVariable("syncHash", $syncHash)
    return $rs
}

$script:runspace = New-WorkerRunspace
$script:psInstance = $null
$script:asyncResult = $null
$script:IsJobRunning = $false
$script:WasJobStopped = $false
$script:AllInstalledApps = $null

# 4. Define the Universal Background Job
$bgJobBlock = {
    param($Action, $Query, $Id, $Hash, $IsAdmin, $CreateRestore, $Manager)

    $ProgressPreference = 'SilentlyContinue'
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8

    function Write-FilteredLog {
        param($raw)
        $res = Format-WingetLogLine -RawLine $raw
        if ($res.Skip) { return }
        if ($res.IsProgress -and $null -ne $res.Progress) {
            $Hash.Progress = $res.Progress
        }
        $Hash.LogQueue.Enqueue($res.Text)
    }

    function Invoke-RegCommand {
        param([string]$Arguments)
        $procInfo = New-Object System.Diagnostics.ProcessStartInfo
        $procInfo.FileName = "reg.exe"
        $procInfo.Arguments = $Arguments
        $procInfo.RedirectStandardOutput = $true
        $procInfo.RedirectStandardError = $true
        $procInfo.UseShellExecute = $false
        $procInfo.CreateNoWindow = $true

        $process = [System.Diagnostics.Process]::Start($procInfo)
        # Read streams asynchronously BEFORE WaitForExit to prevent pipe buffer deadlocks
        $stdoutTask = $process.StandardOutput.ReadToEndAsync()
        $stderrTask = $process.StandardError.ReadToEndAsync()
        $process.WaitForExit()
        $stdout = $stdoutTask.Result
        $stderr = $stderrTask.Result
        $exitCode = $process.ExitCode
        $process.Dispose()
        return [PSCustomObject]@{ ExitCode = $exitCode; StdOut = $stdout.Trim(); StdErr = $stderr.Trim() }
    }

    function Install-ChocolateySafe {
        $tempScript = Join-Path $env:TEMP ("choco-install-" + [guid]::NewGuid().ToString("N") + ".ps1")
        try {
            Set-ExecutionPolicy Bypass -Scope Process -Force
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072
            Invoke-WebRequest -Uri "https://community.chocolatey.org/install.ps1" -OutFile $tempScript -UseBasicParsing -ErrorAction Stop
            & $tempScript 2>&1 | Out-String -Stream | ForEach-Object { Write-FilteredLog $_ }
            $env:Path = [System.Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path", "User")
            return $true
        } finally {
            if (Test-Path -LiteralPath $tempScript) { Remove-Item -LiteralPath $tempScript -Force -ErrorAction SilentlyContinue }
        }
    }

    function Get-ChocoListArgs {
        try {
            $verRaw = (& choco --version 2>$null | Select-Object -First 1)
            if ($verRaw -match '^(\d+)\.') {
                if ([int]$matches[1] -ge 2) { return @("list", "-r") }
            }
        } catch {}
        return @("list", "-l", "-r")
    }

    # Helper to create restore points and bypass the Windows 24-hour limit
    function New-BypassRestorePoint($Desc) {
        try {
            Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction SilentlyContinue
            $srKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SystemRestore"
            if (-not (Test-Path $srKey)) { New-Item -Path $srKey -Force -ErrorAction SilentlyContinue | Out-Null }
            Set-ItemProperty -Path $srKey -Name "SystemRestorePointCreationFrequency" -Value 0 -Type DWord -ErrorAction SilentlyContinue

            Checkpoint-Computer -Description $Desc -RestorePointType "MODIFY_SETTINGS" -ErrorAction Stop
            $Hash.LogQueue.Enqueue("System Restore Point created successfully.")
            return $true
        } catch {
            $Hash.LogQueue.Enqueue("Warning: Failed to create restore point ($($_.Exception.Message)).")
            return $false
        }
    }

    try {
        switch ($Action) {
            'Search' {
                $combinedResults = @()
                
                # 1. Winget Search
                $sysLocale = (Get-Culture).Name                     
                $langOnly = (Get-Culture).TwoLetterISOLanguageName   
                
                $rawWinget = @()
                $Hash.LogQueue.Enqueue(">>> Executing: winget search ""$Query""")
                $wingetArgs = @("search", $Query, "--count", "40", "--accept-source-agreements", "--disable-interactivity")
                & winget @wingetArgs 2>&1 | ForEach-Object {
                    $line = $_.ToString()
                    Write-FilteredLog $line
                    $rawWinget += $line
                }
                
                $parsedWinget = ConvertFrom-WingetOutput $rawWinget
                
                foreach ($item in $parsedWinget) {
                    $hasLocaleSuffix = $item.Id -match '\.([a-z]{2}-[A-Z]{2}|[a-z]{2})$'
                    if (-not $hasLocaleSuffix) {
                        $combinedResults += $item
                    } elseif ($item.Id -match "\.($sysLocale|$langOnly|en-US|en-GB|en)$") {
                        $combinedResults += $item
                    }
                }
                
                # 2. Chocolatey Search (if available)
                if (Get-Command choco -ErrorAction SilentlyContinue) {
                    $Hash.LogQueue.Enqueue(">>> Executing: choco search $Query")
                    $rawChoco = @()
                    & choco search $Query -r 2>&1 | ForEach-Object {
                        $line = $_.ToString()
                        $rawChoco += $line
                        Write-FilteredLog $line
                    }
                    
                    # Parse the raw output and add it to the combined results
                    $parsedChoco = ConvertFrom-ChocoOutput $rawChoco
                    $combinedResults += $parsedChoco
                }
                
                $Hash.Result = $combinedResults
            }
            'Installed' {
                $combinedResults = @()
                
                # 1. Fetch Chocolatey Packages (if available)
                if (Get-Command choco -ErrorAction SilentlyContinue) {
                    $chocoListArgs = Get-ChocoListArgs
                    $Hash.LogQueue.Enqueue(">>> Executing: choco $($chocoListArgs -join ' ')")
                    $rawChoco = [System.Collections.Generic.List[string]]::new()
                    & choco @chocoListArgs 2>&1 | ForEach-Object {
                        $rawChoco.Add($_.ToString())
                    }
                    $parsedChoco = ConvertFrom-ChocoOutput $rawChoco

                    $Hash.LogQueue.Enqueue(">>> Checking for outdated packages...")
                    $rawOutdated = [System.Collections.Generic.List[string]]::new()
                    & choco outdated -r 2>&1 | ForEach-Object {
                        $rawOutdated.Add($_.ToString())
                    }
                    $updates = ConvertFrom-ChocoOutdated $rawOutdated

                    # Merge updates
                    foreach ($p in $parsedChoco) {
                        if ($updates.ContainsKey($p.Id)) {
                            $p.HasUpdate = $true
                            $p.Extra = $updates[$p.Id]
                        }
                    }
                    $combinedResults += $parsedChoco
                }

                # 2. Fetch Winget Packages (or Fallback to Native)
                if (Get-Command winget -ErrorAction SilentlyContinue) {
                    $rawWinget = [System.Collections.Generic.List[string]]::new()
                    $Hash.LogQueue.Enqueue(">>> Executing: winget list")
                    $wingetArgs = @("list", "--accept-source-agreements", "--disable-interactivity")
                    & winget @wingetArgs 2>&1 | ForEach-Object {
                        $line = $_.ToString()
                        Write-FilteredLog $line
                        $rawWinget.Add($line)
                    }
                    $parsedWinget = ConvertFrom-WingetOutput $rawWinget

                    foreach ($p in $parsedWinget) {
                        if ($p.Source -ne 'chocolatey') {
                            $combinedResults += $p
                        }
                    }
                } else {
                    $Hash.LogQueue.Enqueue(">>> Winget not found. Loading installed apps natively via Registry & Appx...")

                    $regPaths = @(
                        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
                        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
                        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
                    )

                    $nativeApps = [System.Collections.Generic.List[psobject]]::new()
                    foreach ($path in $regPaths) {
                        Get-ItemProperty $path -ErrorAction SilentlyContinue | Where-Object { -not [string]::IsNullOrWhiteSpace($_.DisplayName) } | ForEach-Object {
                            $uString = if ($_.QuietUninstallString) { $_.QuietUninstallString } else { $_.UninstallString }
                            if (-not [string]::IsNullOrWhiteSpace($uString)) {
                                $nativeApps.Add([PSCustomObject]@{
                                    Name             = $_.DisplayName
                                    Id               = $_.PSChildName
                                    Version          = if ($_.DisplayVersion) { $_.DisplayVersion } else { "Unknown" }
                                    Extra            = ""
                                    Source           = "Registry (Native)"
                                    HasUpdate        = $false
                                    Manager          = "Native"
                                    UninstallCommand = $uString
                                    IsSelected       = $false
                                })
                            }
                        }
                    }
                    $combinedResults += @($nativeApps | Group-Object Name | ForEach-Object { $_.Group[0] })

                    if ($IsAdmin) {
                        $appxPackages = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue
                    } else {
                        $appxPackages = Get-AppxPackage -ErrorAction SilentlyContinue
                    }

                    $appxPackages | Where-Object { $_.IsFramework -eq $false -and $_.NonRemovable -eq $false } | ForEach-Object {
                        $combinedResults += [PSCustomObject]@{
                            Name             = $_.Name
                            Id               = $_.PackageFullName
                            Version          = $_.Version
                            Extra            = ""
                            Source           = "Appx (Native)"
                            HasUpdate        = $false
                            Manager          = "NativeAppx"
                            UninstallCommand = $null
                            IsSelected       = $false
                        }
                    }
                }

                $Hash.Result = $combinedResults
            }
            'Install' {
                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before installation...")
                    New-BypassRestorePoint -Desc "WinToolsUI Install" | Out-Null
                }

                # --- Auto-Install Chocolatey if needed by the Queue ---
                $needsChoco = $false
                foreach ($item in @($Id)) {
                    $mgr = if ($item -is [string]) { $Manager } else { $item.Manager }
                    if ($mgr -eq 'Chocolatey') { $needsChoco = $true; break }
                }

                if ($needsChoco -and -not (Get-Command choco -ErrorAction SilentlyContinue)) {
                    $Hash.LogQueue.Enqueue("`r`n>>> Chocolatey is required for queued packages but is not installed.")
                    $Hash.LogQueue.Enqueue(">>> Installing Chocolatey Package Manager first...")
                    try {
                        Install-ChocolateySafe | Out-Null
                        $Hash.LogQueue.Enqueue("[+] Chocolatey installed successfully. Continuing with package queue...")
                    } catch {
                        $Hash.LogQueue.Enqueue("[-] Failed to install Chocolatey: $($_.Exception.Message)")
                    }
                }
                # ------------------------------------------------------

                foreach ($item in @($Id)) {
                    if ($item -is [string]) { $targetId = $item; $mgr = $Manager } else { $targetId = $item.Id; $mgr = $item.Manager }

                    if ($mgr -eq 'Chocolatey') {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: choco install $targetId")
                        & choco install $targetId -y 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    } else {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: winget install $targetId")
                        $wingetArgs = @("install", "--id", $targetId, "--exact", "--accept-source-agreements", "--accept-package-agreements", "--silent", "--disable-interactivity")
                        if ($IsAdmin) { $wingetArgs += "--scope"; $wingetArgs += "machine" }

                        & winget @wingetArgs 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    }
                }
                $Hash.Result = "Success"
            }
            'Uninstall' {
                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before uninstallation...")
                    New-BypassRestorePoint -Desc "WinToolsUI Uninstall" | Out-Null
                }
                foreach ($item in @($Id)) {
                    if ($item -is [string]) {
                        $targetId = $item; $mgr = $Manager; $uCmd = $item
                    } else {
                        $targetId = $item.Id; $mgr = $item.Manager
                        $uCmd = if ($item.PSObject.Properties['UninstallCommand'] -and $item.UninstallCommand) { $item.UninstallCommand } else { $item.Id }
                    }

                    if ($mgr -eq 'Chocolatey') {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: choco uninstall $targetId")
                        & choco uninstall $targetId -y 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    } elseif ($mgr -eq 'Native') {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing Native Uninstaller...")
                        $Hash.LogQueue.Enqueue("Command: $uCmd")
                        try {
                            $parsedCmd = Split-CommandLine -CommandLine $uCmd
                            if ($parsedCmd -and (Test-Path -LiteralPath $parsedCmd.FilePath -ErrorAction SilentlyContinue)) {
                                if ([string]::IsNullOrWhiteSpace($parsedCmd.Arguments)) {
                                    Start-Process -FilePath $parsedCmd.FilePath -Wait -ErrorAction Stop
                                } else {
                                    Start-Process -FilePath $parsedCmd.FilePath -ArgumentList $parsedCmd.Arguments -Wait -ErrorAction Stop
                                }
                            } else {
                                Start-Process cmd.exe -ArgumentList "/c", "`"$uCmd`"" -Wait -WindowStyle Hidden -ErrorAction Stop
                            }
                            $Hash.LogQueue.Enqueue("Uninstall triggered successfully.")
                        } catch {
                            $Hash.LogQueue.Enqueue("Error triggering uninstall: $($_.Exception.Message)")
                        }
                    } elseif ($mgr -eq 'NativeAppx') {
                        $Hash.LogQueue.Enqueue("`r`n>>> Removing Appx Package: $targetId")
                        try {
                            if ($IsAdmin) { Remove-AppxPackage -Package $targetId -AllUsers -ErrorAction Stop }
                            else { Remove-AppxPackage -Package $targetId -ErrorAction Stop }
                            $Hash.LogQueue.Enqueue("Appx Package removed successfully.")
                        } catch {
                            $Hash.LogQueue.Enqueue("Error: $($_.Exception.Message)")
                        }
                    } else {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: winget uninstall $targetId")
                        $wingetArgs = @("uninstall", "--id", $targetId, "--exact", "--silent", "--disable-interactivity")
                        & winget @wingetArgs 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    }
                }
                $Hash.Result = "Success"
            }
            'Update' {
                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before update...")
                    New-BypassRestorePoint -Desc "WinToolsUI Update" | Out-Null
                }
                foreach ($item in @($Id)) {
                    if ($item -is [string]) { $targetId = $item; $mgr = $Manager } else { $targetId = $item.Id; $mgr = $item.Manager }
                    
                    if ($mgr -eq 'Chocolatey') {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: choco upgrade $targetId")
                        & choco upgrade $targetId -y 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    } else {
                        $Hash.LogQueue.Enqueue("`r`n>>> Executing: winget upgrade $targetId")
                        $wingetArgs = @("upgrade", "--id", $targetId, "--exact", "--accept-source-agreements", "--accept-package-agreements", "--silent", "--disable-interactivity")
                        & winget @wingetArgs 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                    }
                }
                $Hash.Result = "Success"
            }
            'ShowDetails' {
                if ($Manager -in @('Native', 'NativeAppx')) {
                    $Hash.Result = "Detailed manifest lookup is only available for Winget and Chocolatey packages.`r`n`r`nManager: $Manager`r`nID: $Id"
                } elseif ($Manager -eq 'Chocolatey') {
                    $Hash.LogQueue.Enqueue(">>> Executing: choco info $Id")
                    $raw = [System.Collections.Generic.List[string]]::new()
                    & choco info $Id 2>&1 | ForEach-Object {
                        $line = $_.ToString()
                        $raw.Add($line)
                        Write-FilteredLog $line
                    }
                    $Hash.Result = $raw -join "`r`n"
                } else {
                    $raw = [System.Collections.Generic.List[string]]::new()
                    $Hash.LogQueue.Enqueue(">>> Executing: winget show $Id")
                    $wingetArgs = @("show", "--id", $Id, "--exact", "--accept-source-agreements", "--disable-interactivity")
                    & winget @wingetArgs 2>&1 | ForEach-Object {
                        $line = $_.ToString()
                        Write-FilteredLog $line
                        $raw.Add($line)
                    }
                    $Hash.Result = $raw -join "`r`n"
                }
            }
            'UtilSystemScan' {
                $Hash.LogQueue.Enqueue(">>> Running DISM Component Store Cleanup and Repair...")
                $Hash.LogQueue.Enqueue(">>> (This may take several minutes to complete)")
                & DISM.exe /Online /Cleanup-image /Restorehealth 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                
                $Hash.LogQueue.Enqueue("`r`n>>> Running System File Checker (SFC)...")
                & sfc /scannow 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                $Hash.Result = "Success"
            }
            'UtilResetWU' {
                $Hash.LogQueue.Enqueue(">>> Stopping Windows Update Services...")
                $services = @("wuauserv", "cryptSvc", "bits", "msiserver")
                foreach ($svc in $services) {
                    $Hash.LogQueue.Enqueue("Stopping $svc...")
                    Stop-Service -Name $svc -Force -ErrorAction SilentlyContinue
                }
                
                $Hash.LogQueue.Enqueue(">>> Renaming SoftwareDistribution and catroot2 folders...")
                $stamp = Get-Date -Format "yyyyMMdd-HHmmss"
                if (Test-Path -LiteralPath "$env:windir\SoftwareDistribution") {
                    Rename-Item -LiteralPath "$env:windir\SoftwareDistribution" -NewName "SoftwareDistribution.old.$stamp" -ErrorAction SilentlyContinue
                }
                if (Test-Path -LiteralPath "$env:windir\System32\catroot2") {
                    Rename-Item -LiteralPath "$env:windir\System32\catroot2" -NewName "catroot2.old.$stamp" -ErrorAction SilentlyContinue
                }
                
                $Hash.LogQueue.Enqueue(">>> Restarting Windows Update Services...")
                foreach ($svc in $services) {
                    $Hash.LogQueue.Enqueue("Starting $svc...")
                    Start-Service -Name $svc -ErrorAction SilentlyContinue
                }
                $Hash.Result = "Success"
            }
            'UtilRestorePoint' {
                $Hash.LogQueue.Enqueue(">>> Initializing System Restore Point creation...")
                $success = New-BypassRestorePoint -Desc "WinToolsUI Checkpoint"
                if ($success) {
                    $Hash.Result = "Success"
                } else {
                    $Hash.Result = "Error"
                }
            }
            'UtilResetNet' {
                $Hash.LogQueue.Enqueue(">>> Releasing and Renewing IP...")
                & ipconfig /release 2>&1 | Out-Null
                & ipconfig /flushdns 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                & ipconfig /renew 2>&1 | Out-Null
                
                $Hash.LogQueue.Enqueue(">>> Resetting Winsock and IP Configuration...")
                & netsh winsock reset 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                & netsh int ip reset 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                $Hash.Result = "Success"
            }
            'UtilSMB' {
                $Hash.LogQueue.Enqueue(">>> Enabling SMBv1 Protocol...")
                try {
                    Enable-WindowsOptionalFeature -Online -FeatureName SMB1Protocol -All -NoRestart -ErrorAction Stop | Out-Null
                    $Hash.LogQueue.Enqueue("Successfully enabled SMBv1. A system restart may be required.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.LogQueue.Enqueue("Error enabling SMBv1: $($_.Exception.Message)")
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilDisableSMB' {
                $Hash.LogQueue.Enqueue(">>> Disabling SMBv1 Protocol...")
                try {
                    Disable-WindowsOptionalFeature -Online -FeatureName SMB1Protocol -NoRestart -ErrorAction Stop | Out-Null
                    $Hash.LogQueue.Enqueue("Successfully disabled SMBv1. A system restart may be required.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.LogQueue.Enqueue("Error disabling SMBv1: $($_.Exception.Message)")
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilFileSharing' {
                $Hash.LogQueue.Enqueue(">>> Enabling File and Printer Sharing rules...")
                try {
                    $rules = Get-NetFirewallRule -Group "@FirewallAPI.dll,-28502" -ErrorAction SilentlyContinue
                    if ($rules) {
                        $rules | Enable-NetFirewallRule -ErrorAction Stop | Out-Null
                        $rules | Set-NetFirewallRule -Profile Any -LocalAddress Any -RemoteAddress Any -ErrorAction Stop | Out-Null
                    } else {
                        Enable-NetFirewallRule -DisplayGroup "File and Printer Sharing" -ErrorAction Stop | Out-Null
                        Set-NetFirewallRule -DisplayGroup "File and Printer Sharing" -Profile Any -LocalAddress Any -RemoteAddress Any -ErrorAction Stop | Out-Null
                    }
                    $Hash.LogQueue.Enqueue("Successfully enabled 'File and Printer Sharing' for all profiles (Public, Private, Domain).")
                    $Hash.LogQueue.Enqueue("Scope successfully expanded to Any IP Address (Inbound & Outbound).")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.LogQueue.Enqueue("PowerShell Cmdlet Error: $($_.Exception.Message)")
                    $Hash.LogQueue.Enqueue("Attempting fallback using netsh...")
                    & netsh advfirewall firewall set rule group="File and Printer Sharing" new enable=Yes
                    $Hash.Result = "Success (Fallback)"
                }
            }
            'UtilDisableFileSharing' {
                $Hash.LogQueue.Enqueue(">>> Disabling File and Printer Sharing rules...")
                try {
                    $rules = Get-NetFirewallRule -Group "@FirewallAPI.dll,-28502" -ErrorAction SilentlyContinue
                    if ($rules) {
                        $rules | Disable-NetFirewallRule -ErrorAction Stop | Out-Null
                    } else {
                        Disable-NetFirewallRule -DisplayGroup "File and Printer Sharing" -ErrorAction Stop | Out-Null
                    }
                    $Hash.LogQueue.Enqueue("Successfully disabled 'File and Printer Sharing' for all profiles.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.LogQueue.Enqueue("PowerShell Cmdlet Error: $($_.Exception.Message)")
                    $Hash.LogQueue.Enqueue("Attempting fallback using netsh...")
                    & netsh advfirewall firewall set rule group="File and Printer Sharing" new enable=No
                    $Hash.Result = "Success (Fallback)"
                }
            }
            'UtilWingetRepair' {
                $Hash.LogQueue.Enqueue(">>> Resetting Winget Sources...")
                & winget source reset --force 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                $Hash.Result = "Success"
            }
            'UtilInstallChoco' {
                $Hash.LogQueue.Enqueue(">>> Installing Chocolatey Package Manager...")
                try {
                    Install-ChocolateySafe | Out-Null
                    $Hash.LogQueue.Enqueue(">>> Chocolatey installed and session PATH refreshed.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.LogQueue.Enqueue("Error installing Chocolatey: $($_.Exception.Message)")
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilStoreRepair' {
                $Hash.LogQueue.Enqueue(">>> Running wsreset.exe to clear Microsoft Store cache...")
                try {
                    Start-Process wsreset.exe -Wait -WindowStyle Hidden
                    $Hash.LogQueue.Enqueue("Microsoft Store cache cleared successfully.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilDiskCleanup' {
                if (-not [string]::IsNullOrWhiteSpace($env:windir) -and (Test-Path -LiteralPath "$env:windir\Temp")) {
                    $Hash.LogQueue.Enqueue(">>> Emptying Windows System Temp Folder...")
                    Remove-Item -Path "$env:windir\Temp\*" -Recurse -Force -ErrorAction SilentlyContinue
                }

                if (-not [string]::IsNullOrWhiteSpace($env:TEMP) -and (Test-Path -LiteralPath $env:TEMP)) {
                    $Hash.LogQueue.Enqueue(">>> Emptying User Local Temp Folder...")
                    Remove-Item -Path "$env:TEMP\*" -Recurse -Force -ErrorAction SilentlyContinue
                }

                $Hash.LogQueue.Enqueue(">>> Emptying Recycle Bin...")
                Clear-RecycleBin -Force -ErrorAction SilentlyContinue

                $Hash.LogQueue.Enqueue("Disk cleanup completed.")
                $Hash.Result = "Success"
            }
            'UtilIconCache' {
                $Hash.LogQueue.Enqueue(">>> Stopping Explorer.exe...")
                Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
                Start-Sleep -Seconds 1
                
                $Hash.LogQueue.Enqueue(">>> Deleting Icon and Thumbnail Caches...")
                $cachePath = "$env:LOCALAPPDATA\Microsoft\Windows\Explorer"
                Remove-Item -Path "$cachePath\iconcache*" -Force -ErrorAction SilentlyContinue
                Remove-Item -Path "$cachePath\thumbcache*" -Force -ErrorAction SilentlyContinue
                
                $Hash.LogQueue.Enqueue(">>> Restarting Explorer.exe...")
                Start-Process explorer.exe
                
                $Hash.Result = "Success"
            }
            'UtilClearLogs' {
                $Hash.LogQueue.Enqueue(">>> Clearing all Event Viewer logs (this may take a minute)...")
                try {
                    $logs = wevtutil el
                    $count = 0
                    foreach ($log in $logs) {
                        wevtutil cl "$log" 2>$null
                        $count++
                    }
                    $Hash.LogQueue.Enqueue("Successfully cleared $count logs.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilLongPath' {
                $Hash.LogQueue.Enqueue(">>> Enabling Win32 Long Paths (Removing MAX_PATH limit)...")
                try {
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" -Name "LongPathsEnabled" -Value 1 -ErrorAction Stop
                    $Hash.LogQueue.Enqueue("Successfully enabled Long Paths in the registry.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilDisableLongPath' {
                $Hash.LogQueue.Enqueue(">>> Disabling Win32 Long Paths...")
                try {
                    Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" -Name "LongPathsEnabled" -Value 0 -ErrorAction Stop
                    $Hash.LogQueue.Enqueue("Successfully disabled Long Paths in the registry.")
                    $Hash.Result = "Success"
                } catch {
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilDriverUpdate' {
                try {
                    $Hash.LogQueue.Enqueue(">>> Connecting to Microsoft Update Catalog...")
                    $UpdateSvc = New-Object -ComObject Microsoft.Update.ServiceManager
                    $UpdateSvc.AddService2("7971f918-a847-4430-9279-4a52d1efe18d", 7, "") | Out-Null
                    
                    $Session = New-Object -ComObject Microsoft.Update.Session
                    $Searcher = $Session.CreateUpdateSearcher()
                    $Searcher.ServiceID = '7971f918-a847-4430-9279-4a52d1efe18d'
                    $Searcher.SearchScope = 1
                    $Searcher.ServerSelection = 3 
                    
                    $Hash.LogQueue.Enqueue(">>> Scanning hardware for missing or outdated drivers. This may take a few minutes...")
                    $Criteria = "IsInstalled=0 and Type='Driver' and IsHidden=0"
                    $SearchResult = $Searcher.Search($Criteria)
                    $Updates = $SearchResult.Updates
                    
                    if ($Updates.Count -eq 0) {
                        $Hash.LogQueue.Enqueue("[+] Your system is fully up to date! No missing drivers found.")
                        $Hash.Result = "Success"
                        return
                    }
                    
                    $Hash.LogQueue.Enqueue("`r`nFound $($Updates.Count) driver update(s):")
                    
                    # Prepare to Download
                    $UpdatesToDownload = New-Object -ComObject Microsoft.Update.UpdateColl
                    for ($i = 0; $i -lt $Updates.Count; $i++) {
                        $Update = $Updates.Item($i)
                        $Hash.LogQueue.Enqueue("  -> $($Update.Title)")
                        $UpdatesToDownload.Add($Update) | Out-Null
                    }
                    
                    $Hash.LogQueue.Enqueue("`r`n>>> Downloading Drivers...")
                    $Downloader = $Session.CreateUpdateDownloader()
                    $Downloader.Updates = $UpdatesToDownload
                    $Downloader.Download() | Out-Null
                    $Hash.LogQueue.Enqueue("[+] Download Complete.")
                    
                    # Filter for successfully downloaded drivers to install
                    $UpdatesToInstall = New-Object -ComObject Microsoft.Update.UpdateColl
                    for ($i = 0; $i -lt $Updates.Count; $i++) {
                        $Update = $Updates.Item($i)
                        if ($Update.IsDownloaded) {
                            $UpdatesToInstall.Add($Update) | Out-Null
                        }
                    }
                    
                    if ($UpdatesToInstall.Count -gt 0) {
                        $Hash.LogQueue.Enqueue(">>> Installing Drivers...")
                        $Installer = $Session.CreateUpdateInstaller()
                        $Installer.Updates = $UpdatesToInstall
                        
                        $InstallationResult = $Installer.Install()
                        
                        $Hash.LogQueue.Enqueue("[+] Installation Process Finished.")
                        
                        if ($InstallationResult.RebootRequired) {
                            $Hash.LogQueue.Enqueue("===================================================")
                            $Hash.LogQueue.Enqueue("[!] REBOOT REQUIRED: Please restart your computer to apply the new drivers.")
                            $Hash.LogQueue.Enqueue("===================================================")
                            $Hash.Result = "Success (Reboot Required)"
                        } else {
                            $Hash.LogQueue.Enqueue("[+] All drivers installed successfully. No reboot required.")
                            $Hash.Result = "Success"
                        }
                    } else {
                        $Hash.LogQueue.Enqueue("[-] Could not verify downloaded drivers. Installation aborted.")
                        $Hash.Result = "Success"
                    }
                } catch {
                    $Hash.LogQueue.Enqueue("[-] Driver update failed: $($_.Exception.Message)")
                    $Hash.Result = "Error: $($_.Exception.Message)"
                }
            }
            'UtilSDIO' {
                $Hash.LogQueue.Enqueue(">>> Initializing Snappy Driver Installer Origin (SDIO)...")
                
                # Create the dedicated folder
                $SDIODir = Join-Path $Hash.AppPath "SDIO"
                if (-not (Test-Path $SDIODir)) {
                    New-Item -ItemType Directory -Path $SDIODir -Force | Out-Null
                }
                
                # Check for existing executables
                $SDIO_x64 = (Get-ChildItem -Path $SDIODir -Filter "SDIO_x64*.exe" | Select-Object -First 1).FullName
                $SDIO_x86 = (Get-ChildItem -Path $SDIODir -Filter "SDIO_R*.exe" | Select-Object -First 1).FullName
                $SDIOPath = if ($SDIO_x64) { $SDIO_x64 } else { $SDIO_x86 }

                if (-not $SDIOPath) {
                    $Hash.LogQueue.Enqueue(">>> SDIO not found locally. Downloading the latest version...")
                    $ZipPath = Join-Path $SDIODir "SDIO_Latest.zip"
                    $DownloadUrl = "https://www.glenn.delahoy.com/downloads/sdio/SDIO.zip"
                    
                    try {
                        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
                        Invoke-WebRequest -Uri $DownloadUrl -OutFile $ZipPath -UseBasicParsing
                        
                        $Hash.LogQueue.Enqueue(">>> Extracting SDIO to dedicated folder...")
                        Expand-Archive -Path $ZipPath -DestinationPath $SDIODir -Force
                        Remove-Item -Path $ZipPath -Force
                        
                        # Recheck after extraction
                        $SDIO_x64 = (Get-ChildItem -Path $SDIODir -Filter "SDIO_x64*.exe" | Select-Object -First 1).FullName
                        $SDIO_x86 = (Get-ChildItem -Path $SDIODir -Filter "SDIO_R*.exe" | Select-Object -First 1).FullName
                        $SDIOPath = if ($SDIO_x64) { $SDIO_x64 } else { $SDIO_x86 }
                        
                        if ($SDIOPath) {
                            $Hash.LogQueue.Enqueue("[+] SDIO successfully downloaded and extracted!")
                        }
                    } catch {
                        $Hash.LogQueue.Enqueue("[-] Error downloading SDIO: $($_.Exception.Message)")
                        $Hash.Result = "Error: $($_.Exception.Message)"
                        return
                    }
                }
                
                if ($SDIOPath) {
                    $Hash.LogQueue.Enqueue(">>> Launching Snappy Driver Installer...")
                    $Hash.LogQueue.Enqueue("    -> Opening SDIO interface.")
                    
                    Start-Process -FilePath $SDIOPath
                    
                    $Hash.LogQueue.Enqueue("[+] SDIO launched successfully.")
                    $Hash.Result = "Success (SDIO)"
                } else {
                    $Hash.LogQueue.Enqueue("[-] SDIO execution aborted. Executable not found after extraction.")
                    $Hash.Result = "Error: SDIO executable missing."
                }
            }
            'UtilExportODBC' {
                $folder = $Query
                $Hash.LogQueue.Enqueue(">>> Exporting ODBC Data Sources to: $folder")

                $exports = @(
                    @{ Name = "System_64bit"; Path = "HKLM\SOFTWARE\ODBC\ODBC.INI" },
                    @{ Name = "System_32bit"; Path = "HKLM\SOFTWARE\WOW6432Node\ODBC\ODBC.INI" },
                    @{ Name = "User"; Path = "HKCU\Software\ODBC\ODBC.INI" }
                )

                $successCount = 0
                foreach ($exp in $exports) {
                    $file = Join-Path $folder "ODBC_Backup_$($exp.Name).reg"
                    $Hash.LogQueue.Enqueue("-> Exporting $($exp.Name) to $file...")

                    $regRes = Invoke-RegCommand -Arguments "export `"$($exp.Path)`" `"$file`" /y"
                    if ($regRes.ExitCode -eq 0) {
                        $Hash.LogQueue.Enqueue("   [OK] Exported successfully.")
                        $successCount++
                    } else {
                        $Hash.LogQueue.Enqueue("   [WARNING] Export failed or key does not exist (Code: $($regRes.ExitCode)). Details: $($regRes.StdErr)")
                    }
                }
                $Hash.Result = "Success"
            }
            'UtilImportODBC' {
                $files = @($Query)
                $Hash.LogQueue.Enqueue(">>> Importing ODBC Data Sources from $($files.Count) file(s)...")

                foreach ($file in $files) {
                    $Hash.LogQueue.Enqueue("-> Importing: $file")
                    $regRes = Invoke-RegCommand -Arguments "import `"$file`""
                    if ($regRes.ExitCode -eq 0) {
                        $Hash.LogQueue.Enqueue("   [OK] Imported successfully.")
                    } else {
                        $Hash.LogQueue.Enqueue("   [ERROR] Import failed (Code: $($regRes.ExitCode)). Details: $($regRes.StdErr)")
                    }
                }
                $Hash.Result = "Success"
            }
            'ApplyOptimizations' {
                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before applying optimizations...")
                    New-BypassRestorePoint -Desc "WinToolsUI Optimizations" | Out-Null
                }

                function Set-PrivacyRegKey($Path, $Name, $Value, $Type = "DWord") {
                    if (-not (Test-Path $Path)) { New-Item -Path $Path -Force -ErrorAction SilentlyContinue | Out-Null }
                    Set-ItemProperty -Path $Path -Name $Name -Value $Value -Type $Type -ErrorAction SilentlyContinue
                }

                $cfg = $Query
                $optMap = Get-OptimizeRegistryMap
                $Hash.LogQueue.Enqueue(">>> Applying Customizations, Privacy, and Performance settings...")

                $lastCat = ""
                foreach ($item in $optMap) {
                    if ($item.Category -ne $lastCat) {
                        $lastCat = $item.Category
                        $Hash.LogQueue.Enqueue(">>> Applying $lastCat settings...")
                    }
                    $enabled = [bool]$cfg[$item.Key]
                    if ($enabled) {
                        $Hash.LogQueue.Enqueue("    -> $($item.Label)")
                    }

                    if ($item.Mode -eq 'ClassicMenuKey') {
                        $inproc = Join-Path $item.KeyPath "InprocServer32"
                        if ($enabled) {
                            if (-not (Test-Path $inproc)) { New-Item -Path $inproc -Force -ErrorAction SilentlyContinue | Out-Null }
                            Set-ItemProperty -Path $inproc -Name "(default)" -Value "" -ErrorAction SilentlyContinue
                        } else {
                            if (Test-Path $item.KeyPath) { Remove-Item -Path $item.KeyPath -Recurse -Force -ErrorAction SilentlyContinue }
                        }
                        continue
                    }

                    foreach ($entry in $item.Entries) {
                        if ($enabled) {
                            Set-PrivacyRegKey -Path $entry.Path -Name $entry.Name -Value $entry.On -Type $entry.Type
                        } else {
                            if ($null -eq $entry.Off) {
                                try { Remove-ItemProperty -Path $entry.Path -Name $entry.Name -ErrorAction SilentlyContinue } catch {}
                            } else {
                                Set-PrivacyRegKey -Path $entry.Path -Name $entry.Name -Value $entry.Off -Type $entry.Type
                            }
                        }
                    }
                }

                $Hash.LogQueue.Enqueue("    -> Note: Taskbar and Explorer changes may require restarting Explorer or logging out to take full effect.")
                $Hash.LogQueue.Enqueue("[+] Optimization & Customization settings applied successfully.")
                $Hash.Result = "Success"
            }
        }
    } catch {
        $Hash.Result = "Error: $($_.Exception.Message)"
    }
}

#endregion

#region UI Timer & Event Handlers

# 5. Helper Function to safely dispatch jobs to the Runspace
$script:LogBuffer = [System.Collections.Generic.List[string]]::new()
$script:MaxLogLines = 2000
$script:InModalDialog = $false

function Add-LogLineToUi {
    param([string]$Line, [switch]$IsProgress)
    if ($IsProgress) {
        if ($script:LastLogWasProgress -and $script:LogBuffer.Count -gt 0) {
            $script:LogBuffer[$script:LogBuffer.Count - 1] = $Line
        } else {
            $script:LogBuffer.Add($Line)
        }
        $script:LastLogWasProgress = $true
    } else {
        $script:LogBuffer.Add($Line)
        $script:LastLogWasProgress = $false
    }
    if ($script:LogBuffer.Count -gt $script:MaxLogLines) {
        $excess = $script:LogBuffer.Count - $script:MaxLogLines
        $script:LogBuffer.RemoveRange(0, $excess)
    }
}

function Start-WingetJob($Action, $Query, $Id, $StatusMsg, $IsAdmin = $false, $CreateRestore = $false, $Manager = "Winget") {
    # Check if a job is already running and warn the user
    if ($script:IsJobRunning) {
        [System.Windows.MessageBox]::Show("A task is currently running in the background.`n`nPlease wait for it to finish or click 'Stop' before starting a new action.", "Task in Progress", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
        return
    }

    # Recreate runspace cleanly if previous job was forcefully stopped or runspace broke
    if ($script:WasJobStopped -or $null -eq $script:runspace -or $script:runspace.RunspaceStateInfo.State -ne 'Opened') {
        try { if ($script:runspace) { $script:runspace.Close(); $script:runspace.Dispose() } } catch {}
        $script:runspace = New-WorkerRunspace
        $script:WasJobStopped = $false
    }

    $script:IsJobRunning = $true
    $script:LastLogWasProgress = $false

    # Clear the live log UI and Queue
    $script:LogBuffer.Clear()
    $LogTextBox.Clear()
    $dummy = [string]::Empty
    while ($syncHash.LogQueue.TryDequeue([ref]$dummy)) {}

    # Auto-expand the log panel if we are making system changes
    if ($Action -in @('Install', 'Uninstall', 'Update', 'UtilSystemScan', 'UtilResetWU', 'UtilRestorePoint', 'UtilLongPath', 'UtilDisableLongPath', 'UtilResetNet', 'UtilSMB', 'UtilDisableSMB', 'UtilFileSharing', 'UtilDisableFileSharing', 'UtilDriverUpdate', 'UtilSDIO', 'UtilWingetRepair', 'UtilStoreRepair', 'UtilDiskCleanup', 'UtilIconCache', 'UtilClearLogs', 'ApplyOptimizations', 'UtilExportODBC', 'UtilImportODBC')) {
        $LogExpander.IsExpanded = $true
    }

    # Activate Progress Bar and Stop Button
    $JobProgress.Visibility = 'Visible'
    $JobProgress.IsIndeterminate = $true
    $JobProgress.Value = 0
    $StopJobBtn.Visibility = 'Visible'
    $StopJobBtn.IsEnabled = $true

    $StatusText.Text = $StatusMsg
    $syncHash.Action = $Action
    $syncHash.Result = $null
    $syncHash.Progress = $null
    $syncHash.StatusMsg = $StatusMsg

    $script:psInstance = [PowerShell]::Create().AddScript($bgJobBlock).AddArgument($Action).AddArgument($Query).AddArgument($Id).AddArgument($syncHash).AddArgument($IsAdmin).AddArgument($CreateRestore).AddArgument($Manager)
    $script:psInstance.Runspace = $script:runspace
    $script:asyncResult = $script:psInstance.BeginInvoke()
    if (-not $timer.IsEnabled) { $timer.Start() }
}

# 6. Setup the UI Timer to check job status
$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(200)

$timer.Add_Tick({
    if ($script:InModalDialog) { return }

    # --- Monitor Background Network State ---
    if ($syncHash.IsOnline -ne $null -and $syncHash.IsOnline -ne $script:IsOnline) {
        $script:IsOnline = $syncHash.IsOnline
        Set-OfflineMode

        if ($script:IsOnline) {
            $syncHash.LogQueue.Enqueue("`r`n[NETWORK] Internet connection restored. Online mode activated.")
        } else {
            $syncHash.LogQueue.Enqueue("`r`n[NETWORK] Internet connection lost. Switched to Offline mode.")
        }
    }

    # Drain the live log queue into bounded List[string] (avoids O(N^2) string copying)
    $logLine = [string]::Empty
    $hasNewLogs = $false
    while ($syncHash.LogQueue.TryDequeue([ref]$logLine)) {
        $hasNewLogs = $true
        if ($logLine -match "^\[PROGRESS\](.*)") {
            Add-LogLineToUi -Line $matches[1] -IsProgress
        } else {
            Add-LogLineToUi -Line $logLine
        }
    }

    if ($hasNewLogs) {
        $LogTextBox.Text = ($script:LogBuffer -join "`r`n")
        $LogTextBox.ScrollToEnd()
    }

    # Check if a live percentage was reported back from Winget (for the GUI bar)
    if ($syncHash.Progress -ne $null) {
        if ($JobProgress.IsIndeterminate) {
            $JobProgress.IsIndeterminate = $false
        }
        $clampedPct = [math]::Min(100, [math]::Max(0, [int]$syncHash.Progress))
        $JobProgress.Value = $clampedPct
        $StatusText.Text = "$($syncHash.StatusMsg) - $clampedPct%"
    }

    if ($script:asyncResult -ne $null -and $script:asyncResult.IsCompleted) {
        try {
            $script:psInstance.EndInvoke($script:asyncResult)
        } catch {
            $syncHash.Result = "Error: Operation was cancelled by the user."
        }

        try { $script:psInstance.Dispose() } catch {}
        $script:psInstance = $null
        $script:asyncResult = $null
        $syncHash.Progress = $null
        $script:IsJobRunning = $false

        $JobProgress.IsIndeterminate = $false
        $JobProgress.Visibility = 'Hidden'
        $StopJobBtn.Visibility = 'Hidden'

        $res = $syncHash.Result
        $action = $syncHash.Action

        if ($res -is [string] -and $res -match "^Error") {
            $StatusText.Text = "Operation failed: $res"
        } else {
            switch ($action) {
                'Search' {
                    if ($res -ne $null -and $res.Count -gt 0) {
                        $DiscoverGrid.ItemsSource = $res
                        $StatusText.Text = "Search complete. Found $($res.Count) packages."
                    } else {
                        $DiscoverGrid.ItemsSource = $null
                        $StatusText.Text = "No results found. (If you are offline, search will not work)."
                    }
                }
                'Installed' {
                    if ($res -ne $null -and $res.Count -gt 0) {
                        $script:AllInstalledApps = @($res | Sort-Object -Property @{Expression="HasUpdate"; Descending=$true}, Name)
                        $split = Split-InstalledApps -Apps $script:AllInstalledApps
                        $InstalledGrid.ItemsSource = $split.DesktopApps
                        $WindowsAppsGrid.ItemsSource = $split.WindowsApps

                        $updateCount = @($res | Where-Object { $_.HasUpdate -eq $true }).Count
                        $StatusText.Text = "Loaded $($split.DesktopApps.Count) Desktop Apps and $($split.WindowsApps.Count) Windows Apps. Found $updateCount available updates."
                    } else {
                        $InstalledGrid.ItemsSource = $null
                        $WindowsAppsGrid.ItemsSource = $null
                        $StatusText.Text = "No apps found (or Winget failed to connect to the network)."
                    }
                }
                'Install' {
                    $StatusText.Text = "Installation finished successfully."
                    $script:InstallQueue.Clear()
                    foreach ($chk in $TemplateCheckboxes) { $chk.IsChecked = $false }
                }
                'Uninstall' {
                    $StatusText.Text = "Uninstallation finished. Scanning for leftovers..."

                    $allLeftovers = [System.Collections.Generic.List[psobject]]::new()
                    if ($syncHash.TargetApps) {
                        foreach ($app in $syncHash.TargetApps) {
                            $mgr = if ($app.PSObject.Properties['Manager']) { $app.Manager } else { "Winget" }
                            $leftovers = Get-SafeLeftoverPaths -AppId $app.Id -AppName $app.Name -Manager $mgr
                            foreach ($l in $leftovers) { $allLeftovers.Add($l) }
                        }
                    }

                    if ($allLeftovers.Count -gt 0) {
                        $leftoverXaml = @"
                        <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Cleanup Leftovers" Width="680" Height="420" Background="#1E1E1E" Foreground="#D4D4D4" WindowStartupLocation="CenterOwner">
                            <Window.Resources>
                                <Style TargetType="DataGridColumnHeader">
                                    <Setter Property="Background" Value="#2D2D30"/>
                                    <Setter Property="Foreground" Value="#D4D4D4"/>
                                    <Setter Property="BorderBrush" Value="#3F3F46"/>
                                    <Setter Property="BorderThickness" Value="0,0,1,1"/>
                                    <Setter Property="Padding" Value="5,8"/>
                                    <Setter Property="FontWeight" Value="SemiBold"/>
                                </Style>
                            </Window.Resources>
                            <Grid Margin="15">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>
                                <TextBlock Text="Potential leftover folders and registry keys were found (unchecked by default for safety). Review carefully before permanently deleting:" FontSize="13" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,10"/>
                                <DataGrid Name="LeftoversGrid" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" Background="#2D2D30" Foreground="#D4D4D4" BorderBrush="#3F3F46" HeadersVisibility="Column" RowBackground="#2D2D30" AlternatingRowBackground="#252526" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#3F3F46">
                                    <DataGrid.Columns>
                                        <DataGridCheckBoxColumn Header="Remove" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="70">
                                            <DataGridCheckBoxColumn.ElementStyle>
                                                <Style TargetType="CheckBox"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
                                            </DataGridCheckBoxColumn.ElementStyle>
                                        </DataGridCheckBoxColumn>
                                        <DataGridTextColumn Header="Type" Binding="{Binding Type}" IsReadOnly="True" Width="80"/>
                                        <DataGridTextColumn Header="Path" Binding="{Binding Path}" IsReadOnly="True" Width="*"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                                <DockPanel Grid.Row="2" Margin="0,15,0,0">
                                    <Button Name="SelectAllLeftoversBtn" Content="Select All" Width="95" Padding="8" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand" DockPanel.Dock="Left"/>
                                    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                                        <Button Name="SkipBtn" Content="Skip" Width="80" Padding="8" Margin="0,0,10,0" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
                                        <Button Name="DeleteBtn" Content="Delete Selected" Width="140" Padding="8" Background="#FF4444" Foreground="White" BorderThickness="0" FontWeight="Bold" Cursor="Hand"/>
                                    </StackPanel>
                                </DockPanel>
                            </Grid>
                        </Window>
"@
                        $lReader = (New-Object System.Xml.XmlNodeReader ([xml]$leftoverXaml))
                        $lWindow = [Windows.Markup.XamlReader]::Load($lReader)
                        $lWindow.Owner = $Window

                        $LeftoversGrid = $lWindow.FindName("LeftoversGrid")
                        $SelectAllLeftoversBtn = $lWindow.FindName("SelectAllLeftoversBtn")
                        $SkipBtn = $lWindow.FindName("SkipBtn")
                        $DeleteBtn = $lWindow.FindName("DeleteBtn")

                        $obsLeftovers = New-Object System.Collections.ObjectModel.ObservableCollection[object]
                        foreach ($l in $allLeftovers) { $obsLeftovers.Add($l) }
                        $LeftoversGrid.ItemsSource = $obsLeftovers

                        $SelectAllLeftoversBtn.Add_Click({
                            foreach ($item in $obsLeftovers) { $item.Selected = $true }
                            $LeftoversGrid.Items.Refresh()
                        })
                        $SkipBtn.Add_Click({ $lWindow.Close() })
                        $DeleteBtn.Add_Click({
                            $selectedItems = @($obsLeftovers | Where-Object { $_.Selected })
                            if ($selectedItems.Count -eq 0) {
                                $lWindow.Close()
                                return
                            }
                            $confirm = [System.Windows.MessageBox]::Show("Permanently delete $($selectedItems.Count) selected leftover item(s)? This cannot be undone.", "Confirm Permanent Delete", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
                            if ($confirm -ne 'Yes') { return }
                            foreach ($item in $selectedItems) {
                                try {
                                    Remove-Item -LiteralPath $item.Path -Recurse -Force -ErrorAction Stop
                                    $syncHash.LogQueue.Enqueue("[+] Removed leftover: $($item.Path)")
                                } catch {
                                    $syncHash.LogQueue.Enqueue("[-] Failed to remove $($item.Path): $($_.Exception.Message)")
                                }
                            }
                            $lWindow.Close()
                        })

                        $script:InModalDialog = $true
                        try { $lWindow.ShowDialog() | Out-Null } finally { $script:InModalDialog = $false }
                    }

                    $syncHash.TargetApps = $null
                    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg "Refreshing installed packages..."
                    return
                }
                'Update' {
                    $StatusText.Text = "Update finished."
                    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg "Refreshing installed packages..."
                    return
                }
                'ShowDetails' {
                    $StatusText.Text = "App details loaded."
                    $detailXaml = @"
                    <Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
                            Title="App Details" Height="450" Width="650" WindowStartupLocation="CenterOwner" Background="#1E1E1E">
                        <TextBox Text="{Binding Mode=OneWay}" IsReadOnly="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="13" Margin="10" Background="#2D2D30" Foreground="#D4D4D4" BorderBrush="#3F3F46"/>
                    </Window>
"@
                    $detailReader = (New-Object System.Xml.XmlNodeReader ([xml]$detailXaml))
                    $detailWindow = [Windows.Markup.XamlReader]::Load($detailReader)
                    $detailWindow.Owner = $Window
                    $detailWindow.DataContext = $res
                    $script:InModalDialog = $true
                    try { $detailWindow.ShowDialog() | Out-Null } finally { $script:InModalDialog = $false }
                }
                'UtilSystemScan' { $StatusText.Text = "System scan and repair completed." }
                'UtilResetWU'    { $StatusText.Text = "Windows Update services reset completed." }
                'UtilRestorePoint' { $StatusText.Text = "System restore point created successfully." }
                'UtilLongPath'   { $StatusText.Text = "Long Paths have been enabled successfully." }
                'UtilDisableLongPath' { $StatusText.Text = "Long Paths have been disabled successfully." }
                'UtilResetNet'   { $StatusText.Text = "Network adapters reset successfully." }
                'UtilSMB'        { $StatusText.Text = "SMBv1 protocol has been enabled." }
                'UtilDisableSMB' { $StatusText.Text = "SMBv1 protocol has been disabled." }
                'UtilFileSharing'{ $StatusText.Text = "File and Printer Sharing enabled globally." }
                'UtilDisableFileSharing'{ $StatusText.Text = "File and Printer Sharing disabled globally." }
                'UtilWingetRepair' { $StatusText.Text = "Winget repositories have been reset." }
                'UtilStoreRepair'  { $StatusText.Text = "Microsoft Store cache cleared." }
                'UtilInstallChoco' { $StatusText.Text = "Chocolatey installation completed." }
                'UtilDiskCleanup'  { $StatusText.Text = "Deep disk cleanup completed." }
                'UtilIconCache'    { $StatusText.Text = "Icon and thumbnail cache rebuilt." }
                'UtilClearLogs'    { $StatusText.Text = "Event Viewer logs successfully cleared." }
                'UtilDriverUpdate' { 
                    $StatusText.Text = if ($res -match "Reboot") { "Drivers installed! System reboot required." } else { "Driver scan and update process completed." } 
                }
                'UtilSDIO'         { $StatusText.Text = "Snappy Driver Installer opened." }
                'UtilExportODBC'   { $StatusText.Text = "ODBC Data Sources exported successfully." }
                'UtilImportODBC'   { $StatusText.Text = "ODBC Data Sources imported successfully." }
                'ApplyOptimizations' { $StatusText.Text = "Optimization & Customization settings applied successfully." }
            }
        }
    }
})

# --- Privacy & Customization Check/Read Function (Data-Driven) ---
function Read-OptimizeStates {
    function Test-RegistryState($Path, $Name, $ExpectedValues) {
        try {
            $val = (Get-ItemProperty -Path $Path -Name $Name -ErrorAction Stop).$Name
            foreach ($exp in @($ExpectedValues)) {
                if ("$val" -eq "$exp") { return $true }
            }
            return $false
        } catch { return $false }
    }

    foreach ($item in $script:OptimizeRegistryMap) {
        $chk = $Window.FindName($item.Control)
        if (-not $chk) { continue }
        if ($item.Mode -eq 'ClassicMenuKey') {
            try {
                $chk.IsChecked = Test-Path (Join-Path $item.KeyPath "InprocServer32")
            } catch { $chk.IsChecked = $false }
        } elseif ($item.Entries.Count -gt 0) {
            $primary = $item.Entries[0]
            $expected = if ($primary.ContainsKey('ReadValues')) { $primary.ReadValues } else { @($primary.On) }
            $chk.IsChecked = Test-RegistryState -Path $primary.Path -Name $primary.Name -ExpectedValues $expected
        }
    }
}

$RefreshOptimizeBtn.Add_Click({
    Read-OptimizeStates
    $StatusText.Text = "Optimization & Customization settings refreshed from Registry."
})

$ApplyOptimizeBtn.Add_Click({
    $cfg = @{}
    foreach ($item in $script:OptimizeRegistryMap) {
        $chk = $Window.FindName($item.Control)
        $cfg[$item.Key] = ($null -ne $chk -and $chk.IsChecked -eq $true)
    }
    $createRestore = $CreateRestorePointOptimizeCheck.IsChecked -eq $true
    Start-WingetJob -Action "ApplyOptimizations" -Query $cfg -Id "" -StatusMsg "Applying optimization & customization settings... Please wait." -CreateRestore $createRestore
})

# 7. Map Button Clicks
$StopJobBtn.Add_Click({
    if ($script:psInstance -ne $null -and $script:asyncResult -ne $null -and $script:asyncResult.IsCompleted -eq $false) {
        $StatusText.Text = "Stopping operation..."
        $StopJobBtn.IsEnabled = $false
        $script:WasJobStopped = $true

        # Non-blocking async stop so the WPF UI never freezes
        try { $script:psInstance.BeginStop($null, $null) | Out-Null } catch {}

        # If a Winget operation was running, terminate winget cleanly
        if ($syncHash.Action -in @('Search', 'Installed', 'Install', 'Uninstall', 'Update', 'ShowDetails', 'UtilWingetRepair')) {
            Get-Process -Name winget -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        }
    }
})

$SearchBtn.Add_Click({
    $query = $SearchBox.Text
    if (![string]::IsNullOrWhiteSpace($query)) {
        $DiscoverGrid.ItemsSource = $null
        Start-WingetJob -Action "Search" -Query $query -Id "" -StatusMsg "Searching Winget & Chocolatey for '$query'..."
    }
})

$SearchBox.Add_KeyDown({
    if ($_.Key -eq 'Enter') {
        if (-not $script:IsOnline) {
            [System.Windows.MessageBox]::Show("Search requires an active internet connection.", "Offline Mode", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
            return
        }

        $query = $SearchBox.Text
        if (![string]::IsNullOrWhiteSpace($query)) {
            $DiscoverGrid.ItemsSource = $null
            Start-WingetJob -Action "Search" -Query $query -Id "" -StatusMsg "Searching Winget & Chocolatey for '$query'..."
        }
    }
})

$AddToQueueBtn.Add_Click({
    if ($DiscoverGrid.SelectedItems.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Please select packages from the search results first.")
        return
    }
    foreach ($item in $DiscoverGrid.SelectedItems) {
        $exists = $false
        foreach ($q in $script:InstallQueue) {
            if ($q.Id -eq $item.Id) { $exists = $true; break }
        }
        if (-not $exists) {
            $script:InstallQueue.Add($item)
        }
    }
})

$DiscoverGrid.Add_MouseDoubleClick({
    if ($DiscoverGrid.SelectedItem -ne $null) {
        $item = $DiscoverGrid.SelectedItem
        $exists = $false
        foreach ($q in $script:InstallQueue) {
            if ($q.Id -eq $item.Id) { $exists = $true; break }
        }
        if (-not $exists) {
            $script:InstallQueue.Add($item)
        }
    }
})

$RemoveFromQueueBtn.Add_Click({
    if ($QueueGrid.SelectedItems.Count -eq 0) { return }
    $toRemove = @($QueueGrid.SelectedItems)
    foreach ($item in $toRemove) {
        $script:InstallQueue.Remove($item) | Out-Null

        foreach ($chk in $TemplateCheckboxes) {
            $tagData = $chk.Tag -split '\|'
            if ($tagData[1] -eq $item.Id) {
                $chk.IsChecked = $false
                break
            }
        }
    }
})

$ExportQueueBtn.Add_Click({
    if ($script:InstallQueue.Count -eq 0) {
        [System.Windows.MessageBox]::Show("The install queue is empty.")
        return
    }
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Filter = "JSON Files (*.json)|*.json|All Files (*.*)|*.*"
    $dialog.FileName = "Winget-Install-Queue.json"
    if ($dialog.ShowDialog() -eq $true) {
        $exportData = @($script:InstallQueue | Select-Object Name, Id, Version, Manager)
        $exportData | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath $dialog.FileName -Encoding UTF8
        [System.Windows.MessageBox]::Show("Install Queue exported successfully to $($dialog.FileName)")
    }
})

$ImportQueueBtn.Add_Click({
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Filter = "JSON Files (*.json)|*.json|All Files (*.*)|*.*"
    if ($dialog.ShowDialog() -eq $true) {
        try {
            $imported = @(Get-Content -LiteralPath $dialog.FileName -Raw -Encoding UTF8 | ConvertFrom-Json)
            $addedCount = 0
            foreach ($item in $imported) {
                if ($null -eq $item -or [string]::IsNullOrWhiteSpace($item.Id) -or [string]::IsNullOrWhiteSpace($item.Name)) { continue }
                $exists = $false
                foreach ($q in $script:InstallQueue) { if ($q.Id -eq $item.Id) { $exists = $true; break } }
                if (-not $exists) {
                    $mgr = if ($item.PSObject.Properties['Manager'] -and -not [string]::IsNullOrWhiteSpace($item.Manager)) { $item.Manager } else { "Winget" }
                    $ver = if ($item.PSObject.Properties['Version'] -and -not [string]::IsNullOrWhiteSpace($item.Version)) { $item.Version } else { "Latest" }
                    $script:InstallQueue.Add([PSCustomObject]@{Name=$item.Name; Id=$item.Id; Version=$ver; Manager=$mgr})
                    $addedCount++

                    # Keep matching Quick Template checkboxes visually in sync
                    foreach ($chk in $TemplateCheckboxes) {
                        $tagData = $chk.Tag -split '\|'
                        if ($tagData[1] -eq $item.Id -and -not $chk.IsChecked) {
                            $chk.IsChecked = $true
                            break
                        }
                    }
                }
            }
            [System.Windows.MessageBox]::Show("Successfully imported $addedCount new apps into the queue.")
        } catch {
            [System.Windows.MessageBox]::Show("Error reading the JSON file. Ensure it is a valid exported queue.")
        }
    }
})

$InstallBtn.Add_Click({
    if ($script:InstallQueue.Count -gt 0) {
        $targets = @($script:InstallQueue | Select-Object Id, Manager, Name)

        # Prompt explicitly if Chocolatey needs to be auto-installed
        $needsChoco = @($targets | Where-Object { $_.Manager -eq 'Chocolatey' }).Count -gt 0
        if ($needsChoco -and -not (Get-Command choco -ErrorAction SilentlyContinue)) {
            $chocoPrompt = [System.Windows.MessageBox]::Show("One or more queued packages require Chocolatey, which is not currently installed.`n`nDownload and install Chocolatey automatically before installing queued packages?", "Chocolatey Required", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
            if ($chocoPrompt -ne 'Yes') { return }
        }

        if ($targets.Count -eq 1) {
            $msg = "Installing $($script:InstallQueue[0].Name)..."
            $promptMsg = "Are you sure you want to install $($script:InstallQueue[0].Name)?"
        } else {
            $msg = "Installing $($targets.Count) packages... Please wait."
            $promptMsg = "Are you sure you want to install $($targets.Count) packages?"
        }

        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, "Confirm Install", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)

        if ($msgResult -eq 'Yes') {
            $isAdmin = $AdminInstallCheck.IsChecked -eq $true
            $createRestore = $CreateRestorePointInstallCheck.IsChecked -eq $true
            Start-WingetJob -Action "Install" -Query "" -Id $targets -StatusMsg $msg -IsAdmin $isAdmin -CreateRestore $createRestore
        }
    } else {
        [System.Windows.MessageBox]::Show("Please add packages to the install queue before clicking Install.")
    }
})

$RefreshInstalledBtn.Add_Click({
    $SearchInstalledBox.Clear()
    $InstalledGrid.ItemsSource = $null
    $WindowsAppsGrid.ItemsSource = $null
    $script:AllInstalledApps = $null
    
    Set-OfflineMode
    $loadMsg = if ($script:IsOnline) { "Loading installed packages (Winget & Chocolatey) and checking for updates..." } else { "Loading installed packages locally (Offline Mode)..." }
    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg $loadMsg
})

$SelectAllInstalledBtn.Add_Click({
    # Determine active grid based on selected tab
    $activeGrid = if ($InstalledTabs.SelectedIndex -eq 1) { $WindowsAppsGrid } else { $InstalledGrid }
    if ($activeGrid.ItemsSource) {
        foreach ($item in $activeGrid.ItemsSource) { $item.IsSelected = $true }
        $activeGrid.Items.Refresh()
    }
})

$DeselectAllInstalledBtn.Add_Click({
    # Determine active grid
    $activeGrid = if ($InstalledTabs.SelectedIndex -eq 1) { $WindowsAppsGrid } else { $InstalledGrid }
    if ($activeGrid.ItemsSource) {
        foreach ($item in $activeGrid.ItemsSource) { $item.IsSelected = $false }
        $activeGrid.Items.Refresh()
    }
})

function Get-SelectedInstalledApps {
    $checked = [System.Collections.Generic.List[psobject]]::new()
    if ($InstalledGrid.ItemsSource) {
        foreach ($i in $InstalledGrid.ItemsSource) { if ($i.IsSelected) { $checked.Add($i) } }
    }
    if ($WindowsAppsGrid.ItemsSource) {
        foreach ($i in $WindowsAppsGrid.ItemsSource) { if ($i.IsSelected) { $checked.Add($i) } }
    }
    if ($checked.Count -gt 0) { return @($checked) }

    $highlighted = [System.Collections.Generic.List[psobject]]::new()
    if ($InstalledGrid.SelectedItems -and $InstalledGrid.SelectedItems.Count -gt 0) {
        foreach ($i in $InstalledGrid.SelectedItems) { $highlighted.Add($i) }
    }
    if ($WindowsAppsGrid.SelectedItems -and $WindowsAppsGrid.SelectedItems.Count -gt 0) {
        foreach ($i in $WindowsAppsGrid.SelectedItems) { $highlighted.Add($i) }
    }
    return @($highlighted)
}

$SearchInstalledBox.Add_TextChanged({
    $filter = $SearchInstalledBox.Text
    if ($script:AllInstalledApps -ne $null) {
        $filtered = if ([string]::IsNullOrWhiteSpace($filter)) {
            $script:AllInstalledApps
        } else {
            $script:AllInstalledApps | Where-Object { $_.Name -like "*$filter*" -or $_.Id -like "*$filter*" }
        }

        $split = Split-InstalledApps -Apps $filtered
        $InstalledGrid.ItemsSource = $split.DesktopApps
        $WindowsAppsGrid.ItemsSource = $split.WindowsApps
    }
})

$UninstallBtn.Add_Click({
    $finalSelection = Get-SelectedInstalledApps

    if ($finalSelection.Count -gt 0) {
        $targets = @($finalSelection | Select-Object -Unique Id, Manager, Name, UninstallCommand)
        if ($targets.Count -eq 1) {
            $msg = "Uninstalling $($targets[0].Name)..."
            $promptMsg = "Are you sure you want to uninstall $($targets[0].Name)?"
        } else {
            $msg = "Uninstalling $($targets.Count) packages... Please wait."
            $promptMsg = "Are you sure you want to uninstall $($targets.Count) packages?"
        }

        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, "Confirm Uninstall", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)

        if ($msgResult -eq 'Yes') {
            $syncHash.TargetApps = $finalSelection
            $createRestore = $CreateRestorePointUpdateCheck.IsChecked -eq $true
            Start-WingetJob -Action "Uninstall" -Query "" -Id $targets -StatusMsg $msg -CreateRestore $createRestore -IsAdmin $isActualAdmin
        }
    } else {
        [System.Windows.MessageBox]::Show("Please select at least one installed package to uninstall.")
    }
})

$UpdateBtn.Add_Click({
    $finalSelection = Get-SelectedInstalledApps

    if ($finalSelection.Count -gt 0) {
        $targets = @($finalSelection | Select-Object -Unique Id, Manager, Name)
        if ($targets.Count -eq 1) {
            $msg = "Updating $($targets[0].Name)..."
            $promptMsg = "Are you sure you want to update $($targets[0].Name)?"
        } else {
            $msg = "Updating $($targets.Count) packages... Please wait."
            $promptMsg = "Are you sure you want to update $($targets.Count) packages?"
        }

        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, "Confirm Update", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)

        if ($msgResult -eq 'Yes') {
            $createRestore = $CreateRestorePointUpdateCheck.IsChecked -eq $true
            Start-WingetJob -Action "Update" -Query "" -Id $targets -StatusMsg $msg -CreateRestore $createRestore
        }
    } else {
        [System.Windows.MessageBox]::Show("Please select at least one package to update.")
    }
})

$UpdateAllBtn.Add_Click({
    if ($script:AllInstalledApps -eq $null) {
        [System.Windows.MessageBox]::Show("Please load the installed packages first.")
        return
    }
    # Filter the overall items source for packages that have an available update
    $targets = @($script:AllInstalledApps | Where-Object { $_.HasUpdate -eq $true } | Select-Object Id, Manager, Name)
    
    if ($targets.Count -gt 0) {
        $msg = if ($targets.Count -eq 1) { "Updating 1 package..." } else { "Updating all $($targets.Count) available updates... Please wait." }
        $promptMsg = if ($targets.Count -eq 1) { "Are you sure you want to update 1 package?" } else { "Are you sure you want to update all $($targets.Count) available packages?" }
        
        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, "Confirm Update All", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
        
        if ($msgResult -eq 'Yes') {
            $createRestore = $CreateRestorePointUpdateCheck.IsChecked -eq $true
            Start-WingetJob -Action "Update" -Query "" -Id $targets -StatusMsg $msg -CreateRestore $createRestore
        }
    } else {
        [System.Windows.MessageBox]::Show("No available updates found.")
    }
})

# --- Context Menu Event Handlers ---
$showDetailsAction = {
    param($GridControl)
    $sel = $GridControl.SelectedItem
    if ($sel -ne $null) {
        $mgr = if ($sel.Manager) { $sel.Manager } else { "Winget" }
        Start-WingetJob -Action "ShowDetails" -Query "" -Id $sel.Id -StatusMsg "Loading details for $($sel.Name)..." -Manager $mgr
    }
}
$DiscoverMenuDetails.Add_Click({ &$showDetailsAction $DiscoverGrid })
$QueueMenuDetails.Add_Click({ &$showDetailsAction $QueueGrid })
$InstalledMenuDetails.Add_Click({ &$showDetailsAction $InstalledGrid })
$WindowsAppsMenuDetails.Add_Click({ &$showDetailsAction $WindowsAppsGrid })

$copyIdAction = {
    param($GridControl)
    $sel = $GridControl.SelectedItem
    if ($sel -ne $null) {
        Set-Clipboard -Value $sel.Id
        $StatusText.Text = "Copied ID: $($sel.Id)"
    }
}
$InstalledMenuCopyId.Add_Click({ &$copyIdAction $InstalledGrid })
$WindowsAppsMenuCopyId.Add_Click({ &$copyIdAction $WindowsAppsGrid })

$uninstallContextAction = {
    param($GridControl)
    $sel = $GridControl.SelectedItem
    if ($sel -ne $null) {
        $targets = @($sel | Select-Object Id, Manager, Name, UninstallCommand)
        $msgResult = [System.Windows.MessageBox]::Show("Are you sure you want to uninstall $($sel.Name)?", "Confirm Uninstall", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
        if ($msgResult -eq 'Yes') {
            $syncHash.TargetApps = @($sel)
            $createRestore = $CreateRestorePointUpdateCheck.IsChecked -eq $true
            Start-WingetJob -Action "Uninstall" -Query "" -Id $targets -StatusMsg "Uninstalling $($sel.Name)..." -CreateRestore $createRestore -IsAdmin $isActualAdmin
        }
    }
}
$InstalledMenuUninstall.Add_Click({ &$uninstallContextAction $InstalledGrid })
$WindowsAppsMenuUninstall.Add_Click({ &$uninstallContextAction $WindowsAppsGrid })

# --- Utility Button Event Handlers ---
$UtilSysScanBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will run DISM /RestoreHealth and SFC /scannow.`nThis process checks for system corruption and repairs missing Windows components.`n`nThis process can take up to 20 minutes and might cause high CPU usage. Continue?", "System Scan", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilSystemScan" -Query "" -Id "" -StatusMsg "Running System Scan (DISM & SFC)... Please wait." }
})

$UtilResetWUBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will stop all Windows Update services, clear the software distribution cache, and restart the services.`n`nUse this if updates are failing to download or install. Continue?", "Reset Windows Update", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilResetWU" -Query "" -Id "" -StatusMsg "Resetting Windows Update components..." }
})

$UtilRestorePointBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will create a new Windows System Restore Point.`n`nContinue?", "Create Restore Point", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilRestorePoint" -Query "" -Id "" -StatusMsg "Creating System Restore Point... Please wait." }
})

$UtilOpenRestoreBtn.Add_Click({
    try {
        Start-Process "$env:windir\System32\rstrui.exe"
    } catch {
        [System.Windows.MessageBox]::Show("Failed to open System Restore. It may be disabled on this system.", "Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
    }
})

$UtilLongPathBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will modify the registry to remove the 260-character path limit (MAX_PATH) in Windows.`n`nThis allows applications to access deeply nested files without errors. Continue?", "Enable Long Paths", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilLongPath" -Query "" -Id "" -StatusMsg "Enabling Long Paths... Please wait." }
})

$UtilDisableLongPathBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will restore the default 260-character path limit (MAX_PATH) in Windows.`n`nContinue?", "Disable Long Paths", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilDisableLongPath" -Query "" -Id "" -StatusMsg "Disabling Long Paths... Please wait." }
})

$UtilResetNetBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will flush DNS, release/renew your IP, and completely reset Winsock and TCP/IP configurations.`n`nYou may briefly lose internet connection. Continue?", "Reset Network", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilResetNet" -Query "" -Id "" -StatusMsg "Resetting Network Adapters and configurations..." }
})

$UtilSMBBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("Are you sure you want to enable the legacy SMBv1 protocol?`n`nNote: SMBv1 is considered insecure and should only be enabled if required for connecting to legacy NAS drives or older network printers.", "Enable SMBv1", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilSMB" -Query "" -Id "" -StatusMsg "Enabling SMBv1 Protocol..." }
})

$UtilDisableSMBBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will disable the legacy SMBv1 protocol for better security.`n`nContinue?", "Disable SMBv1", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilDisableSMB" -Query "" -Id "" -StatusMsg "Disabling SMBv1 Protocol..." }
})

$UtilFileSharingBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will enable the 'File and Printer Sharing' firewall rules for all network profiles (Public, Private, Domain) and allow inbound/outbound traffic from ANY IP address.`n`nWarning: Expanding this scope on Public networks can be a security risk. Continue?", "Enable File & Printer Sharing", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilFileSharing" -Query "" -Id "" -StatusMsg "Enabling File and Printer Sharing..." }
})

$UtilDisableFileSharingBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will disable the 'File and Printer Sharing' firewall rules, preventing network discovery and shared folder access.`n`nContinue?", "Disable File & Printer Sharing", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilDisableFileSharing" -Query "" -Id "" -StatusMsg "Disabling File and Printer Sharing..." }
})

$UtilWingetRepairBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will force-reset the Winget package repositories.`n`nUse this if searches are failing or apps refuse to download. Continue?", "Repair Winget Sources", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilWingetRepair" -Query "" -Id "" -StatusMsg "Resetting Winget Sources..." }
})

$UtilStoreRepairBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will run wsreset.exe to clear the Microsoft Store cache.`n`nUse this if Store Apps are stuck on 'Pending' or fail to update. Continue?", "Repair Microsoft Store", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilStoreRepair" -Query "" -Id "" -StatusMsg "Clearing Microsoft Store Cache..." }
})

$UtilInstallChocoBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will download and install the Chocolatey Package Manager.`n`nContinue?", "Install Chocolatey", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilInstallChoco" -Query "" -Id "" -StatusMsg "Installing Chocolatey..." -IsAdmin $true }
})

$UtilDiskCleanupBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will permanently empty the Recycle Bin and delete temporary files in both your User Temp and Windows Temp folders.`n`nContinue?", "Deep Disk Cleanup", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilDiskCleanup" -Query "" -Id "" -StatusMsg "Cleaning up disk space..." }
})

$UtilClearLogsBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will clear all background Windows Event Viewer logs.`n`nThis is useful for freeing up space or starting with a clean slate for troubleshooting. Continue?", "Clear Event Logs", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilClearLogs" -Query "" -Id "" -StatusMsg "Clearing Event Viewer Logs... This may take a moment." }
})

$UtilIconCacheBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will restart the Windows taskbar (explorer.exe) and delete the hidden icon/thumbnail databases to force Windows to rebuild them.`n`nYour screen will blink during this process. Continue?", "Rebuild Icon Cache", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilIconCache" -Query "" -Id "" -StatusMsg "Rebuilding Icon and Thumbnail caches..." }
})

$UtilDriverBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will scan Microsoft Update for missing or outdated hardware drivers, download them, and automatically install them.`n`nThe scan process can take several minutes. Continue?", "Update Hardware Drivers", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilDriverUpdate" -Query "" -Id "" -StatusMsg "Scanning for missing drivers... Please wait." }
})

$UtilSDIOBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will launch Snappy Driver Installer Origin (SDIO).`n`nIf this is your first time, it will automatically download the tool and extract it to an 'SDIO' folder next to this app.`n`nContinue?", "Snappy Driver Installer", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilSDIO" -Query "" -Id "" -StatusMsg "Initializing Snappy Driver Installer... Please wait." }
})

$UtilExportODBCBtn.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = "Select a folder to save your ODBC Registry backups."
    
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $folder = $fbd.SelectedPath
        Start-WingetJob -Action "UtilExportODBC" -Query $folder -Id "" -StatusMsg "Exporting ODBC Data Sources..."
    }
})

$UtilImportODBCBtn.Add_Click({
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = "Registry Files (*.reg)|*.reg|All Files (*.*)|*.*"
    $ofd.Multiselect = $true
    $ofd.Title = "Select the ODBC .reg backup files to import"

    if ($ofd.ShowDialog() -eq $true) {
        $files = @($ofd.FileNames)
        $invalidFiles = [System.Collections.Generic.List[string]]::new()
        $nonOdbcWarnings = [System.Collections.Generic.List[string]]::new()

        foreach ($f in $files) {
            $check = Test-OdbcRegFile -FilePath $f
            if (-not $check.IsValid) {
                $invalidFiles.Add("$(Split-Path -Leaf $f): $($check.Error)")
            } elseif (-not $check.IsOdbcOnly) {
                $sampleKeys = ($check.NonOdbcKeys | Select-Object -First 3) -join "`n  - "
                $nonOdbcWarnings.Add("$(Split-Path -Leaf $f):`n  - $sampleKeys")
            }
        }

        if ($invalidFiles.Count -gt 0) {
            [System.Windows.MessageBox]::Show("Invalid .reg file(s) selected:`n`n$($invalidFiles -join "`n")", "Invalid Registry File", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
            return
        }

        if ($nonOdbcWarnings.Count -gt 0) {
            $warnMsg = "WARNING: The following file(s) contain registry keys OUTSIDE of ODBC.INI:`n`n$($nonOdbcWarnings -join "`n`n")`n`nImporting unverified registry keys as Administrator can alter system settings. Continue anyway?"
            $confirm = [System.Windows.MessageBox]::Show($warnMsg, "Non-ODBC Registry Keys Detected", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
            if ($confirm -ne 'Yes') { return }
        }

        Start-WingetJob -Action "UtilImportODBC" -Query $files -Id "" -StatusMsg "Importing ODBC Data Sources..."
    }
})

#endregion

#region Window Lifecycle & Cleanup

# --- Network Connection Check & Offline Restrictions ---
function Test-InternetConnection {
    try {
        if (-not [System.Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()) { return $false }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        foreach ($url in @("https://www.msftconnecttest.com/connecttest.txt", "http://www.msftconnecttest.com/connecttest.txt")) {
            try {
                $req = [System.Net.WebRequest]::Create($url)
                $req.Timeout = 2500
                $res = $req.GetResponse()
                try { $res.Close() } finally { $res.Dispose() }
                return $true
            } catch {}
        }
        return $false
    } catch {
        return $false
    }
}

# Start Background Network Monitor (Cooperative cancellation via $sync.StopPoller)
$netPollerBlock = {
    param($sync)
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    while (-not $sync.StopPoller) {
        $online = $false
        try {
            if ([System.Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()) {
                foreach ($url in @("https://www.msftconnecttest.com/connecttest.txt", "http://www.msftconnecttest.com/connecttest.txt")) {
                    try {
                        $req = [System.Net.WebRequest]::Create($url)
                        $req.Timeout = 3000
                        $res = $req.GetResponse()
                        try { $res.Close() } finally { $res.Dispose() }
                        $online = $true
                        break
                    } catch {}
                }
            }
        } catch {
            $online = $false
        }
        $sync.IsOnline = $online
        for ($s = 0; $s -lt 6 -and -not $sync.StopPoller; $s++) {
            Start-Sleep -Milliseconds 500
        }
    }
}
$script:netPollerPS = [PowerShell]::Create().AddScript($netPollerBlock).AddArgument($syncHash)
$script:netPollerPS.BeginInvoke() | Out-Null

function Set-OfflineMode {
    if ($script:IsOnline) {
        $NetworkStatusText.Text = "Online"
        $NetworkStatusText.Foreground = "#73D96B"
        $NetworkStatusText.ToolTip = "Connected to the internet."

        if (-not $script:WingetMissing) {
            $DiscoverTab.Header = "Discover / Install"
            $DiscoverTab.IsEnabled = $true
            $UtilWingetRepairBtn.IsEnabled = $true -and $isActualAdmin
        }
        $SearchBtn.Content = "Search"
        $SearchBtn.IsEnabled = $true

        $InstallBtn.Content = "Install Queued Packages"
        $InstallBtn.IsEnabled = $true
        $InstallBtn.Foreground = "#73D96B"

        $UpdateBtn.Content = "Update Selected"
        $UpdateBtn.IsEnabled = $true
        $UpdateBtn.Foreground = "#6BA4FF"

        $UpdateAllBtn.Content = "Update All Apps"
        $UpdateAllBtn.IsEnabled = $true
        $UpdateAllBtn.Foreground = "#73D96B"

        $RefreshInstalledBtn.Content = "Load Installed & Check Updates"

        $UtilInstallChocoBtn.Content = "Install Chocolatey"
        $UtilInstallChocoBtn.IsEnabled = $true -and $isActualAdmin

        $UtilDriverBtn.Content = "Official Microsoft Drivers"
        $UtilDriverBtn.IsEnabled = $true -and $isActualAdmin

        $UtilSDIOBtn.Content = "Snappy Driver Installer (SDIO)"
        $UtilSDIOBtn.IsEnabled = $true -and $isActualAdmin

        $UtilWingetRepairBtn.Content = "Repair Winget Sources"
    } else {
        $NetworkStatusText.Text = "Offline Mode"
        $NetworkStatusText.Foreground = "#FF6B6B"
        $NetworkStatusText.ToolTip = "No internet connection detected. Online features are disabled."

        $DiscoverTab.Header = "Discover (Offline)"
        $DiscoverTab.IsEnabled = $false

        if ($MainTabs.SelectedItem -eq $DiscoverTab -or $MainTabs.SelectedIndex -eq 0) {
            $MainTabs.SelectedIndex = 1
        }

        $SearchBtn.Content = "Search (Offline)"
        $SearchBtn.IsEnabled = $false

        $InstallBtn.Content = "Install Queued (Offline)"
        $InstallBtn.IsEnabled = $false
        $InstallBtn.Foreground = "#888888"

        $UpdateBtn.Content = "Update Selected (Offline)"
        $UpdateBtn.IsEnabled = $false
        $UpdateBtn.Foreground = "#888888"

        $UpdateAllBtn.Content = "Update All (Offline)"
        $UpdateAllBtn.IsEnabled = $false
        $UpdateAllBtn.Foreground = "#888888"

        $RefreshInstalledBtn.Content = "Load Installed (Offline)"

        $UtilInstallChocoBtn.Content = "Install Chocolatey (Offline)"
        $UtilInstallChocoBtn.IsEnabled = $false

        $UtilDriverBtn.Content = "Official MS Drivers (Offline)"
        $UtilDriverBtn.IsEnabled = $false

        $UtilSDIOBtn.Content = "Snappy Driver (Offline)"
        $UtilSDIOBtn.IsEnabled = $false

        $UtilWingetRepairBtn.Content = "Repair Winget Sources (Offline)"
        $UtilWingetRepairBtn.IsEnabled = $false
    }
}

# --- Auto-Load Installed Apps on Startup (Non-Blocking) ---
$Window.Add_Loaded({
    $timer.Start()
    Read-OptimizeStates

    # Avoid blocking the WPF UI thread on startup; reflect NIC state immediately while background poller verifies internet
    $script:IsOnline = [System.Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()
    Set-OfflineMode

    if (-not $script:IsOnline) {
        $MainTabs.SelectedIndex = 1
    }

    $loadMsg = if ($script:IsOnline) { "Loading installed packages and checking for updates... This might take a moment." } else { "Loading installed packages locally (Offline Mode)..." }
    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg $loadMsg -IsAdmin $isActualAdmin
})

# 6. Show the Window and clean up when closed
$Window.ShowDialog() | Out-Null

# Clean shutdown of timers, running jobs, and background runspaces
try { $timer.Stop() } catch {}
$syncHash.StopPoller = $true

if ($script:psInstance) {
    try { $script:psInstance.BeginStop($null, $null) | Out-Null } catch {}
    try { $script:psInstance.Dispose() } catch {}
}
if ($script:netPollerPS) {
    try { $script:netPollerPS.BeginStop($null, $null) | Out-Null } catch {}
    try { $script:netPollerPS.Dispose() } catch {}
}
if ($script:runspace) {
    try { $script:runspace.Close() } catch {}
    try { $script:runspace.Dispose() } catch {}
}
#endregion