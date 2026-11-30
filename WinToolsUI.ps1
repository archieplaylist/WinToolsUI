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

function Get-JobConflictGroup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Action
    )

    switch ($Action) {
        { $_ -in @('Search', 'Installed', 'ShowDetails', 'WinBackup_Verify') } {
            return 'None'
        }
        { $_ -in @('Install', 'Uninstall', 'Update', 'UtilWingetRepair', 'UtilInstallChoco') } {
            return 'PackageManager'
        }
        { $_ -in @('WinBackup_Run', 'WinBackup_Restore') } {
            return 'BackupRestore'
        }
        default {
            return 'SystemMaintenance'
        }
    }
}

function Test-CanStartJob {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Action,

        [object[]]$ActiveJobs = @()
    )

    $group = Get-JobConflictGroup -Action $Action
    foreach ($job in @($ActiveJobs)) {
        if ($null -eq $job) { continue }
        # Prevent duplicate simultaneous Installed refreshes from stacking
        if ($Action -eq 'Installed' -and $job.Action -eq 'Installed') {
            return [PSCustomObject]@{ Allowed = $false; Group = 'Installed'; BlockingJob = $job }
        }
        if ($group -ne 'None' -and $job.ConflictGroup -eq $group) {
            return [PSCustomObject]@{ Allowed = $false; Group = $group; BlockingJob = $job }
        }
    }

    return [PSCustomObject]@{ Allowed = $true; Group = $group; BlockingJob = $null }
}

#endregion

#region WinBackup Engine

function Get-WinBackupDefaultConfig {
    [CmdletBinding()]
    param()
    return [PSCustomObject]@{
        userFolders = @(
            'Desktop', 'Documents', 'Downloads', 'Pictures', 'Videos',
            'Music', 'Favorites', 'SavedGames', 'Contacts', 'Links'
        )
        userDotfiles = @(
            '.ssh', '.gitconfig', '.git-credentials', '.aws', '.kube',
            '.docker\config.json', '.wslconfig', '.npmrc', '.pypirc',
            '.vimrc', '.bashrc', '.zshrc'
        )
        userDataExcludeDirs = @(
            'SteamLibrary', 'steamapps', 'Steam\steamapps', 'Steam\depotcache',
            'Steam\shadercache', 'Steam\downloading', 'Steam\workshop'
        )
        userDataExcludeFiles = @()
        excludeSteamGames = $true
        appDataScopes = @('Roaming', 'Local', 'LocalLow')
        appDataExcludeDirs = @(
            'Temp', 'tmp', 'Cache', 'Cache_Data', 'Caches', 'Code Cache', 'GPUCache',
            'DawnCache', 'DawnGraphiteCache', 'DawnWebGPUCache', 'GrShaderCache',
            'ShaderCache', 'D3DSCache', 'CrashDumps', 'Crashpad', 'SquirrelTemp',
            'Packages', 'Microsoft\Windows\INetCache', 'Microsoft\Windows\WebCache',
            'Microsoft\Windows\Explorer', 'Microsoft\Windows\Temporary Internet Files',
            'Microsoft\Edge\User Data', 'Google\Chrome\User Data',
            'BraveSoftware\Brave-Browser\User Data', 'Vivaldi\User Data',
            'Opera Software\Opera Stable', 'Opera Software\Opera GX Stable',
            'Mozilla\Firefox\Profiles', 'LibreWolf\Profiles', 'zen\Profiles',
            'node_modules', 'npm-cache', 'pip\Cache', 'NuGet\v3-cache',
            'NuGet\http-cache', 'Yarn\Cache', 'pnpm-store', 'JetBrains\*\caches',
            'Code\Cache', 'Code\CachedData', 'Code\CachedExtensionVSIXs',
            'Code\User\workspaceStorage', 'Discord\Cache', 'Discord\Code Cache',
            'Discord\GPUCache', 'Slack\Cache', 'Slack\Code Cache', 'Spotify\Data',
            'Spotify\Storage', 'Steam\htmlcache', 'Steam\steamapps', 'Steam\depotcache',
            'Steam\shadercache', 'Steam\downloading', 'Steam\workshop', 'SteamLibrary',
            'steamapps', 'NVIDIA\DXCache', 'NVIDIA\GLCache', 'AMD\DxCache', 'Intel\ShaderCache'
        )
        appDataExcludeFiles = @(
            '*.tmp', '*.temp', '*.dmp', '*.hdmp', '*.mdmp', '*.log', '*.etl',
            '*.lock', 'Thumbs.db', 'desktop.ini', 'ntuser.dat*', 'UsrClass.dat*'
        )
        browserCacheExcludeDirs = @(
            'Cache', 'Cache_Data', 'Code Cache', 'GPUCache', 'DawnCache',
            'DawnGraphiteCache', 'DawnWebGPUCache', 'GrShaderCache', 'ShaderCache',
            'Service Worker\CacheStorage', 'Service Worker\ScriptCache', 'Crashpad',
            'BrowserMetrics', 'Safe Browsing', 'OptimizationHints', 'ComponentCRX',
            'cache2', 'startupCache', 'jumpListCache', 'thumbnails', 'shader-cache'
        )
        browserCacheExcludeFiles = @(
            '*.tmp', '*.log', 'LOCK', 'lockfile', 'parent.lock', '.parentlock'
        )
        robocopyThreads       = 8
        robocopyRetries       = 2
        robocopyWaitSeconds   = 2
        defaultConflictPolicy = 'BackupBeforeOverwrite'
    }
}

function Initialize-WBLogFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    $parent = Split-Path -Path $Path -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $script:WBLogFilePath = $Path
    $header = "=== WinBackup Log Started: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ==="
    Add-Content -LiteralPath $script:WBLogFilePath -Value $header -Encoding UTF8
}

function Reset-WBLogFile {
    [CmdletBinding()]
    param()
    $script:WBLogFilePath = $null
}

function Write-WBLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'DRYRUN')]
        [string]$Level = 'INFO'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $prefix = ''
    if ($script:WBSyncHash -and $script:WBSyncHash.JobPrefix) {
        $prefix = "$($script:WBSyncHash.JobPrefix) "
    }
    $line = "$prefix[$timestamp] [$Level] $Message"

    if ($script:WBSyncHash -and $script:WBSyncHash.LogQueue) {
        $script:WBSyncHash.LogQueue.Enqueue($line)
    }

    $logPath = if ($script:WBSyncHash -and $script:WBSyncHash.WBLogFilePath) { $script:WBSyncHash.WBLogFilePath } else { $script:WBLogFilePath }
    if ($logPath) {
        $lockObj = if ($script:WBSyncHash -and $script:WBSyncHash.WBLogLock) { $script:WBSyncHash.WBLogLock } else { $null }
        $locked = $false
        try {
            if ($lockObj) {
                [System.Threading.Monitor]::Enter($lockObj)
                $locked = $true
            }
            Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue
        }
        catch {
            # Ignore logging I/O errors so main operation continues
        }
        finally {
            if ($locked -and $lockObj) {
                [System.Threading.Monitor]::Exit($lockObj)
            }
        }
    }
}

function Test-WBCancelled {
    [CmdletBinding()]
    param()
    if ($script:WBSyncHash -and $script:WBSyncHash.CancelRequested) {
        throw 'Operation cancelled by user.'
    }
}

function Test-WBIsAdmin {
    [CmdletBinding()]
    param()
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        return $false
    }
}

function Get-CurrentUserContext {
    [CmdletBinding()]
    param()

    $sid = ''
    try {
        $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    }
    catch {
        $sid = 'UNKNOWN'
    }

    $osCaption = 'Windows'
    $osBuild = ''
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $osCaption = $os.Caption
        $osBuild = "$($os.Version) (Build $($os.BuildNumber))"
    }
    catch {
        $osCaption = [System.Environment]::OSVersion.VersionString
    }

    return [PSCustomObject]@{
        ComputerName = $env:COMPUTERNAME
        UserName     = $env:USERNAME
        UserDomain   = $env:USERDOMAIN
        UserSID      = $sid
        UserProfile  = $env:USERPROFILE
        OSCaption    = $osCaption
        OSBuild      = $osBuild
        Timestamp    = (Get-Date -Format 'o')
    }
}

function Ensure-WBDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [switch]$DryRun
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        if ($DryRun) {
            Write-WBLog "[DryRun] Would create directory: $Path" -Level DRYRUN
        }
        else {
            New-Item -ItemType Directory -Path $Path -Force | Out-Null
        }
    }
}

function Format-ByteSize {
    [CmdletBinding()]
    param([double]$Bytes)

    if ($Bytes -ge 1TB) { return ('{0:N2} TB' -f ($Bytes / 1TB)) }
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return ('{0:N0} B' -f $Bytes)
}

function Format-Duration {
    [CmdletBinding()]
    param([double]$Seconds)

    if ($Seconds -lt 0 -or [double]::IsNaN($Seconds) -or [double]::IsInfinity($Seconds)) {
        return '--:--'
    }
    $span = [TimeSpan]::FromSeconds([Math]::Round($Seconds))
    if ($span.TotalDays -ge 1) {
        return ('{0}d {1:00}:{2:00}:{3:00}' -f [int][Math]::Floor($span.TotalDays), $span.Hours, $span.Minutes, $span.Seconds)
    }
    if ($span.TotalHours -ge 1) {
        return ('{0}:{1:00}:{2:00}' -f [int][Math]::Floor($span.TotalHours), $span.Minutes, $span.Seconds)
    }
    return ('{0:00}:{1:00}' -f $span.Minutes, $span.Seconds)
}

function ConvertFrom-SecureStringToPlainText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Security.SecureString]$SecureString
    )
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
    try {
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

function Get-DerivedKeys {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Password,

        [Parameter(Mandatory = $true)]
        [byte[]]$Salt,

        [int]$Iterations = 100000,

        [string]$Kdf = 'PBKDF2-SHA256'
    )

    $passwordBytes = [System.Text.Encoding]::UTF8.GetBytes($Password)
    $kdfUsed = $Kdf
    $pbkdf2 = $null

    try {
        if ($Kdf -eq 'PBKDF2-SHA256') {
            try {
                $pbkdf2 = New-Object System.Security.Cryptography.Rfc2898DeriveBytes(
                    $passwordBytes,
                    $Salt,
                    $Iterations,
                    [System.Security.Cryptography.HashAlgorithmName]::SHA256
                )
            }
            catch {
                $kdfUsed = 'PBKDF2-SHA1'
                $pbkdf2 = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($passwordBytes, $Salt, $Iterations)
            }
        }
        else {
            $pbkdf2 = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($passwordBytes, $Salt, $Iterations)
        }

        $keyMaterial = $pbkdf2.GetBytes(64)
        $encKey = New-Object byte[] 32
        $macKey = New-Object byte[] 32
        [Array]::Copy($keyMaterial, 0, $encKey, 0, 32)
        [Array]::Copy($keyMaterial, 32, $macKey, 0, 32)

        return [PSCustomObject]@{
            EncKey = $encKey
            MacKey = $macKey
            Kdf    = $kdfUsed
        }
    }
    finally {
        if ($pbkdf2) { $pbkdf2.Dispose() }
        [Array]::Clear($passwordBytes, 0, $passwordBytes.Length)
    }
}

function Compare-ByteArraysConstantTime {
    [CmdletBinding()]
    param(
        [byte[]]$A,
        [byte[]]$B
    )
    if ($null -eq $A -or $null -eq $B -or $A.Length -ne $B.Length) {
        return $false
    }
    $diff = 0
    for ($i = 0; $i -lt $A.Length; $i++) {
        $diff = $diff -bor ($A[$i] -bxor $B[$i])
    }
    return ($diff -eq 0)
}

function Protect-StringToFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$PlainText,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [Security.SecureString]$Password
    )

    $plainPassword = ConvertFrom-SecureStringToPlainText -SecureString $Password
    $iterations = 100000

    $salt = New-Object byte[] 16
    $iv = New-Object byte[] 16
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $rng.GetBytes($salt)
        $rng.GetBytes($iv)
    }
    finally {
        $rng.Dispose()
    }

    $keys = Get-DerivedKeys -Password $plainPassword -Salt $salt -Iterations $iterations -Kdf 'PBKDF2-SHA256'
    $plainBytes = [System.Text.Encoding]::UTF8.GetBytes($PlainText)

    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256
    $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC
    $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
    $aes.Key = $keys.EncKey
    $aes.IV = $iv

    $cipherBytes = $null
    try {
        $encryptor = $aes.CreateEncryptor()
        try {
            $cipherBytes = $encryptor.TransformFinalBlock($plainBytes, 0, $plainBytes.Length)
        }
        finally {
            $encryptor.Dispose()
        }
    }
    finally {
        $aes.Dispose()
        [Array]::Clear($plainBytes, 0, $plainBytes.Length)
    }

    # Encrypt-then-MAC: HMAC-SHA256 over (salt || iv || ciphertext)
    $macInput = New-Object byte[] ($salt.Length + $iv.Length + $cipherBytes.Length)
    [Array]::Copy($salt, 0, $macInput, 0, $salt.Length)
    [Array]::Copy($iv, 0, $macInput, $salt.Length, $iv.Length)
    [Array]::Copy($cipherBytes, 0, $macInput, $salt.Length + $iv.Length, $cipherBytes.Length)

    $hmac = New-Object System.Security.Cryptography.HMACSHA256(,$keys.MacKey)
    try {
        $tag = $hmac.ComputeHash($macInput)
    }
    finally {
        $hmac.Dispose()
    }

    $envelope = [ordered]@{
        version    = 1
        cipher     = 'AES-256-CBC'
        mac        = 'HMAC-SHA256'
        kdf        = $keys.Kdf
        iterations = $iterations
        salt       = [Convert]::ToBase64String($salt)
        iv         = [Convert]::ToBase64String($iv)
        hmac       = [Convert]::ToBase64String($tag)
        ciphertext = [Convert]::ToBase64String($cipherBytes)
    }

    $parent = Split-Path -Path $OutputPath -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    ($envelope | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath $OutputPath -Encoding UTF8
}

function Unprotect-StringFromFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputPath,

        [Parameter(Mandatory = $true)]
        [Security.SecureString]$Password
    )

    if (-not (Test-Path -LiteralPath $InputPath)) {
        throw "Encrypted file not found: $InputPath"
    }

    $envelope = (Get-Content -LiteralPath $InputPath -Raw -Encoding UTF8) | ConvertFrom-Json
    $salt = [Convert]::FromBase64String($envelope.salt)
    $iv = [Convert]::FromBase64String($envelope.iv)
    $expectedTag = [Convert]::FromBase64String($envelope.hmac)
    $cipherBytes = [Convert]::FromBase64String($envelope.ciphertext)
    $iterations = [int]$envelope.iterations
    $kdf = [string]$envelope.kdf

    $plainPassword = ConvertFrom-SecureStringToPlainText -SecureString $Password
    $keys = Get-DerivedKeys -Password $plainPassword -Salt $salt -Iterations $iterations -Kdf $kdf

    $macInput = New-Object byte[] ($salt.Length + $iv.Length + $cipherBytes.Length)
    [Array]::Copy($salt, 0, $macInput, 0, $salt.Length)
    [Array]::Copy($iv, 0, $macInput, $salt.Length, $iv.Length)
    [Array]::Copy($cipherBytes, 0, $macInput, $salt.Length + $iv.Length, $cipherBytes.Length)

    $hmac = New-Object System.Security.Cryptography.HMACSHA256(,$keys.MacKey)
    try {
        $actualTag = $hmac.ComputeHash($macInput)
    }
    finally {
        $hmac.Dispose()
    }

    if (-not (Compare-ByteArraysConstantTime -A $expectedTag -B $actualTag)) {
        throw "Decryption failed for '$InputPath': incorrect password or corrupted file."
    }

    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.KeySize = 256
    $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC
    $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
    $aes.Key = $keys.EncKey
    $aes.IV = $iv

    try {
        $decryptor = $aes.CreateDecryptor()
        try {
            $plainBytes = $decryptor.TransformFinalBlock($cipherBytes, 0, $cipherBytes.Length)
            return [System.Text.Encoding]::UTF8.GetString($plainBytes)
        }
        finally {
            $decryptor.Dispose()
        }
    }
    finally {
        $aes.Dispose()
    }
}

function Format-WBProcessArguments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$ArgList
    )
    $quoted = foreach ($a in $ArgList) {
        if ([string]::IsNullOrEmpty($a)) { '""' }
        elseif ($a -match '[\s"]') {
            $escaped = $a -replace '(\\*)"', '$1$1\"'
            $escaped = $escaped -replace '(\\+)$', '$1$1'
            "`"$escaped`""
        }
        else { $a }
    }
    return ($quoted -join ' ')
}

function Update-WBProgressUi {
    [CmdletBinding()]
    param(
        [string]$Activity = '',
        [Nullable[int]]$Percent = $null,
        [double]$CurrentBytes = 0,
        [double]$TotalBytes = 0,
        [TimeSpan]$Elapsed = [TimeSpan]::Zero,
        [string]$Status = ''
    )

    if (-not $script:WBSyncHash) { return }

    if ($Status) {
        $script:WBSyncHash.StatusMsg = if ($Activity) { "$Activity - $Status" } else { $Status }
        return
    }

    if ($null -ne $Percent) {
        $pct = [Math]::Max(0, [Math]::Min(100, [int]$Percent))
        $script:WBSyncHash.Progress = $pct

        $speedText = ''
        $etaText = ''
        if ($Elapsed.TotalSeconds -ge 1 -and $CurrentBytes -gt 0) {
            $speed = $CurrentBytes / $Elapsed.TotalSeconds
            $speedText = (Format-ByteSize -Bytes $speed) + '/s'
            if ($TotalBytes -gt $CurrentBytes) {
                $etaText = 'ETA ' + (Format-Duration -Seconds (($TotalBytes - $CurrentBytes) / $speed))
            }
        }

        $bytesText = if ($TotalBytes -gt 0) {
            '{0} / {1}' -f (Format-ByteSize -Bytes $CurrentBytes), (Format-ByteSize -Bytes $TotalBytes)
        }
        else {
            Format-ByteSize -Bytes $CurrentBytes
        }

        $msg = "$Activity ($bytesText"
        if ($speedText) { $msg += ", $speedText" }
        if ($etaText) { $msg += ", $etaText" }
        $msg += ')'
        $script:WBSyncHash.StatusMsg = $msg
    }
}

function Get-RobocopyPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$CoreArgs
    )

    $planArgs = New-Object System.Collections.Generic.List[string]
    foreach ($a in $CoreArgs) { $planArgs.Add($a) }
    $planArgs.Add('/L')
    $planArgs.Add('/BYTES')
    $planArgs.Add('/NJH')
    $planArgs.Add('/NFL')
    $planArgs.Add('/NDL')

    $out = & robocopy.exe @planArgs 2>&1

    $numericRows = New-Object System.Collections.Generic.List[object]
    foreach ($line in $out) {
        if ([string]$line -match '^\s*[^:]+:\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*$') {
            $numericRows.Add([PSCustomObject]@{
                Total  = [int64]$Matches[1]
                Copied = [int64]$Matches[2]
            })
        }
    }

    if ($numericRows.Count -ge 3) {
        return [PSCustomObject]@{
            TotalBytes = $numericRows[2].Copied
            TotalFiles = $numericRows[1].Copied
        }
    }
    return [PSCustomObject]@{ TotalBytes = [int64]0; TotalFiles = [int64]0 }
}

function Backup-ConflictingFiles {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Source,

        [Parameter(Mandatory = $true)]
        [string]$Destination,

        [Parameter(Mandatory = $true)]
        [string]$PreRestoreDir,

        [switch]$DryRun
    )

    if (-not (Test-Path -LiteralPath $Source) -or -not (Test-Path -LiteralPath $Destination)) {
        return 0
    }

    $backedUpCount = 0
    $sourceRoot = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')

    $sourceFiles = Get-ChildItem -LiteralPath $sourceRoot -File -Recurse -ErrorAction SilentlyContinue
    foreach ($file in $sourceFiles) {
        Test-WBCancelled
        $relPath = $file.FullName.Substring($sourceRoot.Length).TrimStart('\')
        $targetFile = Join-Path -Path $Destination -ChildPath $relPath

        if (Test-Path -LiteralPath $targetFile) {
            $backupFile = Join-Path -Path $PreRestoreDir -ChildPath $relPath
            if ($DryRun) {
                $backedUpCount++
            }
            else {
                $backupParent = Split-Path -Path $backupFile -Parent
                if (-not (Test-Path -LiteralPath $backupParent)) {
                    New-Item -ItemType Directory -Path $backupParent -Force | Out-Null
                }
                Copy-Item -LiteralPath $targetFile -Destination $backupFile -Force -ErrorAction SilentlyContinue
                $backedUpCount++
            }
        }
    }

    if ($backedUpCount -gt 0) {
        if ($DryRun) {
            Write-WBLog "[DryRun] Would back up $backedUpCount existing file(s) to $PreRestoreDir before overwriting." -Level DRYRUN
        }
        else {
            Write-WBLog "Backed up $backedUpCount existing file(s) to $PreRestoreDir before overwriting." -Level INFO
        }
    }

    return $backedUpCount
}

function Resolve-ExcludeDirs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseRoot,

        [string[]]$ExcludeDirs = @(),
        [string[]]$ExtraExcludeDirs = @(),
        [string]$ScopePrefix = ''
    )

    $resolved = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $allEntries = @()
    if ($ExcludeDirs) { $allEntries += $ExcludeDirs }
    if ($ExtraExcludeDirs) { $allEntries += $ExtraExcludeDirs }

    foreach ($rawEntry in $allEntries) {
        if ([string]::IsNullOrWhiteSpace($rawEntry)) { continue }
        $entry = $rawEntry.Trim()

        if ([System.IO.Path]::IsPathRooted($entry)) {
            $candidate = $entry.TrimEnd('\')
            if ($candidate -match '^[A-Za-z]:$') { $candidate += '\' }
        }
        elseif ($entry.Contains('\')) {
            $rel = $entry.TrimStart('\')
            if ($ScopePrefix -and $rel.StartsWith("$ScopePrefix\", [System.StringComparison]::OrdinalIgnoreCase)) {
                $rel = $rel.Substring($ScopePrefix.Length + 1)
            }
            $candidate = (Join-Path -Path $BaseRoot -ChildPath $rel).TrimEnd('\')
        }
        else {
            $candidate = $entry
        }

        if ($seen.Add($candidate)) {
            $resolved.Add($candidate)
        }
    }

    return $resolved.ToArray()
}

function Invoke-SafeRobocopy {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Source,

        [Parameter(Mandatory = $true)]
        [string]$Destination,

        [string[]]$ExcludeDirs = @(),
        [string[]]$ExcludeFiles = @(),
        [int]$Threads = 8,
        [int]$Retries = 2,
        [int]$WaitSeconds = 2,

        [ValidateSet('Overwrite', 'SkipExisting', 'BackupBeforeOverwrite')]
        [string]$ConflictPolicy = 'Overwrite',

        [string]$PreRestoreBackupDir = '',
        [switch]$DryRun,

        [switch]$ShowProgress,
        [string]$Activity = 'Robocopy'
    )

    Test-WBCancelled

    if (-not (Test-Path -LiteralPath $Source)) {
        Write-WBLog "Source path does not exist, skipping: $Source" -Level WARN
        return [PSCustomObject]@{ Success = $true; ExitCode = 0; Skipped = $true }
    }

    if ($ConflictPolicy -eq 'BackupBeforeOverwrite' -and $PreRestoreBackupDir) {
        Backup-ConflictingFiles -Source $Source -Destination $Destination -PreRestoreDir $PreRestoreBackupDir -DryRun:$DryRun | Out-Null
    }

    if (-not $DryRun) {
        Ensure-WBDirectory -Path $Destination
    }

    $cleanSource = $Source.TrimEnd('\')
    if ($cleanSource -match '^[A-Za-z]:$') { $cleanSource += '\' }
    $cleanDest = $Destination.TrimEnd('\')
    if ($cleanDest -match '^[A-Za-z]:$') { $cleanDest += '\' }

    $coreArgs = New-Object System.Collections.Generic.List[string]
    $coreArgs.Add($cleanSource)
    $coreArgs.Add($cleanDest)
    $coreArgs.Add('/E')
    $coreArgs.Add('/COPY:DAT')
    $coreArgs.Add('/DCOPY:DAT')
    $coreArgs.Add('/XJ')
    $coreArgs.Add("/R:$Retries")
    $coreArgs.Add("/W:$WaitSeconds")

    if ($ConflictPolicy -eq 'SkipExisting') {
        $coreArgs.Add('/XC')
        $coreArgs.Add('/XN')
        $coreArgs.Add('/XO')
    }

    if ($ExcludeDirs -and $ExcludeDirs.Count -gt 0) {
        $coreArgs.Add('/XD')
        foreach ($d in $ExcludeDirs) {
            if (-not [string]::IsNullOrWhiteSpace($d)) {
                $coreArgs.Add($d)
            }
        }
    }

    if ($ExcludeFiles -and $ExcludeFiles.Count -gt 0) {
        $coreArgs.Add('/XF')
        foreach ($f in $ExcludeFiles) {
            if (-not [string]::IsNullOrWhiteSpace($f)) {
                $coreArgs.Add($f)
            }
        }
    }

    $useProgress = [bool]$ShowProgress -and -not $DryRun

    $argsList = New-Object System.Collections.Generic.List[string]
    foreach ($a in $coreArgs) { $argsList.Add($a) }
    $argsList.Add("/MT:$Threads")
    $argsList.Add('/NP')
    $argsList.Add('/NJH')
    $argsList.Add('/NDL')
    if ($useProgress) {
        $argsList.Add('/BYTES')
    }
    else {
        $argsList.Add('/NFL')
    }

    if ($DryRun) {
        $argsList.Add('/L')
    }

    $actionLabel = if ($DryRun) { '[DryRun] Robocopy' } else { 'Robocopy' }
    Write-WBLog "$actionLabel`: '$cleanSource' -> '$cleanDest' (Policy: $ConflictPolicy)" -Level $(if ($DryRun) { 'DRYRUN' } else { 'INFO' })

    $totalBytes = [int64]0
    if ($useProgress) {
        Update-WBProgressUi -Activity $Activity -Status 'Scanning source (calculating size)...'
        $plan = Get-RobocopyPlan -CoreArgs $coreArgs.ToArray()
        $totalBytes = [int64]$plan.TotalBytes
    }

    $copiedBytes = [int64]0
    $startTime = Get-Date
    $lastUpdate = [DateTime]::MinValue
    $tailLines = New-Object System.Collections.Generic.List[string]

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'robocopy.exe'
    $psi.Arguments = Format-WBProcessArguments -ArgList $argsList.ToArray()
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    [void]$proc.Start()
    if ($script:WBSyncHash) {
        $script:WBSyncHash.ActiveChildPid = $proc.Id
        if ($script:WBSyncHash.ActiveChildPids) {
            [void]$script:WBSyncHash.ActiveChildPids.TryAdd($proc.Id, $true)
        }
    }

    try {
        while ($null -ne ($line = $proc.StandardOutput.ReadLine())) {
            if ($script:WBSyncHash -and $script:WBSyncHash.CancelRequested) {
                try { if (-not $proc.HasExited) { $proc.Kill() } } catch {}
                throw 'Operation cancelled by user.'
            }
            $tailLines.Add($line)
            if ($tailLines.Count -gt 20) { $tailLines.RemoveAt(0) }

            if ($useProgress) {
                $tokens = $line -split "`t"
                if ($tokens.Count -ge 5) {
                    $size = [int64]0
                    if ([int64]::TryParse($tokens[3].Trim(), [ref]$size)) {
                        $copiedBytes += $size
                        $now = Get-Date
                        if (($now - $lastUpdate).TotalMilliseconds -ge 250) {
                            $lastUpdate = $now
                            $pct = if ($totalBytes -gt 0) {
                                [int][Math]::Min(99, [Math]::Floor(($copiedBytes * 100.0) / $totalBytes))
                            }
                            else { 0 }
                            Update-WBProgressUi -Activity $Activity -Percent $pct `
                                -CurrentBytes $copiedBytes -TotalBytes $totalBytes -Elapsed ($now - $startTime)
                        }
                    }
                }
            }
        }
        $proc.WaitForExit()
        $exitCode = $proc.ExitCode
    }
    finally {
        if ($script:WBSyncHash) {
            if ($script:WBSyncHash.ActiveChildPids) {
                $removed = $false
                [void]$script:WBSyncHash.ActiveChildPids.TryRemove($proc.Id, [ref]$removed)
            }
            $script:WBSyncHash.ActiveChildPid = $null
        }
        try { $proc.Dispose() } catch {}
    }

    if ($useProgress) {
        Update-WBProgressUi -Activity $Activity -Percent 100 `
            -CurrentBytes ([Math]::Max($copiedBytes, $totalBytes)) -TotalBytes $totalBytes `
            -Elapsed ((Get-Date) - $startTime)
    }

    $output = $tailLines.ToArray()

    if ($exitCode -ge 8) {
        Write-WBLog "Robocopy completed with errors (exit code $exitCode) for '$cleanSource'." -Level WARN
        if ($script:WBLogFilePath -and $output) {
            $summaryLines = $output | Select-Object -Last 12
            Add-Content -LiteralPath $script:WBLogFilePath -Value ($summaryLines -join [Environment]::NewLine) -Encoding UTF8 -ErrorAction SilentlyContinue
        }
        return [PSCustomObject]@{ Success = $false; ExitCode = $exitCode; Skipped = $false }
    }

    Write-WBLog "Robocopy finished (exit code $exitCode): '$cleanSource'" -Level OK
    return [PSCustomObject]@{ Success = $true; ExitCode = $exitCode; Skipped = $false }
}

function Write-BackupManifest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [hashtable]$ManifestData
    )

    $manifestPath = Join-Path -Path $BackupDir -ChildPath 'manifest.json'
    $json = $ManifestData | ConvertTo-Json -Depth 8
    Set-Content -LiteralPath $manifestPath -Value $json -Encoding UTF8
    Write-WBLog "Saved backup manifest: $manifestPath" -Level OK
    return $manifestPath
}

function Read-BackupManifest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir
    )

    $manifestPath = Join-Path -Path $BackupDir -ChildPath 'manifest.json'
    if (-not (Test-Path -LiteralPath $manifestPath)) {
        throw "Manifest not found at '$manifestPath'. Is this a valid WinBackup folder?"
    }

    $raw = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8
    return ($raw | ConvertFrom-Json)
}

function Get-BackupFolders {
    [CmdletBinding()]
    param([string]$RootDir)
    if ([string]::IsNullOrWhiteSpace($RootDir) -or -not (Test-Path -LiteralPath $RootDir)) {
        return @()
    }
    if (Test-Path -LiteralPath (Join-Path -Path $RootDir -ChildPath 'manifest.json')) {
        return @(Get-Item -LiteralPath $RootDir)
    }
    return @(Get-ChildItem -LiteralPath $RootDir -Directory -Filter 'WinBackup_*' -ErrorAction SilentlyContinue |
        Where-Object { Test-Path -LiteralPath (Join-Path -Path $_.FullName -ChildPath 'manifest.json') } |
        Sort-Object -Property Name -Descending)
}

function Get-BackupContentsSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir
    )

    $manifest = Read-BackupManifest -BackupDir $BackupDir

    $userFolders = @()
    $foldersDir = Join-Path $BackupDir 'user-data\folders'
    if (Test-Path -LiteralPath $foldersDir) {
        $userFolders = @(Get-ChildItem -LiteralPath $foldersDir -Directory -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name)
    }

    $userDotfiles = @()
    $dotfilesDir = Join-Path $BackupDir 'user-data\dotfiles'
    if (Test-Path -LiteralPath $dotfilesDir) {
        $topItems = @(Get-ChildItem -LiteralPath $dotfilesDir -Force -ErrorAction SilentlyContinue)
        foreach ($ti in $topItems) {
            if ($ti.Name -eq '.docker' -and (Test-Path -LiteralPath (Join-Path $ti.FullName 'config.json'))) {
                $userDotfiles += '.docker\config.json'
            }
            else {
                $userDotfiles += $ti.Name
            }
        }
    }

    $appDataScopes = @()
    $appDataItems = @()
    $appDataDir = Join-Path $BackupDir 'appdata'
    if (Test-Path -LiteralPath $appDataDir) {
        foreach ($sc in @('Roaming', 'Local', 'LocalLow')) {
            $scPath = Join-Path $appDataDir $sc
            if (Test-Path -LiteralPath $scPath) {
                $appDataScopes += $sc
                $subApps = @(Get-ChildItem -LiteralPath $scPath -Directory -ErrorAction SilentlyContinue | Sort-Object -Property Name)
                foreach ($sa in $subApps) {
                    $appDataItems += "$sc\$($sa.Name)"
                }
            }
        }
    }

    $browsers = @()
    $browsersDir = Join-Path $BackupDir 'browsers'
    if (Test-Path -LiteralPath $browsersDir) {
        $browsers = @(Get-ChildItem -LiteralPath $browsersDir -Directory -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name)
    }

    $hasEncCreds = Test-Path -LiteralPath (Join-Path $BackupDir 'credentials\generic-credentials.enc')
    $hasPlainCreds = Test-Path -LiteralPath (Join-Path $BackupDir 'credentials\generic-credentials.json')
    $hasCreds = $hasEncCreds -or $hasPlainCreds

    $hasEncWifi = Test-Path -LiteralPath (Join-Path $BackupDir 'wifi\profiles.enc')
    $wifiDir = Join-Path $BackupDir 'wifi'
    $hasPlainWifi = (Test-Path -LiteralPath $wifiDir) -and (@(Get-ChildItem -LiteralPath $wifiDir -Filter '*.xml' -File -ErrorAction SilentlyContinue).Count -gt 0)
    $hasWifi = $hasEncWifi -or $hasPlainWifi

    $wingetPath = Join-Path $BackupDir 'apps\winget-apps.json'
    $summaryPath = Join-Path $BackupDir 'apps\installed-apps-summary.md'
    $hasWinget = Test-Path -LiteralPath $wingetPath
    $hasSummary = Test-Path -LiteralPath $summaryPath
    $hasApps = (Test-Path -LiteralPath (Join-Path $BackupDir 'apps'))

    $availableCategories = @()
    if ($userFolders.Count -gt 0 -or $userDotfiles.Count -gt 0) { $availableCategories += 'UserData' }
    if ($appDataScopes.Count -gt 0) { $availableCategories += 'AppData' }
    if ($browsers.Count -gt 0) { $availableCategories += 'BrowserData' }
    if ($hasCreds) { $availableCategories += 'Credentials' }
    if ($hasWifi) { $availableCategories += 'WifiProfiles' }
    if ($hasApps) { $availableCategories += 'InstalledApps' }

    return [PSCustomObject]@{
        BackupDir           = $BackupDir
        Manifest            = $manifest
        AvailableCategories = $availableCategories
        UserFolders         = $userFolders
        UserDotfiles        = $userDotfiles
        AppDataScopes       = $appDataScopes
        AppDataItems        = $appDataItems
        Browsers            = $browsers
        HasCredentials      = $hasCreds
        HasEncryptedCreds   = $hasEncCreds
        HasWifi             = $hasWifi
        HasEncryptedWifi    = $hasEncWifi
        HasAnyEncrypted     = ($hasEncCreds -or $hasEncWifi)
        HasApps             = $hasApps
        HasWingetApps       = $hasWinget
        WingetAppsPath      = $wingetPath
        HasAppsSummary      = $hasSummary
        AppsSummaryPath     = $summaryPath
    }
}

function Resolve-KnownFolderPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FolderName
    )

    $shellFolderMap = @{
        'Desktop'    = 'Desktop'
        'Documents'  = 'Personal'
        'Downloads'  = '{374DE290-123F-4565-9164-39C4925E467B}'
        'Pictures'   = 'My Pictures'
        'Videos'     = 'My Video'
        'Music'      = 'My Music'
        'Favorites'  = 'Favorites'
        'SavedGames' = '{4C5C32FF-BB9D-43B0-B5B4-2D72E54EAAA4}'
        'Contacts'   = '{56784854-C6CB-462B-8169-88E350ACB882}'
        'Links'      = '{BFB9D5E0-C6A9-404C-B2B2-AE6DB6AF4968}'
    }

    $regPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
    if ($shellFolderMap.ContainsKey($FolderName)) {
        try {
            $regValName = $shellFolderMap[$FolderName]
            $props = Get-ItemProperty -Path $regPath -Name $regValName -ErrorAction Stop
            $rawPath = $props.$regValName
            if (-not [string]::IsNullOrWhiteSpace($rawPath)) {
                $expanded = [Environment]::ExpandEnvironmentVariables($rawPath)
                if (-not [string]::IsNullOrWhiteSpace($expanded)) {
                    return $expanded
                }
            }
        }
        catch {
            # Fall through to default path resolution
        }
    }

    $defaultName = if ($FolderName -eq 'SavedGames') { 'Saved Games' } else { $FolderName }
    return (Join-Path -Path $env:USERPROFILE -ChildPath $defaultName)
}

function Backup-UserData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [string[]]$SelectedFolders = $null,
        [string[]]$SelectedDotfiles = $null,
        [string[]]$ExtraExcludeDirs = @(),
        [string[]]$ExtraExcludeFiles = @(),
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'UserData'
    )

    Write-WBLog '=== Starting User Data Backup ===' -Level INFO
    $destRoot = Join-Path -Path $BackupDir -ChildPath 'user-data'
    $foldersDest = Join-Path -Path $destRoot -ChildPath 'folders'
    $dotfilesDest = Join-Path -Path $destRoot -ChildPath 'dotfiles'

    $stats = [ordered]@{
        foldersBackedUp  = @()
        dotfilesBackedUp = @()
        warnings         = @()
    }

    $configuredExcludeDirs = @()
    if ($Config.PSObject.Properties['userDataExcludeDirs'] -and $Config.userDataExcludeDirs) {
        $configuredExcludeDirs = @($Config.userDataExcludeDirs)
    }

    $allExcludeFiles = @()
    if ($Config.PSObject.Properties['userDataExcludeFiles'] -and $Config.userDataExcludeFiles) {
        $allExcludeFiles += @($Config.userDataExcludeFiles)
    }
    if ($ExtraExcludeFiles) {
        $allExcludeFiles += @($ExtraExcludeFiles)
    }

    $rawExcludeDirs = @()
    if ($configuredExcludeDirs) { $rawExcludeDirs += $configuredExcludeDirs }
    if ($ExtraExcludeDirs) { $rawExcludeDirs += @($ExtraExcludeDirs) }

    $foldersToRun = if ($null -ne $SelectedFolders) { @($SelectedFolders) } else { @($Config.userFolders) }
    $dotfilesToRun = if ($null -ne $SelectedDotfiles) { @($SelectedDotfiles) } else { @($Config.userDotfiles) }

    foreach ($folderName in $foldersToRun) {
        Test-WBCancelled
        $srcPath = Resolve-KnownFolderPath -FolderName $folderName
        if (-not (Test-Path -LiteralPath $srcPath)) {
            Write-WBLog "Known folder '$folderName' not found at '$srcPath', skipping." -Level WARN
            $stats.warnings += "Missing folder: $folderName ($srcPath)"
            continue
        }

        $cleanSrcPath = $srcPath.TrimEnd('\')
        $skipFolder = $false
        foreach ($ex in $rawExcludeDirs) {
            if ([string]::IsNullOrWhiteSpace($ex)) { continue }
            $trimmedEx = $ex.Trim().TrimEnd('\')
            if ($trimmedEx.Equals($folderName, [System.StringComparison]::OrdinalIgnoreCase) -or
                $trimmedEx.Equals($cleanSrcPath, [System.StringComparison]::OrdinalIgnoreCase)) {
                $skipFolder = $true
                break
            }
        }
        if ($skipFolder) {
            Write-WBLog "Skipping excluded known folder: $folderName ($srcPath)" -Level INFO
            continue
        }

        $targetDir = Join-Path -Path $foldersDest -ChildPath $folderName
        $excludeDirs = Resolve-ExcludeDirs -BaseRoot $srcPath `
            -ExcludeDirs $configuredExcludeDirs `
            -ExtraExcludeDirs $ExtraExcludeDirs `
            -ScopePrefix $folderName

        $res = Invoke-SafeRobocopy -Source $srcPath -Destination $targetDir `
            -ExcludeDirs $excludeDirs `
            -ExcludeFiles $allExcludeFiles `
            -Threads $Config.robocopyThreads `
            -Retries $Config.robocopyRetries `
            -WaitSeconds $Config.robocopyWaitSeconds `
            -ConflictPolicy 'Overwrite' `
            -DryRun:$DryRun `
            -ShowProgress:$ShowProgress `
            -Activity ("$Activity - $folderName")

        if ($res.Success) {
            $stats.foldersBackedUp += $folderName
        }
        else {
            $stats.warnings += "Robocopy exit $($res.ExitCode) for folder $folderName"
        }
    }

    foreach ($dotItem in $dotfilesToRun) {
        Test-WBCancelled
        $srcItem = Join-Path -Path $env:USERPROFILE -ChildPath $dotItem
        if (-not (Test-Path -LiteralPath $srcItem)) {
            continue
        }

        $destItem = Join-Path -Path $dotfilesDest -ChildPath $dotItem
        if (Test-Path -LiteralPath $srcItem -PathType Container) {
            $res = Invoke-SafeRobocopy -Source $srcItem -Destination $destItem `
                -Threads $Config.robocopyThreads `
                -Retries $Config.robocopyRetries `
                -WaitSeconds $Config.robocopyWaitSeconds `
                -ConflictPolicy 'Overwrite' `
                -DryRun:$DryRun `
                -ShowProgress:$ShowProgress `
                -Activity ("$Activity - $dotItem")
            if ($res.Success) {
                $stats.dotfilesBackedUp += $dotItem
            }
            else {
                $stats.warnings += "Robocopy exit $($res.ExitCode) for dotfolder $dotItem"
            }
        }
        else {
            if ($DryRun) {
                Write-WBLog "[DryRun] Would copy dotfile '$srcItem' -> '$destItem'" -Level DRYRUN
                $stats.dotfilesBackedUp += $dotItem
            }
            else {
                $parent = Split-Path -Path $destItem -Parent
                Ensure-WBDirectory -Path $parent
                Copy-Item -LiteralPath $srcItem -Destination $destItem -Force
                Write-WBLog "Copied dotfile: $dotItem" -Level OK
                $stats.dotfilesBackedUp += $dotItem
            }
        }
    }

    Write-WBLog '=== Finished User Data Backup ===' -Level OK
    return $stats
}

function Restore-UserData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [string[]]$SelectedFolders = $null,
        [string[]]$SelectedDotfiles = $null,

        [ValidateSet('Overwrite', 'SkipExisting', 'BackupBeforeOverwrite')]
        [string]$ConflictPolicy = 'BackupBeforeOverwrite',

        [string]$PreRestoreRoot = '',
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'UserData'
    )

    Write-WBLog '=== Starting User Data Restore ===' -Level INFO
    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'user-data'
    if (-not (Test-Path -LiteralPath $srcRoot)) {
        Write-WBLog "No user-data folder found in backup '$BackupDir', skipping." -Level WARN
        return
    }

    $foldersSrc = Join-Path -Path $srcRoot -ChildPath 'folders'
    if (Test-Path -LiteralPath $foldersSrc) {
        $dirs = Get-ChildItem -LiteralPath $foldersSrc -Directory -ErrorAction SilentlyContinue
        foreach ($dir in $dirs) {
            Test-WBCancelled
            if ($null -ne $SelectedFolders -and ($SelectedFolders -notcontains $dir.Name)) { continue }
            $targetPath = Resolve-KnownFolderPath -FolderName $dir.Name
            $preDir = if ($PreRestoreRoot) { Join-Path -Path $PreRestoreRoot -ChildPath "user-data\folders\$($dir.Name)" } else { '' }
            Invoke-SafeRobocopy -Source $dir.FullName -Destination $targetPath `
                -Threads $Config.robocopyThreads `
                -Retries $Config.robocopyRetries `
                -WaitSeconds $Config.robocopyWaitSeconds `
                -ConflictPolicy $ConflictPolicy `
                -PreRestoreBackupDir $preDir `
                -DryRun:$DryRun `
                -ShowProgress:$ShowProgress `
                -Activity ("$Activity - $($dir.Name)") | Out-Null
        }
    }

    $dotfilesSrc = Join-Path -Path $srcRoot -ChildPath 'dotfiles'
    if (Test-Path -LiteralPath $dotfilesSrc) {
        $rootLen = (Resolve-Path -LiteralPath $dotfilesSrc).Path.TrimEnd('\').Length
        $files = Get-ChildItem -LiteralPath $dotfilesSrc -File -Recurse -ErrorAction SilentlyContinue
        foreach ($file in $files) {
            Test-WBCancelled
            $relPath = $file.FullName.Substring($rootLen).TrimStart('\')

            if ($null -ne $SelectedDotfiles) {
                $matched = $false
                foreach ($sel in $SelectedDotfiles) {
                    if ($relPath.Equals($sel, [System.StringComparison]::OrdinalIgnoreCase) -or
                        $relPath.StartsWith("$sel\", [System.StringComparison]::OrdinalIgnoreCase)) {
                        $matched = $true
                        break
                    }
                }
                if (-not $matched) { continue }
            }

            $targetFile = Join-Path -Path $env:USERPROFILE -ChildPath $relPath
            $exists = Test-Path -LiteralPath $targetFile

            if ($exists -and $ConflictPolicy -eq 'SkipExisting') {
                Write-WBLog "Skipping existing dotfile: $relPath" -Level INFO
                continue
            }

            if ($exists -and $ConflictPolicy -eq 'BackupBeforeOverwrite' -and $PreRestoreRoot) {
                $backupFile = Join-Path -Path $PreRestoreRoot -ChildPath "user-data\dotfiles\$relPath"
                if ($DryRun) {
                    Write-WBLog "[DryRun] Would back up existing dotfile '$targetFile' -> '$backupFile'" -Level DRYRUN
                }
                else {
                    Ensure-WBDirectory -Path (Split-Path -Path $backupFile -Parent)
                    Copy-Item -LiteralPath $targetFile -Destination $backupFile -Force
                }
            }

            if ($DryRun) {
                Write-WBLog "[DryRun] Would restore dotfile '$relPath' -> '$targetFile'" -Level DRYRUN
            }
            else {
                Ensure-WBDirectory -Path (Split-Path -Path $targetFile -Parent)
                Copy-Item -LiteralPath $file.FullName -Destination $targetFile -Force
                Write-WBLog "Restored dotfile: $relPath" -Level OK
            }
        }
    }

    Write-WBLog '=== Finished User Data Restore ===' -Level OK
}

function Get-AppDataScopePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Roaming', 'Local', 'LocalLow')]
        [string]$Scope
    )

    switch ($Scope) {
        'Roaming'  { return $env:APPDATA }
        'Local'    { return $env:LOCALAPPDATA }
        'LocalLow' { return (Join-Path -Path $env:USERPROFILE -ChildPath 'AppData\LocalLow') }
    }
}

function Get-AppDataEntries {
    [CmdletBinding()]
    param(
        [PSCustomObject]$Config = $null
    )

    if ($null -eq $Config) {
        $Config = Get-WinBackupDefaultConfig
    }

    $topExcludes = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($Config.appDataExcludeDirs) {
        foreach ($ex in $Config.appDataExcludeDirs) {
            if ([string]::IsNullOrWhiteSpace($ex)) { continue }
            $trimmed = $ex.Trim()
            if (-not $trimmed.Contains('\') -and -not $trimmed.Contains('*')) {
                [void]$topExcludes.Add($trimmed)
            }
        }
    }

    $entries = New-Object System.Collections.Generic.List[object]
    $scopes = if ($Config.appDataScopes) { @($Config.appDataScopes) } else { @('Roaming', 'Local', 'LocalLow') }
    foreach ($scope in $scopes) {
        $scopePath = Get-AppDataScopePath -Scope $scope
        if ([string]::IsNullOrWhiteSpace($scopePath) -or -not (Test-Path -LiteralPath $scopePath)) { continue }
        $dirs = @(Get-ChildItem -LiteralPath $scopePath -Directory -ErrorAction SilentlyContinue | Sort-Object -Property Name)
        foreach ($d in $dirs) {
            if ($topExcludes.Contains($d.Name)) { continue }
            $entries.Add([PSCustomObject]@{
                Scope = $scope
                Name  = $d.Name
                Key   = "$scope\$($d.Name)"
                Path  = $d.FullName
            })
        }
    }

    return $entries.ToArray()
}

function Expand-ScopeExclusions {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ScopeRoot,

        [string[]]$ExcludeDirs = @(),
        [string[]]$ExtraExcludeDirs = @(),
        [string]$ScopePrefix = ''
    )

    return (Resolve-ExcludeDirs -BaseRoot $ScopeRoot -ExcludeDirs $ExcludeDirs -ExtraExcludeDirs $ExtraExcludeDirs -ScopePrefix $ScopePrefix)
}

function Backup-AppData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [string[]]$SelectedScopes = $null,
        [string[]]$SelectedAppDataItems = $null,
        [string[]]$ExtraExcludeDirs = @(),
        [string[]]$ExtraExcludeFiles = @(),
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'AppData'
    )

    Write-WBLog '=== Starting AppData Backup ===' -Level INFO
    $destRoot = Join-Path -Path $BackupDir -ChildPath 'appdata'

    $stats = [ordered]@{
        scopesBackedUp = @()
        appsBackedUp   = @()
        warnings       = @()
    }

    $allExcludeFiles = @()
    if ($Config.appDataExcludeFiles) { $allExcludeFiles += @($Config.appDataExcludeFiles) }
    if ($ExtraExcludeFiles) { $allExcludeFiles += @($ExtraExcludeFiles) }

    if ($null -ne $SelectedAppDataItems) {
        $byScope = [ordered]@{}
        foreach ($item in $SelectedAppDataItems) {
            if ([string]::IsNullOrWhiteSpace($item)) { continue }
            $sepIdx = $item.IndexOf('\')
            if ($sepIdx -le 0) { continue }
            $sc = $item.Substring(0, $sepIdx)
            $appName = $item.Substring($sepIdx + 1)
            if (-not $byScope.Contains($sc)) {
                $byScope[$sc] = New-Object System.Collections.Generic.List[string]
            }
            $byScope[$sc].Add($appName)
        }

        foreach ($scope in $byScope.Keys) {
            Test-WBCancelled
            $srcScopePath = Get-AppDataScopePath -Scope $scope
            if (-not (Test-Path -LiteralPath $srcScopePath)) {
                Write-WBLog "AppData scope '$scope' not found at '$srcScopePath', skipping." -Level WARN
                continue
            }

            $scopeExcludes = Expand-ScopeExclusions -ScopeRoot $srcScopePath `
                -ExcludeDirs $Config.appDataExcludeDirs `
                -ExtraExcludeDirs $ExtraExcludeDirs `
                -ScopePrefix $scope

            $scopeHadSuccess = $false
            foreach ($appName in $byScope[$scope]) {
                Test-WBCancelled
                $appSrc = Join-Path -Path $srcScopePath -ChildPath $appName
                if (-not (Test-Path -LiteralPath $appSrc)) {
                    Write-WBLog "AppData folder '$scope\$appName' not found, skipping." -Level WARN
                    continue
                }

                $appSrcPrefix = $appSrc.TrimEnd('\') + '\'
                $appExcludes = New-Object System.Collections.Generic.List[string]
                foreach ($ex in $scopeExcludes) {
                    if ([System.IO.Path]::IsPathRooted($ex)) {
                        if ($ex.Equals($appSrc.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase) -or
                            $ex.StartsWith($appSrcPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                            $appExcludes.Add($ex)
                        }
                    }
                    else {
                        $appExcludes.Add($ex)
                    }
                }

                $targetDir = Join-Path -Path (Join-Path -Path $destRoot -ChildPath $scope) -ChildPath $appName
                $res = Invoke-SafeRobocopy -Source $appSrc -Destination $targetDir `
                    -ExcludeDirs $appExcludes.ToArray() `
                    -ExcludeFiles $allExcludeFiles `
                    -Threads $Config.robocopyThreads `
                    -Retries $Config.robocopyRetries `
                    -WaitSeconds $Config.robocopyWaitSeconds `
                    -ConflictPolicy 'Overwrite' `
                    -DryRun:$DryRun `
                    -ShowProgress:$ShowProgress `
                    -Activity ("$Activity - $scope\$appName")

                if ($res.Success) {
                    $stats.appsBackedUp += "$scope\$appName"
                    $scopeHadSuccess = $true
                }
                else {
                    $stats.warnings += "Robocopy exit $($res.ExitCode) for AppData\$scope\$appName (locked files are common in AppData)"
                }
            }

            if ($scopeHadSuccess) {
                $stats.scopesBackedUp += $scope
            }
        }

        Write-WBLog '=== Finished AppData Backup ===' -Level OK
        return $stats
    }

    $scopesToRun = if ($null -ne $SelectedScopes) { @($SelectedScopes) } else { @($Config.appDataScopes) }

    foreach ($scope in $scopesToRun) {
        Test-WBCancelled
        $srcPath = Get-AppDataScopePath -Scope $scope
        if (-not (Test-Path -LiteralPath $srcPath)) {
            Write-WBLog "AppData scope '$scope' not found at '$srcPath', skipping." -Level WARN
            continue
        }

        $targetDir = Join-Path -Path $destRoot -ChildPath $scope
        $excludeDirs = Expand-ScopeExclusions -ScopeRoot $srcPath `
            -ExcludeDirs $Config.appDataExcludeDirs `
            -ExtraExcludeDirs $ExtraExcludeDirs `
            -ScopePrefix $scope

        $res = Invoke-SafeRobocopy -Source $srcPath -Destination $targetDir `
            -ExcludeDirs $excludeDirs `
            -ExcludeFiles $allExcludeFiles `
            -Threads $Config.robocopyThreads `
            -Retries $Config.robocopyRetries `
            -WaitSeconds $Config.robocopyWaitSeconds `
            -ConflictPolicy 'Overwrite' `
            -DryRun:$DryRun `
            -ShowProgress:$ShowProgress `
            -Activity ("$Activity - $scope")

        if ($res.Success) {
            $stats.scopesBackedUp += $scope
        }
        else {
            $stats.warnings += "Robocopy exit $($res.ExitCode) for AppData\$scope (locked files are common in AppData)"
        }
    }

    Write-WBLog '=== Finished AppData Backup ===' -Level OK
    return $stats
}

function Restore-AppData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [string[]]$SelectedScopes = $null,
        [string[]]$SelectedAppDataItems = $null,

        [ValidateSet('Overwrite', 'SkipExisting', 'BackupBeforeOverwrite')]
        [string]$ConflictPolicy = 'BackupBeforeOverwrite',

        [string]$PreRestoreRoot = '',
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'AppData'
    )

    Write-WBLog '=== Starting AppData Restore ===' -Level INFO
    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'appdata'
    if (-not (Test-Path -LiteralPath $srcRoot)) {
        Write-WBLog "No appdata folder found in backup '$BackupDir', skipping." -Level WARN
        return
    }

    if ($null -ne $SelectedAppDataItems) {
        foreach ($item in $SelectedAppDataItems) {
            Test-WBCancelled
            if ([string]::IsNullOrWhiteSpace($item)) { continue }
            $sepIdx = $item.IndexOf('\')
            if ($sepIdx -le 0) { continue }
            $scope = $item.Substring(0, $sepIdx)
            $appName = $item.Substring($sepIdx + 1)

            $srcApp = Join-Path -Path (Join-Path -Path $srcRoot -ChildPath $scope) -ChildPath $appName
            if (-not (Test-Path -LiteralPath $srcApp)) { continue }

            $targetScope = Get-AppDataScopePath -Scope $scope
            $targetApp = Join-Path -Path $targetScope -ChildPath $appName
            $preDir = if ($PreRestoreRoot) { Join-Path -Path $PreRestoreRoot -ChildPath "appdata\$scope\$appName" } else { '' }

            Invoke-SafeRobocopy -Source $srcApp -Destination $targetApp `
                -Threads $Config.robocopyThreads `
                -Retries $Config.robocopyRetries `
                -WaitSeconds $Config.robocopyWaitSeconds `
                -ConflictPolicy $ConflictPolicy `
                -PreRestoreBackupDir $preDir `
                -DryRun:$DryRun `
                -ShowProgress:$ShowProgress `
                -Activity ("$Activity - $scope\$appName") | Out-Null
        }

        Write-WBLog '=== Finished AppData Restore ===' -Level OK
        return
    }

    $scopesToRun = if ($null -ne $SelectedScopes) { @($SelectedScopes) } else { @('Roaming', 'Local', 'LocalLow') }

    foreach ($scope in $scopesToRun) {
        Test-WBCancelled
        $srcScope = Join-Path -Path $srcRoot -ChildPath $scope
        if (-not (Test-Path -LiteralPath $srcScope)) { continue }

        $targetScope = Get-AppDataScopePath -Scope $scope
        $preDir = if ($PreRestoreRoot) { Join-Path -Path $PreRestoreRoot -ChildPath "appdata\$scope" } else { '' }

        Invoke-SafeRobocopy -Source $srcScope -Destination $targetScope `
            -Threads $Config.robocopyThreads `
            -Retries $Config.robocopyRetries `
            -WaitSeconds $Config.robocopyWaitSeconds `
            -ConflictPolicy $ConflictPolicy `
            -PreRestoreBackupDir $preDir `
            -DryRun:$DryRun `
            -ShowProgress:$ShowProgress `
            -Activity ("$Activity - $scope") | Out-Null
    }

    Write-WBLog '=== Finished AppData Restore ===' -Level OK
}

function Get-InstalledBrowserDefinitions {
    [CmdletBinding()]
    param()

    return @(
        [PSCustomObject]@{ Name = 'Chrome';    Engine = 'Chromium'; Process = 'chrome';    Path = (Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data') }
        [PSCustomObject]@{ Name = 'Edge';      Engine = 'Chromium'; Process = 'msedge';    Path = (Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data') }
        [PSCustomObject]@{ Name = 'Brave';     Engine = 'Chromium'; Process = 'brave';     Path = (Join-Path $env:LOCALAPPDATA 'BraveSoftware\Brave-Browser\User Data') }
        [PSCustomObject]@{ Name = 'Vivaldi';   Engine = 'Chromium'; Process = 'vivaldi';   Path = (Join-Path $env:LOCALAPPDATA 'Vivaldi\User Data') }
        [PSCustomObject]@{ Name = 'Opera';     Engine = 'Chromium'; Process = 'opera';     Path = (Join-Path $env:APPDATA 'Opera Software\Opera Stable') }
        [PSCustomObject]@{ Name = 'OperaGX';   Engine = 'Chromium'; Process = 'opera';     Path = (Join-Path $env:APPDATA 'Opera Software\Opera GX Stable') }
        [PSCustomObject]@{ Name = 'Firefox';   Engine = 'Gecko';    Process = 'firefox';   Path = (Join-Path $env:APPDATA 'Mozilla\Firefox') }
        [PSCustomObject]@{ Name = 'LibreWolf'; Engine = 'Gecko';    Process = 'librewolf'; Path = (Join-Path $env:APPDATA 'LibreWolf') }
        [PSCustomObject]@{ Name = 'Zen';       Engine = 'Gecko';    Process = 'zen';       Path = (Join-Path $env:APPDATA 'zen') }
    )
}

function Get-RunningBrowserProcesses {
    [CmdletBinding()]
    param(
        [string[]]$BrowserNames = $null
    )

    $defs = Get-InstalledBrowserDefinitions
    if ($null -ne $BrowserNames) {
        $defs = @($defs | Where-Object { $BrowserNames -contains $_.Name })
    }
    $running = @()
    foreach ($d in $defs) {
        if (Get-Process -Name $d.Process -ErrorAction SilentlyContinue) {
            if ($running -notcontains $d.Process) {
                $running += $d.Process
            }
        }
    }
    return $running
}

function Backup-BrowserData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [string[]]$SelectedBrowsers = $null,
        [switch]$CloseRunningBrowsers,
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'BrowserData'
    )

    Write-WBLog '=== Starting Browser Data Backup ===' -Level INFO
    $destRoot = Join-Path -Path $BackupDir -ChildPath 'browsers'
    $allDefs = Get-InstalledBrowserDefinitions
    $detected = @($allDefs | Where-Object { Test-Path -LiteralPath $_.Path })
    if ($null -ne $SelectedBrowsers) {
        $detected = @($detected | Where-Object { $SelectedBrowsers -contains $_.Name })
    }

    $stats = [ordered]@{
        browsersBackedUp = @()
        chromiumDetected = $false
        warnings         = @()
    }

    if ($detected.Count -eq 0) {
        Write-WBLog 'No selected browser profile directories were detected.' -Level WARN
        return $stats
    }

    Write-WBLog "Selected browsers: $(($detected | Select-Object -ExpandProperty Name) -join ', ')" -Level INFO

    if ($CloseRunningBrowsers -and -not $DryRun) {
        $runningProcs = Get-RunningBrowserProcesses -BrowserNames @($detected | Select-Object -ExpandProperty Name)
        if ($runningProcs.Count -gt 0) {
            foreach ($pName in $runningProcs) {
                Write-WBLog "Closing browser process: $pName" -Level INFO
                Get-Process -Name $pName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
            }
            Start-Sleep -Seconds 2
        }
    }

    foreach ($browser in $detected) {
        Test-WBCancelled
        $targetDir = Join-Path -Path $destRoot -ChildPath $browser.Name
        if ($browser.Engine -eq 'Chromium') {
            $stats.chromiumDetected = $true
        }

        $res = Invoke-SafeRobocopy -Source $browser.Path -Destination $targetDir `
            -ExcludeDirs $Config.browserCacheExcludeDirs `
            -ExcludeFiles $Config.browserCacheExcludeFiles `
            -Threads $Config.robocopyThreads `
            -Retries $Config.robocopyRetries `
            -WaitSeconds $Config.robocopyWaitSeconds `
            -ConflictPolicy 'Overwrite' `
            -DryRun:$DryRun `
            -ShowProgress:$ShowProgress `
            -Activity ("$Activity - $($browser.Name)")

        if ($res.Success) {
            $stats.browsersBackedUp += $browser.Name
        }
        else {
            $stats.warnings += "Robocopy exit $($res.ExitCode) for browser $($browser.Name)"
        }
    }

    if ($stats.chromiumDetected) {
        Write-WBLog 'NOTE (Chromium Browsers): Saved passwords & cookies are DPAPI-encrypted to this Windows user/PC. For a clean OS reinstall or new PC, also enable browser Sync or export passwords to CSV before wiping.' -Level WARN
    }

    Write-WBLog '=== Finished Browser Data Backup ===' -Level OK
    return $stats
}

function Restore-BrowserData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Parameter(Mandatory = $true)]
        [PSCustomObject]$Config,

        [PSCustomObject]$Manifest = $null,
        [string[]]$SelectedBrowsers = $null,
        [switch]$CloseRunningBrowsers,

        [ValidateSet('Overwrite', 'SkipExisting', 'BackupBeforeOverwrite')]
        [string]$ConflictPolicy = 'BackupBeforeOverwrite',

        [string]$PreRestoreRoot = '',
        [switch]$DryRun,
        [switch]$ShowProgress,
        [string]$Activity = 'BrowserData'
    )

    Write-WBLog '=== Starting Browser Data Restore ===' -Level INFO
    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'browsers'
    if (-not (Test-Path -LiteralPath $srcRoot)) {
        Write-WBLog "No browsers folder found in backup '$BackupDir', skipping." -Level WARN
        return
    }

    $allDefs = Get-InstalledBrowserDefinitions
    $defMap = @{}
    foreach ($d in $allDefs) { $defMap[$d.Name] = $d }

    $backedUpDirs = Get-ChildItem -LiteralPath $srcRoot -Directory -ErrorAction SilentlyContinue
    $toRestore = @()
    foreach ($dir in $backedUpDirs) {
        if ($null -ne $SelectedBrowsers -and ($SelectedBrowsers -notcontains $dir.Name)) { continue }
        if ($defMap.ContainsKey($dir.Name)) {
            $toRestore += $defMap[$dir.Name]
        }
    }

    if ($toRestore.Count -eq 0) {
        Write-WBLog 'No recognized/selected browser folders to restore.' -Level WARN
        return
    }

    if ($Manifest -and $Manifest.source) {
        $ctx = Get-CurrentUserContext
        $isDifferentMachine = ($Manifest.source.UserSID -ne $ctx.UserSID) -or ($Manifest.source.ComputerName -ne $ctx.ComputerName)
        $hasChromium = @($toRestore | Where-Object { $_.Engine -eq 'Chromium' }).Count -gt 0
        if ($isDifferentMachine -and $hasChromium) {
            Write-WBLog 'CROSS-PC / NEW OS DETECTED: Bookmarks, history, extensions, and settings will restore for Chromium browsers, but Windows DPAPI prevents decrypting saved passwords/cookies from a different OS install. Import your password CSV or sign into browser Sync after restore.' -Level WARN
        }
    }

    if ($CloseRunningBrowsers -and -not $DryRun) {
        $runningProcs = Get-RunningBrowserProcesses -BrowserNames @($toRestore | Select-Object -ExpandProperty Name)
        if ($runningProcs.Count -gt 0) {
            foreach ($pName in $runningProcs) {
                Write-WBLog "Closing browser process: $pName" -Level INFO
                Get-Process -Name $pName -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
            }
            Start-Sleep -Seconds 2
        }
    }

    foreach ($browser in $toRestore) {
        Test-WBCancelled
        $srcDir = Join-Path -Path $srcRoot -ChildPath $browser.Name
        $preDir = if ($PreRestoreRoot) { Join-Path -Path $PreRestoreRoot -ChildPath "browsers\$($browser.Name)" } else { '' }

        Invoke-SafeRobocopy -Source $srcDir -Destination $browser.Path `
            -Threads $Config.robocopyThreads `
            -Retries $Config.robocopyRetries `
            -WaitSeconds $Config.robocopyWaitSeconds `
            -ConflictPolicy $ConflictPolicy `
            -PreRestoreBackupDir $preDir `
            -DryRun:$DryRun `
            -ShowProgress:$ShowProgress `
            -Activity ("$Activity - $($browser.Name)") | Out-Null
    }

    Write-WBLog '=== Finished Browser Data Restore ===' -Level OK
}

function Initialize-CredManagerType {
    [CmdletBinding()]
    param()
    if (-not ([System.Management.Automation.PSTypeName]'WinBackupNative.CredManager').Type) {
        $credManagerSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace WinBackupNative
{
    public class GenericCredentialItem
    {
        public string TargetName { get; set; }
        public string UserName { get; set; }
        public string Comment { get; set; }
        public uint Persist { get; set; }
        public string BlobBase64 { get; set; }
    }

    public static class CredManager
    {
        private const uint CRED_TYPE_GENERIC = 1;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct CREDENTIAL
        {
            public uint Flags;
            public uint Type;
            public string TargetName;
            public string Comment;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
            public uint CredentialBlobSize;
            public IntPtr CredentialBlob;
            public uint Persist;
            public uint AttributeCount;
            public IntPtr Attributes;
            public string TargetAlias;
            public string UserName;
        }

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool CredEnumerateW(string filter, uint flag, out uint count, out IntPtr pCredentials);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool CredWriteW([In] ref CREDENTIAL userCredential, [In] uint flags);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool CredReadW(string target, uint type, uint reservedFlag, out IntPtr credentialPtr);

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern void CredFree([In] IntPtr cred);

        public static List<GenericCredentialItem> EnumerateGenericCredentials()
        {
            var results = new List<GenericCredentialItem>();
            uint count = 0;
            IntPtr pCredentials = IntPtr.Zero;

            if (!CredEnumerateW(null, 0, out count, out pCredentials))
            {
                int err = Marshal.GetLastWin32Error();
                if (err == 1168) return results;
                throw new System.ComponentModel.Win32Exception(err, "CredEnumerateW failed.");
            }

            try
            {
                int ptrSize = IntPtr.Size;
                for (int i = 0; i < count; i++)
                {
                    IntPtr credPtr = Marshal.ReadIntPtr(pCredentials, i * ptrSize);
                    CREDENTIAL cred = (CREDENTIAL)Marshal.PtrToStructure(credPtr, typeof(CREDENTIAL));

                    if (cred.Type != CRED_TYPE_GENERIC)
                    {
                        continue;
                    }

                    string blobB64 = "";
                    if (cred.CredentialBlob != IntPtr.Zero && cred.CredentialBlobSize > 0)
                    {
                        byte[] blobBytes = new byte[cred.CredentialBlobSize];
                        Marshal.Copy(cred.CredentialBlob, blobBytes, 0, (int)cred.CredentialBlobSize);
                        blobB64 = Convert.ToBase64String(blobBytes);
                    }

                    results.Add(new GenericCredentialItem
                    {
                        TargetName = cred.TargetName ?? "",
                        UserName = cred.UserName ?? "",
                        Comment = cred.Comment ?? "",
                        Persist = cred.Persist,
                        BlobBase64 = blobB64
                    });
                }
            }
            finally
            {
                if (pCredentials != IntPtr.Zero)
                {
                    CredFree(pCredentials);
                }
            }

            return results;
        }

        public static bool CredentialExists(string targetName)
        {
            IntPtr pCred = IntPtr.Zero;
            if (CredReadW(targetName, CRED_TYPE_GENERIC, 0, out pCred))
            {
                if (pCred != IntPtr.Zero) CredFree(pCred);
                return true;
            }
            return false;
        }

        public static void WriteGenericCredential(string targetName, string userName, string comment, uint persist, string blobBase64)
        {
            byte[] blobBytes = string.IsNullOrEmpty(blobBase64) ? new byte[0] : Convert.FromBase64String(blobBase64);
            IntPtr blobPtr = IntPtr.Zero;

            try
            {
                if (blobBytes.Length > 0)
                {
                    blobPtr = Marshal.AllocCoTaskMem(blobBytes.Length);
                    Marshal.Copy(blobBytes, 0, blobPtr, blobBytes.Length);
                }

                CREDENTIAL cred = new CREDENTIAL
                {
                    Flags = 0,
                    Type = CRED_TYPE_GENERIC,
                    TargetName = targetName,
                    Comment = string.IsNullOrEmpty(comment) ? null : comment,
                    CredentialBlobSize = (uint)blobBytes.Length,
                    CredentialBlob = blobPtr,
                    Persist = persist == 0 ? 2u : persist,
                    AttributeCount = 0,
                    Attributes = IntPtr.Zero,
                    TargetAlias = null,
                    UserName = string.IsNullOrEmpty(userName) ? null : userName
                };

                if (!CredWriteW(ref cred, 0))
                {
                    int err = Marshal.GetLastWin32Error();
                    throw new System.ComponentModel.Win32Exception(err, "CredWriteW failed for target: " + targetName);
                }
            }
            finally
            {
                if (blobPtr != IntPtr.Zero)
                {
                    Marshal.FreeCoTaskMem(blobPtr);
                }
            }
        }
    }
}
'@
        Add-Type -TypeDefinition $credManagerSource -Language CSharp
    }
}

function Backup-WindowsCredentials {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Security.SecureString]$EncryptionPassword = $null,
        [switch]$DryRun
    )

    Write-WBLog '=== Starting Windows Credentials Backup ===' -Level INFO
    Initialize-CredManagerType

    $destRoot = Join-Path -Path $BackupDir -ChildPath 'credentials'
    $stats = [ordered]@{
        genericCount = 0
        encrypted    = ($null -ne $EncryptionPassword)
        warnings     = @()
    }

    try {
        $items = [WinBackupNative.CredManager]::EnumerateGenericCredentials()
        $stats.genericCount = $items.Count
        Write-WBLog "Found $($items.Count) Generic Windows Credential(s)." -Level INFO

        if ($DryRun) {
            Write-WBLog "[DryRun] Would export $($items.Count) Generic Credential(s) and cmdkey/vaultcmd inventory to '$destRoot'." -Level DRYRUN
            return $stats
        }

        Ensure-WBDirectory -Path $destRoot

        $payloadObj = [ordered]@{
            exportedAt  = (Get-Date -Format 'o')
            sourceUser  = $env:USERNAME
            sourceHost  = $env:COMPUTERNAME
            credentials = @($items | ForEach-Object {
                [ordered]@{
                    TargetName = $_.TargetName
                    UserName   = $_.UserName
                    Comment    = $_.Comment
                    Persist    = $_.Persist
                    BlobBase64 = $_.BlobBase64
                }
            })
        }
        $jsonPayload = $payloadObj | ConvertTo-Json -Depth 6

        if ($EncryptionPassword) {
            $encPath = Join-Path -Path $destRoot -ChildPath 'generic-credentials.enc'
            Protect-StringToFile -PlainText $jsonPayload -OutputPath $encPath -Password $EncryptionPassword
            Write-WBLog "Saved encrypted Generic Credentials: $encPath" -Level OK
        }
        else {
            $plainPath = Join-Path -Path $destRoot -ChildPath 'generic-credentials.json'
            Set-Content -LiteralPath $plainPath -Value $jsonPayload -Encoding UTF8
            Write-WBLog "Saved UNENCRYPTED Generic Credentials (keep this backup secure!): $plainPath" -Level WARN
        }

        $invLines = New-Object System.Collections.Generic.List[string]
        $invLines.Add("=== Windows Credentials Inventory ($(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) ===")
        $invLines.Add('')
        $invLines.Add('--- cmdkey /list ---')
        try {
            $cmdkeyOut = & cmdkey.exe /list 2>&1
            foreach ($line in $cmdkeyOut) { $invLines.Add([string]$line) }
        }
        catch {
            $invLines.Add("cmdkey failed: $($_.Exception.Message)")
        }

        $invLines.Add('')
        $invLines.Add('--- vaultcmd /listcreds:"Windows Credentials" ---')
        try {
            $vaultWin = & vaultcmd.exe /listcreds:"Windows Credentials" 2>&1
            foreach ($line in $vaultWin) { $invLines.Add([string]$line) }
        }
        catch {
            $invLines.Add("vaultcmd (Windows Credentials) failed: $($_.Exception.Message)")
        }

        $invLines.Add('')
        $invLines.Add('--- vaultcmd /listcreds:"Web Credentials" ---')
        try {
            $vaultWeb = & vaultcmd.exe /listcreds:"Web Credentials" 2>&1
            foreach ($line in $vaultWeb) { $invLines.Add([string]$line) }
        }
        catch {
            $invLines.Add("vaultcmd (Web Credentials) failed: $($_.Exception.Message)")
        }

        $invPath = Join-Path -Path $destRoot -ChildPath 'inventory.txt'
        Set-Content -LiteralPath $invPath -Value $invLines -Encoding UTF8
        Write-WBLog "Saved credential inventory: $invPath" -Level OK
    }
    catch {
        Write-WBLog "Windows Credentials backup failed: $($_.Exception.Message)" -Level ERROR
        $stats.warnings += $_.Exception.Message
    }

    Write-WBLog '=== Finished Windows Credentials Backup ===' -Level OK
    return $stats
}

function Restore-WindowsCredentials {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Security.SecureString]$EncryptionPassword = $null,

        [ValidateSet('Overwrite', 'SkipExisting', 'BackupBeforeOverwrite')]
        [string]$ConflictPolicy = 'BackupBeforeOverwrite',

        [switch]$DryRun
    )

    Write-WBLog '=== Starting Windows Credentials Restore ===' -Level INFO
    Initialize-CredManagerType

    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'credentials'
    $encPath = Join-Path -Path $srcRoot -ChildPath 'generic-credentials.enc'
    $plainPath = Join-Path -Path $srcRoot -ChildPath 'generic-credentials.json'

    $jsonText = $null
    if (Test-Path -LiteralPath $encPath) {
        if (-not $EncryptionPassword) {
            throw 'Encryption password is required to restore encrypted Windows Credentials.'
        }
        $jsonText = Unprotect-StringFromFile -InputPath $encPath -Password $EncryptionPassword
    }
    elseif (Test-Path -LiteralPath $plainPath) {
        $jsonText = Get-Content -LiteralPath $plainPath -Raw -Encoding UTF8
    }
    else {
        Write-WBLog "No backed-up credentials file found in '$srcRoot', skipping." -Level WARN
        return
    }

    $data = $jsonText | ConvertFrom-Json
    $creds = @($data.credentials)
    Write-WBLog "Loaded $($creds.Count) Generic Credential(s) from backup." -Level INFO

    $restored = 0
    $skipped = 0
    foreach ($cred in $creds) {
        Test-WBCancelled
        if ([string]::IsNullOrWhiteSpace($cred.TargetName)) { continue }

        $exists = [WinBackupNative.CredManager]::CredentialExists($cred.TargetName)
        if ($exists -and $ConflictPolicy -eq 'SkipExisting') {
            Write-WBLog "Skipping existing credential: $($cred.TargetName)" -Level INFO
            $skipped++
            continue
        }

        if ($DryRun) {
            $action = if ($exists) { 'overwrite' } else { 'create' }
            Write-WBLog "[DryRun] Would $action credential: $($cred.TargetName) (User: $($cred.UserName))" -Level DRYRUN
            $restored++
            continue
        }

        try {
            [WinBackupNative.CredManager]::WriteGenericCredential(
                [string]$cred.TargetName,
                [string]$cred.UserName,
                [string]$cred.Comment,
                [uint32]$cred.Persist,
                [string]$cred.BlobBase64
            )
            $restored++
        }
        catch {
            Write-WBLog "Failed to restore credential '$($cred.TargetName)': $($_.Exception.Message)" -Level WARN
        }
    }

    Write-WBLog "Credentials restore complete: $restored restored, $skipped skipped." -Level OK
    Write-WBLog 'Note: Windows Vault / Web Credentials cannot be imported automatically; see credentials\inventory.txt for reference.' -Level INFO
    Write-WBLog '=== Finished Windows Credentials Restore ===' -Level OK
}

function Test-WlanServiceAvailable {
    [CmdletBinding()]
    param()
    $svc = Get-Service -Name 'WlanSvc' -ErrorAction SilentlyContinue
    return ($null -ne $svc -and $svc.Status -eq 'Running')
}

function Backup-WifiProfiles {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Security.SecureString]$EncryptionPassword = $null,
        [switch]$DryRun
    )

    Write-WBLog '=== Starting Wi-Fi Profiles Backup ===' -Level INFO
    $stats = [ordered]@{
        profileCount = 0
        encrypted    = ($null -ne $EncryptionPassword)
        warnings     = @()
    }

    if (-not (Test-WlanServiceAvailable)) {
        Write-WBLog 'WLAN AutoConfig service (WlanSvc) is not running or no Wi-Fi adapter is present. Skipping Wi-Fi backup.' -Level WARN
        $stats.warnings += 'WlanSvc not running'
        return $stats
    }

    $destRoot = Join-Path -Path $BackupDir -ChildPath 'wifi'
    if ($DryRun) {
        $listOut = & netsh.exe wlan show profiles 2>&1
        $count = @($listOut | Select-String -Pattern 'All User Profile\s*:').Count
        $stats.profileCount = $count
        Write-WBLog "[DryRun] Would export $count Wi-Fi profile(s) to '$destRoot' (Encrypted: $($stats.encrypted))." -Level DRYRUN
        return $stats
    }

    $tempDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("WinBackup_Wifi_" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    try {
        $null = & netsh.exe wlan export profile folder="$tempDir" key=clear 2>&1
        $xmlFiles = @(Get-ChildItem -LiteralPath $tempDir -Filter '*.xml' -File -ErrorAction SilentlyContinue)
        $stats.profileCount = $xmlFiles.Count

        if ($xmlFiles.Count -eq 0) {
            Write-WBLog 'No saved Wi-Fi profiles found to export.' -Level INFO
            return $stats
        }

        Ensure-WBDirectory -Path $destRoot

        if ($EncryptionPassword) {
            $bundle = [ordered]@{
                exportedAt = (Get-Date -Format 'o')
                profiles   = @()
            }
            foreach ($file in $xmlFiles) {
                $bundle.profiles += [ordered]@{
                    fileName = $file.Name
                    xml      = (Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8)
                }
            }
            $json = $bundle | ConvertTo-Json -Depth 5
            $encPath = Join-Path -Path $destRoot -ChildPath 'profiles.enc'
            Protect-StringToFile -PlainText $json -OutputPath $encPath -Password $EncryptionPassword
            Write-WBLog "Exported and encrypted $($xmlFiles.Count) Wi-Fi profile(s) to '$encPath'." -Level OK
        }
        else {
            foreach ($file in $xmlFiles) {
                Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $destRoot $file.Name) -Force
            }
            Write-WBLog "Exported $($xmlFiles.Count) UNENCRYPTED Wi-Fi profile(s) (with plaintext keys!) to '$destRoot'." -Level WARN
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempDir) {
            Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    Write-WBLog '=== Finished Wi-Fi Profiles Backup ===' -Level OK
    return $stats
}

function Restore-WifiProfiles {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Security.SecureString]$EncryptionPassword = $null,
        [switch]$DryRun
    )

    Write-WBLog '=== Starting Wi-Fi Profiles Restore ===' -Level INFO

    if (-not (Test-WlanServiceAvailable)) {
        Write-WBLog 'WLAN AutoConfig service (WlanSvc) is not running on this machine. Skipping Wi-Fi restore.' -Level WARN
        return
    }

    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'wifi'
    $encPath = Join-Path -Path $srcRoot -ChildPath 'profiles.enc'
    $tempDir = $null

    try {
        $xmlPaths = New-Object System.Collections.Generic.List[string]

        if (Test-Path -LiteralPath $encPath) {
            if (-not $EncryptionPassword) {
                throw 'Encryption password is required to restore encrypted Wi-Fi profiles.'
            }
            $json = Unprotect-StringFromFile -InputPath $encPath -Password $EncryptionPassword
            $bundle = $json | ConvertFrom-Json
            $profiles = @($bundle.profiles)

            if ($DryRun) {
                Write-WBLog "[DryRun] Would restore $($profiles.Count) encrypted Wi-Fi profile(s)." -Level DRYRUN
                foreach ($p in $profiles) {
                    Write-WBLog "[DryRun]   - $($p.fileName)" -Level DRYRUN
                }
                return
            }

            $tempDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("WinBackup_WifiRestore_" + [Guid]::NewGuid().ToString('N'))
            New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

            foreach ($p in $profiles) {
                $outFile = Join-Path -Path $tempDir -ChildPath $p.fileName
                Set-Content -LiteralPath $outFile -Value $p.xml -Encoding UTF8
                $xmlPaths.Add($outFile)
            }
        }
        elseif (Test-Path -LiteralPath $srcRoot) {
            $rawXmls = @(Get-ChildItem -LiteralPath $srcRoot -Filter '*.xml' -File -ErrorAction SilentlyContinue)
            foreach ($f in $rawXmls) { $xmlPaths.Add($f.FullName) }
        }
        else {
            Write-WBLog "No wifi folder found in backup '$BackupDir', skipping." -Level WARN
            return
        }

        if ($xmlPaths.Count -eq 0) {
            Write-WBLog 'No Wi-Fi profile XML files found to restore.' -Level WARN
            return
        }

        $restored = 0
        foreach ($xmlPath in $xmlPaths) {
            Test-WBCancelled
            $name = Split-Path -Path $xmlPath -Leaf
            if ($DryRun) {
                Write-WBLog "[DryRun] Would import Wi-Fi profile: $name" -Level DRYRUN
                $restored++
                continue
            }

            $out = & netsh.exe wlan add profile filename="$xmlPath" user=all 2>&1
            if ($LASTEXITCODE -eq 0) {
                Write-WBLog "Imported Wi-Fi profile: $name" -Level OK
                $restored++
            }
            else {
                Write-WBLog "Failed to import Wi-Fi profile '$name': $($out -join ' ')" -Level WARN
            }
        }

        Write-WBLog "Wi-Fi restore complete: $restored profile(s) processed." -Level OK
    }
    finally {
        if ($tempDir -and (Test-Path -LiteralPath $tempDir)) {
            Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    Write-WBLog '=== Finished Wi-Fi Profiles Restore ===' -Level OK
}

function Test-IsSteamGameEntry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [PSObject]$RegistryItem
    )

    if ($RegistryItem.PSChildName -like 'Steam App *') {
        return $true
    }

    $uninstallStr = if ($RegistryItem.UninstallString) { [string]$RegistryItem.UninstallString } else { '' }
    if ($uninstallStr -match '(?i)steam://uninstall/') {
        return $true
    }

    $installLoc = if ($RegistryItem.InstallLocation) { [string]$RegistryItem.InstallLocation } else { '' }
    if ($installLoc -match '(?i)\\steamapps\\') {
        return $true
    }

    return $false
}

function Get-Win32InstalledApps {
    [CmdletBinding()]
    param(
        [switch]$ExcludeSteamGames
    )

    $regPaths = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )

    $apps = @()
    $excludedSteamCount = 0
    foreach ($path in $regPaths) {
        $items = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
        foreach ($item in $items) {
            if ([string]::IsNullOrWhiteSpace($item.DisplayName)) { continue }
            if ($item.SystemComponent -eq 1) { continue }
            if ($ExcludeSteamGames -and (Test-IsSteamGameEntry -RegistryItem $item)) {
                $excludedSteamCount++
                continue
            }

            $apps += [PSCustomObject]@{
                Name            = $item.DisplayName.Trim()
                Version         = if ($item.DisplayVersion) { $item.DisplayVersion.Trim() } else { '' }
                Publisher       = if ($item.Publisher) { $item.Publisher.Trim() } else { '' }
                InstallDate     = if ($item.InstallDate) { $item.InstallDate } else { '' }
                InstallLocation = if ($item.InstallLocation) { $item.InstallLocation } else { '' }
                Scope           = if ($path -like 'HKCU:*') { 'User' } else { 'Machine' }
            }
        }
    }

    if ($ExcludeSteamGames -and $excludedSteamCount -gt 0) {
        Write-WBLog "Excluded $excludedSteamCount Steam game(s) from Win32 installed apps list." -Level INFO
    }

    return ($apps | Sort-Object -Property Name, Version -Unique)
}

function Backup-InstalledApps {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [PSCustomObject]$Config = $null,

        [switch]$DryRun
    )

    Write-WBLog '=== Starting Installed Apps Backup ===' -Level INFO
    $destRoot = Join-Path -Path $BackupDir -ChildPath 'apps'

    $excludeSteamGames = $false
    if ($Config -and $Config.PSObject.Properties['excludeSteamGames']) {
        $excludeSteamGames = [bool]$Config.excludeSteamGames
    }

    $stats = [ordered]@{
        wingetExported = $false
        win32Count     = 0
        storeCount     = 0
        scoopExported  = $false
        chocoExported  = $false
        warnings       = @()
    }

    if ($DryRun) {
        $win32 = @(Get-Win32InstalledApps -ExcludeSteamGames:$excludeSteamGames)
        $stats.win32Count = $win32.Count
        Write-WBLog "[DryRun] Would export winget JSON, $($win32.Count) Win32 apps, Store apps, and summary Markdown to '$destRoot'." -Level DRYRUN
        return $stats
    }

    Ensure-WBDirectory -Path $destRoot

    $wingetCmd = Get-Command -Name 'winget.exe' -ErrorAction SilentlyContinue
    if ($wingetCmd) {
        $wingetFile = Join-Path -Path $destRoot -ChildPath 'winget-apps.json'
        Write-WBLog 'Running winget export...' -Level INFO
        $null = & winget.exe export -o $wingetFile --include-versions --accept-source-agreements 2>&1
        if (Test-Path -LiteralPath $wingetFile) {
            $stats.wingetExported = $true
            Write-WBLog "Saved winget export: $wingetFile" -Level OK
        }
        else {
            Write-WBLog 'winget export did not produce a file.' -Level WARN
            $stats.warnings += 'winget export failed'
        }
    }
    else {
        Write-WBLog 'winget.exe not found; skipping winget export.' -Level WARN
        $stats.warnings += 'winget not installed'
    }

    $win32Apps = @(Get-Win32InstalledApps -ExcludeSteamGames:$excludeSteamGames)
    $stats.win32Count = $win32Apps.Count
    $win32Csv = Join-Path -Path $destRoot -ChildPath 'installed-apps-win32.csv'
    $win32Apps | Export-Csv -LiteralPath $win32Csv -NoTypeInformation -Encoding UTF8
    Write-WBLog "Saved $($win32Apps.Count) Win32 app(s) to $win32Csv" -Level OK

    $storeApps = @()
    try {
        $storeApps = @(Get-AppxPackage -ErrorAction Stop |
            Where-Object { -not $_.IsFramework -and $_.SignatureKind -ne 'System' } |
            Select-Object Name, Version, Publisher, PackageFamilyName |
            Sort-Object -Property Name)
        $stats.storeCount = $storeApps.Count
        $storeCsv = Join-Path -Path $destRoot -ChildPath 'installed-apps-store.csv'
        $storeApps | Export-Csv -LiteralPath $storeCsv -NoTypeInformation -Encoding UTF8
        Write-WBLog "Saved $($storeApps.Count) Store AppX package(s) to $storeCsv" -Level OK
    }
    catch {
        Write-WBLog "Could not enumerate AppX packages: $($_.Exception.Message)" -Level WARN
        $stats.warnings += 'Get-AppxPackage failed'
    }

    $scoopCmd = Get-Command -Name 'scoop' -ErrorAction SilentlyContinue
    if ($scoopCmd) {
        try {
            $scoopOut = & scoop export 2>&1
            $scoopFile = Join-Path -Path $destRoot -ChildPath 'scoop-apps.json'
            Set-Content -LiteralPath $scoopFile -Value ($scoopOut -join [Environment]::NewLine) -Encoding UTF8
            $stats.scoopExported = $true
            Write-WBLog "Saved Scoop export: $scoopFile" -Level OK
        }
        catch {
            $stats.warnings += 'scoop export failed'
        }
    }

    $chocoCmd = Get-Command -Name 'choco.exe' -ErrorAction SilentlyContinue
    if ($chocoCmd) {
        try {
            $chocoOut = & choco.exe list --local-only 2>&1
            $chocoFile = Join-Path -Path $destRoot -ChildPath 'choco-apps.txt'
            Set-Content -LiteralPath $chocoFile -Value ($chocoOut -join [Environment]::NewLine) -Encoding UTF8
            $stats.chocoExported = $true
            Write-WBLog "Saved Chocolatey list: $chocoFile" -Level OK
        }
        catch {
            $stats.warnings += 'choco export failed'
        }
    }

    $md = New-Object System.Collections.Generic.List[string]
    $md.Add("# Installed Apps Inventory ($($env:COMPUTERNAME))")
    $md.Add('')
    $md.Add("- **Exported**: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    $md.Add("- **Winget Export**: $(if ($stats.wingetExported) { 'Yes (`winget-apps.json`)' } else { 'No' })")
    $md.Add("- **Win32 Apps**: $($stats.win32Count)")
    $md.Add("- **Microsoft Store Apps**: $($stats.storeCount)")
    $md.Add("- **Scoop**: $(if ($stats.scoopExported) { 'Exported (`scoop-apps.json`)' } else { 'Not installed' })")
    $md.Add("- **Chocolatey**: $(if ($stats.chocoExported) { 'Exported (`choco-apps.txt`)' } else { 'Not installed' })")
    $md.Add('')
    $md.Add('## Win32 Installed Applications')
    $md.Add('')
    $md.Add('| Name | Version | Publisher | Scope |')
    $md.Add('| --- | --- | --- | --- |')
    foreach ($app in $win32Apps) {
        $n = ($app.Name -replace '\|', '\|')
        $v = ($app.Version -replace '\|', '\|')
        $p = ($app.Publisher -replace '\|', '\|')
        $md.Add("| $n | $v | $p | $($app.Scope) |")
    }

    $mdPath = Join-Path -Path $destRoot -ChildPath 'installed-apps-summary.md'
    Set-Content -LiteralPath $mdPath -Value $md -Encoding UTF8
    Write-WBLog "Saved human-readable app summary: $mdPath" -Level OK

    Write-WBLog '=== Finished Installed Apps Backup ===' -Level OK
    return $stats
}

function Restore-InstalledApps {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [switch]$DryRun
    )

    Write-WBLog '=== Starting Installed Apps Restore ===' -Level INFO
    $srcRoot = Join-Path -Path $BackupDir -ChildPath 'apps'
    if (-not (Test-Path -LiteralPath $srcRoot)) {
        Write-WBLog "No apps folder found in backup '$BackupDir', skipping." -Level WARN
        return
    }

    $summaryPath = Join-Path -Path $srcRoot -ChildPath 'installed-apps-summary.md'
    if (Test-Path -LiteralPath $summaryPath) {
        Write-WBLog "Full installed apps reference list: $summaryPath" -Level INFO
    }

    $wingetFile = Join-Path -Path $srcRoot -ChildPath 'winget-apps.json'
    if (-not (Test-Path -LiteralPath $wingetFile)) {
        Write-WBLog 'No winget-apps.json found in backup. Use the CSV/Markdown inventory to reinstall apps manually.' -Level WARN
        return
    }

    $wingetCmd = Get-Command -Name 'winget.exe' -ErrorAction SilentlyContinue
    if (-not $wingetCmd) {
        Write-WBLog 'winget.exe is not available on this system. Install App Installer or use installed-apps-summary.md.' -Level WARN
        return
    }

    if ($DryRun) {
        Write-WBLog "[DryRun] Would run: winget import -i `"$wingetFile`" --accept-package-agreements --accept-source-agreements --ignore-unavailable" -Level DRYRUN
        return
    }

    Write-WBLog 'Running winget import (this may take several minutes)...' -Level INFO
    & winget.exe import -i $wingetFile --accept-package-agreements --accept-source-agreements --ignore-unavailable 2>&1 | ForEach-Object {
        $line = [string]$_
        if (-not [string]::IsNullOrWhiteSpace($line)) {
            $res = Format-WingetLogLine -RawLine $line
            if (-not $res.Skip) {
                if ($script:WBSyncHash -and $script:WBSyncHash.LogQueue) {
                    $script:WBSyncHash.LogQueue.Enqueue($res.Text)
                }
            }
        }
    }
    if ($LASTEXITCODE -eq 0) {
        Write-WBLog 'winget import completed successfully.' -Level OK
    }
    else {
        Write-WBLog "winget import exited with code $LASTEXITCODE (some packages may already be installed or unavailable)." -Level WARN
    }

    Write-WBLog '=== Finished Installed Apps Restore ===' -Level OK
}

function Get-WingetPackagesFromBackup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WingetJsonPath
    )

    if (-not (Test-Path -LiteralPath $WingetJsonPath)) {
        return @()
    }

    $raw = Get-Content -LiteralPath $WingetJsonPath -Raw -Encoding UTF8
    $json = $raw | ConvertFrom-Json
    $results = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($src in @($json.Sources)) {
        $srcName = if ($src.SourceDetails -and $src.SourceDetails.Name) { [string]$src.SourceDetails.Name } else { 'winget' }
        foreach ($pkg in @($src.Packages)) {
            $id = [string]$pkg.PackageIdentifier
            if ([string]::IsNullOrWhiteSpace($id)) { continue }
            if (-not $seen.Add($id)) { continue }
            $ver = if ($pkg.PSObject.Properties['Version'] -and -not [string]::IsNullOrWhiteSpace($pkg.Version)) { [string]$pkg.Version } else { 'Latest' }
            $displayName = ($id -split '\.')[-1]
            $results.Add([PSCustomObject]@{
                Name    = $displayName
                Id      = $id
                Version = $ver
                Source  = $srcName
                Manager = 'Winget'
            })
        }
    }

    return $results.ToArray()
}

function Invoke-WinBackupVerify {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackupDir,

        [Security.SecureString]$EncryptionPassword = $null
    )

    Write-WBLog "Verifying backup: $BackupDir" -Level INFO
    $manifest = Read-BackupManifest -BackupDir $BackupDir

    Write-WBLog "  Created At  : $($manifest.createdAt)" -Level INFO
    Write-WBLog "  Source PC   : $($manifest.source.ComputerName) ($($manifest.source.OSCaption))" -Level INFO
    Write-WBLog "  Source User : $($manifest.source.UserDomain)\$($manifest.source.UserName)" -Level INFO
    Write-WBLog "  Categories  : $(($manifest.categories) -join ', ')" -Level INFO
    Write-WBLog "  Encrypted   : $($manifest.encryptedSensitive)" -Level INFO

    $checks = @(
        @{ Cat = 'UserData';      Rel = 'user-data' }
        @{ Cat = 'AppData';       Rel = 'appdata' }
        @{ Cat = 'BrowserData';   Rel = 'browsers' }
        @{ Cat = 'Credentials';   Rel = 'credentials' }
        @{ Cat = 'WifiProfiles';  Rel = 'wifi' }
        @{ Cat = 'InstalledApps'; Rel = 'apps' }
    )

    $allOk = $true
    foreach ($chk in $checks) {
        if ($manifest.categories -contains $chk.Cat) {
            $full = Join-Path -Path $BackupDir -ChildPath $chk.Rel
            if (Test-Path -LiteralPath $full) {
                Write-WBLog ("  [OK]   {0,-14} -> {1}" -f $chk.Cat, $chk.Rel) -Level OK
            }
            else {
                Write-WBLog ("  [WARN] {0,-14} -> folder '{1}' not found (may have been empty)" -f $chk.Cat, $chk.Rel) -Level WARN
            }
        }
    }

    $encCreds = Join-Path -Path $BackupDir -ChildPath 'credentials\generic-credentials.enc'
    $encWifi  = Join-Path -Path $BackupDir -ChildPath 'wifi\profiles.enc'

    if ((Test-Path -LiteralPath $encCreds) -or (Test-Path -LiteralPath $encWifi)) {
        if ($null -eq $EncryptionPassword) {
            Write-WBLog '  [INFO] Encrypted sensitive files present (password check skipped).' -Level INFO
        }
        else {
            if (Test-Path -LiteralPath $encCreds) {
                try {
                    $null = Unprotect-StringFromFile -InputPath $encCreds -Password $EncryptionPassword
                    Write-WBLog '  [OK]   Credentials decryption verified.' -Level OK
                }
                catch {
                    Write-WBLog "  [FAIL] Credentials decryption failed: $($_.Exception.Message)" -Level ERROR
                    $allOk = $false
                }
            }
            if (Test-Path -LiteralPath $encWifi) {
                try {
                    $null = Unprotect-StringFromFile -InputPath $encWifi -Password $EncryptionPassword
                    Write-WBLog '  [OK]   Wi-Fi profiles decryption verified.' -Level OK
                }
                catch {
                    Write-WBLog "  [FAIL] Wi-Fi profiles decryption failed: $($_.Exception.Message)" -Level ERROR
                    $allOk = $false
                }
            }
        }
    }

    return [PSCustomObject]@{
        Success  = $allOk
        Manifest = $manifest
    }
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

                                            <!-- Customization -->
                                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,10">
                                                <StackPanel>
                                                    <TextBlock Text="Customization" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,8" Foreground="{StaticResource AccentColor}"/>
                                                    <CheckBox Name="TplWinhance" Content="Winhance" Tag="Winget|memstechtips.Winhance" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
                                                    <CheckBox Name="TplExplorerPatcher" Content="ExplorerPatcher" Tag="Winget|valinet.ExplorerPatcher" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}"/>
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

                            <!-- Box 8 -->
                            <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="10,0,0,15">
                                <StackPanel>
                                    <TextBlock Text="Boot &amp; Power" FontWeight="SemiBold" FontSize="14" Margin="0,0,0,10"/>
                                    <TextBlock Text="Toggle hibernation and Fast Startup. Turning both off deletes hiberfil.sys and frees disk space." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10" Height="35"/>
                                    <CheckBox Name="ChkHibernate" Content="Hibernate (S4)" ToolTip="Saves the full system state to hiberfil.sys so the PC can resume without power. Required for Fast Startup." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                    <CheckBox Name="ChkFastStartup" Content="Fast Startup (faster boot after shutdown)" ToolTip="Hibernates the kernel session on shutdown so the next boot is faster. Requires Hibernate and does not affect Restart." Margin="0,0,0,8" Foreground="{StaticResource TextForeground}"/>
                                    <TextBlock Name="PowerBlockedWarning" Text="A hypervisor is running (Hyper-V, WSL2, Windows Sandbox or VBS / Memory Integrity). Windows cannot hibernate while it is active, so Fast Startup will not work until it is turned off." TextWrapping="Wrap" Foreground="#FFB74D" FontSize="11" Visibility="Collapsed" Margin="0,4,0,0"/>
                                </StackPanel>
                            </Border>
                        </UniformGrid>
                        
                    </StackPanel>
                </ScrollViewer>
            </TabItem>

            <TabItem Name="BackupRestoreTab" Header="Backup &amp; Restore">
                <Grid Margin="10">
                    <TabControl Name="BackupRestoreSubTabs" Background="Transparent" BorderThickness="0">

                        <!-- SUB-TAB 1: BACKUP -->
                        <TabItem Name="BackupSubTab" Header="Backup">
                            <Grid Margin="5,10,5,5">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <!-- Non-Admin Warning Banner -->
                                <Border Name="BackupAdminWarning" Grid.Row="0" Background="#3B2E1E" BorderBrush="#FFB74D" BorderThickness="1" CornerRadius="4" Padding="10,6" Margin="0,0,0,8" Visibility="Collapsed">
                                    <TextBlock Text="Running as Standard User: Backup is available, but Wi-Fi key export (netsh) may require Administrator privileges." Foreground="#FFB74D" FontSize="12" TextWrapping="Wrap"/>
                                </Border>

                                <!-- Destination Folder Row -->
                                <Grid Grid.Row="1" Margin="0,0,0,8">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="Backup Destination:" VerticalAlignment="Center" Margin="0,0,10,0" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}"/>
                                    <TextBox Name="BackupDestTextBox" Grid.Column="1" VerticalContentAlignment="Center" Padding="6,4" Margin="0,0,8,0" ToolTip="Parent folder where WinBackup_&lt;PC&gt;_&lt;timestamp&gt; will be created (e.g. D:\WinBackups)."/>
                                    <Button Name="BackupBrowseDestBtn" Grid.Column="2" Content="Browse..." Padding="14,5"/>
                                </Grid>

                                <!-- Selection Toolbar -->
                                <DockPanel Grid.Row="2" Margin="0,0,0,6">
                                    <TextBlock Text="Choose what to back up (expand categories to pick specific items):" VerticalAlignment="Center" Foreground="#AAAAAA" FontSize="12" DockPanel.Dock="Left"/>
                                    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                                        <Button Name="BackupSelectAllBtn" Content="Select All" Padding="10,3" Margin="0,0,6,0"/>
                                        <Button Name="BackupSelectNoneBtn" Content="Select None" Padding="10,3" Margin="0,0,6,0"/>
                                        <Button Name="BackupRefreshItemsBtn" Content="Refresh Detected" Padding="10,3"/>
                                    </StackPanel>
                                </DockPanel>

                                <!-- Scrollable Category & Sub-Item Picker -->
                                <ScrollViewer Grid.Row="3" VerticalScrollBarVisibility="Auto" Padding="0,0,6,0">
                                    <StackPanel>

                                        <!-- 1. UserData -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                            <StackPanel>
                                                <DockPanel>
                                                    <CheckBox Name="ChkBackupUserData" Content="User Data (Known Folders &amp; Dotfiles)" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                    <TextBlock Text="Resolves OneDrive/redirected paths; excludes Steam game folders by default" Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                                </DockPanel>
                                                <Expander Header="Choose Known Folders &amp; Dotfiles" IsExpanded="False" Margin="18,6,0,0" Foreground="#CCCCCC">
                                                    <StackPanel Margin="6,6,0,2">
                                                        <TextBlock Text="Known Folders:" FontWeight="SemiBold" FontSize="11" Foreground="#AAAAAA" Margin="0,0,0,4"/>
                                                        <WrapPanel Name="BackupUserFoldersPanel" Margin="0,0,0,8"/>
                                                        <TextBlock Text="User Dotfiles (%USERPROFILE%):" FontWeight="SemiBold" FontSize="11" Foreground="#AAAAAA" Margin="0,0,0,4"/>
                                                        <WrapPanel Name="BackupUserDotfilesPanel"/>
                                                    </StackPanel>
                                                </Expander>
                                            </StackPanel>
                                        </Border>

                                        <!-- 2. AppData -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                            <StackPanel>
                                                <DockPanel>
                                                    <CheckBox Name="ChkBackupAppData" Content="AppData (Roaming, Local, LocalLow)" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                    <TextBlock Name="BackupAppDataCountText" Text="Detecting AppData folders..." Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                                </DockPanel>
                                                <Expander Header="Choose Detected AppData Folders (All Selected by Default)" IsExpanded="False" Margin="18,6,0,0" Foreground="#CCCCCC">
                                                    <StackPanel Margin="6,6,0,2">
                                                        <DockPanel Margin="0,0,0,6">
                                                            <TextBlock Text="Filter:" VerticalAlignment="Center" Foreground="#AAAAAA" FontSize="11" Margin="0,0,6,0" DockPanel.Dock="Left"/>
                                                            <StackPanel Orientation="Horizontal" DockPanel.Dock="Right" Margin="8,0,0,0">
                                                                <Button Name="BackupAppDataAllBtn" Content="All" Padding="8,2" FontSize="11" Margin="0,0,4,0"/>
                                                                <Button Name="BackupAppDataNoneBtn" Content="None" Padding="8,2" FontSize="11"/>
                                                            </StackPanel>
                                                            <TextBox Name="BackupAppDataFilterBox" Padding="5,2" FontSize="11" ToolTip="Type to filter detected AppData folders by name."/>
                                                        </DockPanel>
                                                        <ScrollViewer MaxHeight="240" VerticalScrollBarVisibility="Auto" Padding="0,0,4,0">
                                                            <StackPanel Name="BackupAppDataScopesPanel"/>
                                                        </ScrollViewer>
                                                    </StackPanel>
                                                </Expander>
                                            </StackPanel>
                                        </Border>

                                        <!-- 3. BrowserData -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                            <StackPanel>
                                                <DockPanel>
                                                    <CheckBox Name="ChkBackupBrowserData" Content="Browser Data (Profiles, Bookmarks, Extensions)" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                    <TextBlock Text="Prompts to close running browsers; excludes heavy caches" Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                                </DockPanel>
                                                <Expander Header="Choose Detected Browsers" IsExpanded="False" Margin="18,6,0,0" Foreground="#CCCCCC">
                                                    <StackPanel Margin="6,6,0,2">
                                                        <WrapPanel Name="BackupBrowsersPanel"/>
                                                        <TextBlock Name="BackupNoBrowsersText" Text="No supported browser profiles detected on this PC." Foreground="#999999" FontSize="11" Visibility="Collapsed"/>
                                                    </StackPanel>
                                                </Expander>
                                            </StackPanel>
                                        </Border>

                                        <!-- 4. Credentials -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                            <DockPanel>
                                                <CheckBox Name="ChkBackupCredentials" Content="Windows Generic Credentials &amp; Vault Inventory" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                <TextBlock Text="Native Win32 CredEnumerateW export + cmdkey/vaultcmd inventory (encrypted when enabled)" Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                            </DockPanel>
                                        </Border>

                                        <!-- 5. WifiProfiles -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                            <DockPanel>
                                                <CheckBox Name="ChkBackupWifiProfiles" Content="Wi-Fi Profiles &amp; Keys" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                <TextBlock Text="Exports saved wireless profiles via netsh (encrypted when enabled)" Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                            </DockPanel>
                                        </Border>

                                        <!-- 6. InstalledApps -->
                                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,4">
                                            <StackPanel>
                                                <DockPanel>
                                                    <CheckBox Name="ChkBackupInstalledApps" Content="Installed Apps Inventory (Winget, Win32, Store, Scoop, Choco)" IsChecked="True" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}" VerticalAlignment="Center"/>
                                                    <TextBlock Text="Exports winget-apps.json + CSVs + Markdown summary" Foreground="#999999" FontSize="11" HorizontalAlignment="Right" VerticalAlignment="Center"/>
                                                </DockPanel>
                                                <CheckBox Name="ChkBackupExcludeSteamGames" Content="Exclude Steam game entries from Win32 list (keeps Steam client)" IsChecked="True" Margin="20,6,0,0" Foreground="#CCCCCC" FontSize="12"/>
                                            </StackPanel>
                                        </Border>

                                    </StackPanel>
                                </ScrollViewer>

                                <!-- Optional Custom Exclusions -->
                                <Expander Grid.Row="4" Header="Custom Exclusions (Optional)" IsExpanded="False" Margin="0,6,0,6" Foreground="#CCCCCC">
                                    <Grid Margin="6,6,0,2">
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="*"/>
                                            <ColumnDefinition Width="12"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>
                                        <StackPanel Grid.Column="0">
                                            <TextBlock Text="Extra Excluded Folders (comma or semicolon separated):" FontSize="11" Foreground="#AAAAAA" Margin="0,0,0,3"/>
                                            <TextBox Name="BackupExcludeDirsBox" Padding="5,3" ToolTip="Examples: Games, ISOs, D:\Downloads\Temp"/>
                                        </StackPanel>
                                        <StackPanel Grid.Column="2">
                                            <TextBlock Text="Extra Excluded File Patterns (comma or semicolon separated):" FontSize="11" Foreground="#AAAAAA" Margin="0,0,0,3"/>
                                            <TextBox Name="BackupExcludeFilesBox" Padding="5,3" ToolTip="Examples: *.iso, *.vmdk, *.bak"/>
                                        </StackPanel>
                                    </Grid>
                                </Expander>

                                <!-- Bottom Action Bar -->
                                <Border Grid.Row="5" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8">
                                    <DockPanel>
                                        <StackPanel Orientation="Horizontal" VerticalAlignment="Center" DockPanel.Dock="Left">
                                            <CheckBox Name="ChkBackupEncrypt" Content="Encrypt sensitive data (AES-256)" IsChecked="True" Margin="0,0,14,0" Foreground="{StaticResource TextForeground}" ToolTip="Encrypts Credentials and Wi-Fi profiles with a password using AES-256-CBC + HMAC-SHA256 (compatible with winBackup)."/>
                                            <CheckBox Name="ChkBackupDryRun" Content="Dry-Run (preview only)" IsChecked="False" Margin="0,0,14,0" Foreground="#4FC3F7" ToolTip="Simulates the backup without writing any files."/>
                                            <TextBlock Text="Workers:" VerticalAlignment="Center" Margin="0,0,6,0" Foreground="#AAAAAA" FontSize="12"/>
                                            <ComboBox Name="BackupWorkersCombo" Width="105" SelectedIndex="1" ToolTip="Parallel worker threads for Backup categories. Use 1 for HDDs, 2-3 for SSDs.">
                                                <ComboBoxItem Content="1 (HDD)" Tag="1"/>
                                                <ComboBoxItem Content="2 (Default)" Tag="2"/>
                                                <ComboBoxItem Content="3 (Fast SSD)" Tag="3"/>
                                            </ComboBox>
                                        </StackPanel>
                                        <Button Name="StartBackupBtn" Content="Start Backup" Padding="20,6" Background="{StaticResource AccentColor}" Foreground="White" FontWeight="Bold" HorizontalAlignment="Right"/>
                                    </DockPanel>
                                </Border>
                            </Grid>
                        </TabItem>

                        <!-- SUB-TAB 2: RESTORE & VERIFY -->
                        <TabItem Name="RestoreSubTab" Header="Restore &amp; Verify">
                            <Grid Margin="5,10,5,5">
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                    <RowDefinition Height="Auto"/>
                                </Grid.RowDefinitions>

                                <!-- Non-Admin Warning Banner -->
                                <Border Name="RestoreAdminWarning" Grid.Row="0" Background="#3B2E1E" BorderBrush="#FFB74D" BorderThickness="1" CornerRadius="4" Padding="10,6" Margin="0,0,0,8" Visibility="Collapsed">
                                    <TextBlock Text="Running as Standard User: Restore is available, but Wi-Fi profile import and some winget installs may require Administrator privileges." Foreground="#FFB74D" FontSize="12" TextWrapping="Wrap"/>
                                </Border>

                                <!-- Backup Source Folder Row -->
                                <Grid Grid.Row="1" Margin="0,0,0,8">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="Backup Folder:" VerticalAlignment="Center" Margin="0,0,10,0" FontWeight="SemiBold" Foreground="{StaticResource TextForeground}"/>
                                    <TextBox Name="RestoreSourceTextBox" Grid.Column="1" VerticalContentAlignment="Center" Padding="6,4" Margin="0,0,8,0" ToolTip="Path to a WinBackup_* folder OR a parent directory containing WinBackup_* folders."/>
                                    <Button Name="RestoreBrowseSourceBtn" Grid.Column="2" Content="Browse..." Padding="14,5" Margin="0,0,6,0"/>
                                    <Button Name="RestoreRefreshBtn" Grid.Column="3" Content="Load" Padding="12,5"/>
                                </Grid>

                                <!-- Detected Backups Dropdown -->
                                <Grid Grid.Row="2" Margin="0,0,0,8">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="Auto"/>
                                        <ColumnDefinition Width="*"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="Selected Backup:" VerticalAlignment="Center" Margin="0,0,10,0" Foreground="#AAAAAA"/>
                                    <ComboBox Name="RestoreBackupCombo" Grid.Column="1" IsEnabled="False"/>
                                </Grid>

                                <!-- Manifest Summary & InstalledApps Quick Actions -->
                                <Border Name="RestoreManifestCard" Grid.Row="3" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,8">
                                    <DockPanel>
                                        <StackPanel Name="RestoreAppsToolsPanel" Orientation="Horizontal" DockPanel.Dock="Right" VerticalAlignment="Center" Visibility="Collapsed">
                                            <Button Name="RestoreLoadQueueBtn" Content="Load Apps into Install Queue" Padding="10,4" Margin="8,0,6,0" ToolTip="Parses apps\winget-apps.json and adds packages to the Discover / Install Queue."/>
                                            <Button Name="RestoreOpenSummaryBtn" Content="Open Apps Summary" Padding="10,4" ToolTip="Opens apps\installed-apps-summary.md."/>
                                        </StackPanel>
                                        <TextBlock Name="RestoreManifestInfoText" Text="Select a backup folder above to inspect its contents and choose what to restore." Foreground="#CCCCCC" FontSize="12" TextWrapping="Wrap" VerticalAlignment="Center"/>
                                    </DockPanel>
                                </Border>

                                <!-- Restore Selection Toolbar -->
                                <DockPanel Grid.Row="4" Margin="0,0,0,6">
                                    <TextBlock Text="Choose what to restore from this backup:" VerticalAlignment="Center" Foreground="#AAAAAA" FontSize="12" DockPanel.Dock="Left"/>
                                    <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                                        <Button Name="RestoreSelectAllBtn" Content="Select All" Padding="10,3" Margin="0,0,6,0" IsEnabled="False"/>
                                        <Button Name="RestoreSelectNoneBtn" Content="Select None" Padding="10,3" IsEnabled="False"/>
                                    </StackPanel>
                                </DockPanel>

                                <!-- Dynamic Restore Category & Sub-Item Picker -->
                                <ScrollViewer Grid.Row="5" VerticalScrollBarVisibility="Auto" Padding="0,0,6,0">
                                    <StackPanel Name="RestoreItemsPanel">
                                        <TextBlock Text="No backup loaded." Foreground="#888888" FontStyle="Italic" Margin="4"/>
                                    </StackPanel>
                                </ScrollViewer>

                                <!-- Bottom Restore & Verify Action Bar -->
                                <Border Grid.Row="6" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,8,0,0">
                                    <DockPanel>
                                        <StackPanel Orientation="Horizontal" VerticalAlignment="Center" DockPanel.Dock="Left">
                                            <TextBlock Text="Policy:" VerticalAlignment="Center" Margin="0,0,6,0" Foreground="{StaticResource TextForeground}"/>
                                            <ComboBox Name="RestoreConflictPolicyCombo" Width="170" Margin="0,0,12,0" SelectedIndex="0" ToolTip="How to handle files that already exist on this PC.">
                                                <ComboBoxItem Content="BackupBeforeOverwrite" ToolTip="Saves conflicting target files to %USERPROFILE%\WinBackup_PreRestore_&lt;timestamp&gt;\ before overwriting."/>
                                                <ComboBoxItem Content="SkipExisting" ToolTip="Leaves existing files and credentials untouched."/>
                                                <ComboBoxItem Content="Overwrite" ToolTip="Overwrites conflicting files directly."/>
                                            </ComboBox>
                                            <CheckBox Name="ChkRestoreDryRun" Content="Dry-Run" IsChecked="True" VerticalAlignment="Center" Margin="0,0,12,0" Foreground="#4FC3F7" ToolTip="Previews what would be restored without modifying any files."/>
                                            <TextBlock Text="Workers:" VerticalAlignment="Center" Margin="0,0,6,0" Foreground="#AAAAAA" FontSize="12"/>
                                            <ComboBox Name="RestoreWorkersCombo" Width="105" SelectedIndex="1" ToolTip="Parallel worker threads for Restore categories. Use 1 for HDDs, 2-3 for SSDs.">
                                                <ComboBoxItem Content="1 (HDD)" Tag="1"/>
                                                <ComboBoxItem Content="2 (Default)" Tag="2"/>
                                                <ComboBoxItem Content="3 (Fast SSD)" Tag="3"/>
                                            </ComboBox>
                                        </StackPanel>
                                        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                                            <Button Name="VerifyBackupBtn" Content="Verify Backup" Padding="12,6" Margin="0,0,8,0" IsEnabled="False" ToolTip="Validates manifest.json, category folders, and encryption password."/>
                                            <Button Name="StartRestoreBtn" Content="Start Restore" Padding="18,6" Background="{StaticResource AccentColor}" Foreground="White" FontWeight="Bold" IsEnabled="False"/>
                                        </StackPanel>
                                    </DockPanel>
                                </Border>
                            </Grid>
                        </TabItem>

                    </TabControl>
                </Grid>
            </TabItem>
            
        </TabControl>
        
        <!-- Live Console Log Expander -->
        <Expander Name="LogExpander" Grid.Row="1" Header="Live Console Log" Margin="0,0,0,5">
            <TextBox Name="LogTextBox" Height="140" IsReadOnly="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" FontFamily="Consolas" FontSize="12" Background="#0C0C0C" Foreground="#CCCCCC" BorderBrush="{StaticResource ControlBorder}" TextWrapping="NoWrap" Margin="0,5,0,0"/>
        </Expander>

        <!-- Active Background Tasks Strip (shown when 2+ tasks run concurrently) -->
        <Border Name="ActiveTasksBorder" Grid.Row="2" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="4" Padding="8,5" Margin="0,0,0,5" Visibility="Collapsed">
            <StackPanel>
                <TextBlock Text="Active Background Tasks" FontSize="11" FontWeight="SemiBold" Foreground="#9CDCFE" Margin="0,0,0,4"/>
                <StackPanel Name="ActiveTasksPanel"/>
            </StackPanel>
        </Border>

        <StatusBar Grid.Row="3">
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
    "TplSteam", "TplEpic", "TplGOG",
    "TplWinhance", "TplExplorerPatcher"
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
$ChkHibernate = $Window.FindName("ChkHibernate")
$ChkFastStartup = $Window.FindName("ChkFastStartup")
$PowerBlockedWarning = $Window.FindName("PowerBlockedWarning")

# --- Boot & Power toggles ---
function Get-HibernateEnabled {
    try {
        $val = (Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Power' -Name 'HibernateEnabled' -ErrorAction Stop).HibernateEnabled
        return ($val -eq 1)
    } catch { return $false }
}

function Get-FastStartupEnabled {
    try {
        $val = (Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -Name 'HiberbootEnabled' -ErrorAction Stop).HiberbootEnabled
        return ($val -eq 1)
    } catch { return $false }
}

function Update-PowerToggles {
    $hib = Get-HibernateEnabled
    $fs = Get-FastStartupEnabled

    # Programmatic IsChecked changes do not raise Click, so the handlers stay idle here.
    $ChkHibernate.IsChecked = $hib
    $ChkFastStartup.IsChecked = ($hib -and $fs)
    $ChkFastStartup.IsEnabled = ($isActualAdmin -and $hib)
    if (-not $hib) {
        $ChkFastStartup.ToolTip = "Enable Hibernate first: Fast Startup stores the kernel session in hiberfil.sys."
    } else {
        $ChkFastStartup.ToolTip = "Hibernates the kernel session on shutdown so the next boot is faster. Requires Hibernate and does not affect Restart."
    }

    $hypervisor = $false
    try { $hypervisor = [bool](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).HypervisorPresent } catch {}
    $PowerBlockedWarning.Visibility = if ($hypervisor -and -not $hib) { 'Visible' } else { 'Collapsed' }
}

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
    $ChkHibernate.IsEnabled = $false
    $ChkFastStartup.IsEnabled = $false
    
    # Disable Optimize (Privacy/Performance) if not admin
    $PrivacyAdminWarning.Visibility = 'Visible'
    $PerfAdminWarning.Visibility = 'Visible'
    $ApplyOptimizeBtn.IsEnabled = $false
}

# Reflect the current Hibernate / Fast Startup state (also sets the hypervisor warning)
Update-PowerToggles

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

$ActiveTasksBorder = $Window.FindName("ActiveTasksBorder")
$ActiveTasksPanel = $Window.FindName("ActiveTasksPanel")

$JobProgress = $Window.FindName("JobProgress")
$StopJobBtn = $Window.FindName("StopJobBtn")
$StatusText = $Window.FindName("StatusText")
$NetworkStatusText = $Window.FindName("NetworkStatusText")

# --- Bind Backup & Restore Tab Elements ---
$BackupRestoreTab = $Window.FindName("BackupRestoreTab")
$BackupAdminWarning = $Window.FindName("BackupAdminWarning")
$BackupDestTextBox = $Window.FindName("BackupDestTextBox")
$BackupBrowseDestBtn = $Window.FindName("BackupBrowseDestBtn")
$BackupSelectAllBtn = $Window.FindName("BackupSelectAllBtn")
$BackupSelectNoneBtn = $Window.FindName("BackupSelectNoneBtn")
$BackupRefreshItemsBtn = $Window.FindName("BackupRefreshItemsBtn")
$ChkBackupUserData = $Window.FindName("ChkBackupUserData")
$BackupUserFoldersPanel = $Window.FindName("BackupUserFoldersPanel")
$BackupUserDotfilesPanel = $Window.FindName("BackupUserDotfilesPanel")
$ChkBackupAppData = $Window.FindName("ChkBackupAppData")
$BackupAppDataCountText = $Window.FindName("BackupAppDataCountText")
$BackupAppDataFilterBox = $Window.FindName("BackupAppDataFilterBox")
$BackupAppDataAllBtn = $Window.FindName("BackupAppDataAllBtn")
$BackupAppDataNoneBtn = $Window.FindName("BackupAppDataNoneBtn")
$BackupAppDataScopesPanel = $Window.FindName("BackupAppDataScopesPanel")
$ChkBackupBrowserData = $Window.FindName("ChkBackupBrowserData")
$BackupBrowsersPanel = $Window.FindName("BackupBrowsersPanel")
$BackupNoBrowsersText = $Window.FindName("BackupNoBrowsersText")
$ChkBackupCredentials = $Window.FindName("ChkBackupCredentials")
$ChkBackupWifiProfiles = $Window.FindName("ChkBackupWifiProfiles")
$ChkBackupInstalledApps = $Window.FindName("ChkBackupInstalledApps")
$ChkBackupExcludeSteamGames = $Window.FindName("ChkBackupExcludeSteamGames")
$BackupExcludeDirsBox = $Window.FindName("BackupExcludeDirsBox")
$BackupExcludeFilesBox = $Window.FindName("BackupExcludeFilesBox")
$ChkBackupEncrypt = $Window.FindName("ChkBackupEncrypt")
$ChkBackupDryRun = $Window.FindName("ChkBackupDryRun")
$BackupWorkersCombo = $Window.FindName("BackupWorkersCombo")
$StartBackupBtn = $Window.FindName("StartBackupBtn")

$RestoreAdminWarning = $Window.FindName("RestoreAdminWarning")
$RestoreSourceTextBox = $Window.FindName("RestoreSourceTextBox")
$RestoreBrowseSourceBtn = $Window.FindName("RestoreBrowseSourceBtn")
$RestoreRefreshBtn = $Window.FindName("RestoreRefreshBtn")
$RestoreBackupCombo = $Window.FindName("RestoreBackupCombo")
$RestoreManifestInfoText = $Window.FindName("RestoreManifestInfoText")
$RestoreAppsToolsPanel = $Window.FindName("RestoreAppsToolsPanel")
$RestoreLoadQueueBtn = $Window.FindName("RestoreLoadQueueBtn")
$RestoreOpenSummaryBtn = $Window.FindName("RestoreOpenSummaryBtn")
$RestoreSelectAllBtn = $Window.FindName("RestoreSelectAllBtn")
$RestoreSelectNoneBtn = $Window.FindName("RestoreSelectNoneBtn")
$RestoreItemsPanel = $Window.FindName("RestoreItemsPanel")
$RestoreConflictPolicyCombo = $Window.FindName("RestoreConflictPolicyCombo")
$ChkRestoreDryRun = $Window.FindName("ChkRestoreDryRun")
$RestoreWorkersCombo = $Window.FindName("RestoreWorkersCombo")
$VerifyBackupBtn = $Window.FindName("VerifyBackupBtn")
$StartRestoreBtn = $Window.FindName("StartRestoreBtn")

if (-not $isActualAdmin) {
    $BackupAdminWarning.Visibility = 'Visible'
    $RestoreAdminWarning.Visibility = 'Visible'
}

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

function New-WorkerRunspacePool {
    param([int]$MaxRunspaces = 8)
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $sharedFunctions = @(
        'Format-WingetLogLine',
        'ConvertFrom-WingetOutput',
        'ConvertFrom-ChocoOutput',
        'ConvertFrom-ChocoOutdated',
        'Split-CommandLine',
        'Get-OptimizeRegistryMap',
        'Get-JobConflictGroup',
        'Test-CanStartJob',
        'Get-WinBackupDefaultConfig',
        'Initialize-WBLogFile',
        'Reset-WBLogFile',
        'Write-WBLog',
        'Test-WBCancelled',
        'Test-WBIsAdmin',
        'Get-CurrentUserContext',
        'Ensure-WBDirectory',
        'Format-ByteSize',
        'Format-Duration',
        'ConvertFrom-SecureStringToPlainText',
        'Get-DerivedKeys',
        'Compare-ByteArraysConstantTime',
        'Protect-StringToFile',
        'Unprotect-StringFromFile',
        'Format-WBProcessArguments',
        'Update-WBProgressUi',
        'Get-RobocopyPlan',
        'Backup-ConflictingFiles',
        'Resolve-ExcludeDirs',
        'Invoke-SafeRobocopy',
        'Write-BackupManifest',
        'Read-BackupManifest',
        'Get-BackupFolders',
        'Get-BackupContentsSummary',
        'Resolve-KnownFolderPath',
        'Backup-UserData',
        'Restore-UserData',
        'Get-AppDataScopePath',
        'Get-AppDataEntries',
        'Expand-ScopeExclusions',
        'Backup-AppData',
        'Restore-AppData',
        'Get-InstalledBrowserDefinitions',
        'Get-RunningBrowserProcesses',
        'Backup-BrowserData',
        'Restore-BrowserData',
        'Initialize-CredManagerType',
        'Backup-WindowsCredentials',
        'Restore-WindowsCredentials',
        'Test-WlanServiceAvailable',
        'Backup-WifiProfiles',
        'Restore-WifiProfiles',
        'Test-IsSteamGameEntry',
        'Get-Win32InstalledApps',
        'Backup-InstalledApps',
        'Restore-InstalledApps',
        'Get-WingetPackagesFromBackup',
        'Invoke-WinBackupVerify'
    )
    foreach ($fnName in $sharedFunctions) {
        $fnItem = Get-Item "Function:\$fnName" -ErrorAction SilentlyContinue
        if ($fnItem) {
            $iss.Commands.Add((New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($fnName, $fnItem.Definition)))
        }
    }
    $pool = [runspacefactory]::CreateRunspacePool(1, $MaxRunspaces, $iss, $Host)
    $pool.Open()
    return $pool
}

$script:runspacePool = New-WorkerRunspacePool -MaxRunspaces 8
$script:ActiveJobs = [System.Collections.Generic.List[object]]::new()
$script:NextJobId = 1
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
                $sysLocale = (Get-Culture).Name
                $langOnly = (Get-Culture).TwoLetterISOLanguageName
                $hasChoco = [bool](Get-Command choco -ErrorAction SilentlyContinue)

                # Launch Chocolatey search in parallel on the RunspacePool while Winget searches
                $chocoPs = $null
                $chocoAsync = $null
                if ($hasChoco -and $Hash.RunspacePool) {
                    $Hash.LogQueue.Enqueue(">>> Executing (parallel): choco search $Query")
                    $chocoPs = [PowerShell]::Create().AddScript({
                        param($q)
                        $out = [System.Collections.Generic.List[string]]::new()
                        & choco search $q -r 2>&1 | ForEach-Object { $out.Add($_.ToString()) }
                        return (ConvertFrom-ChocoOutput $out)
                    }).AddArgument($Query)
                    $chocoPs.RunspacePool = $Hash.RunspacePool
                    $chocoAsync = $chocoPs.BeginInvoke()
                }

                try {
                    # 1. Winget Search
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

                    # 2. Collect Chocolatey Search results
                    if ($chocoPs -and $chocoAsync) {
                        $parsedChoco = $chocoPs.EndInvoke($chocoAsync)
                        if ($parsedChoco) { $combinedResults += @($parsedChoco) }
                    } elseif ($hasChoco) {
                        $Hash.LogQueue.Enqueue(">>> Executing: choco search $Query")
                        $rawChoco = @()
                        & choco search $Query -r 2>&1 | ForEach-Object {
                            $line = $_.ToString()
                            $rawChoco += $line
                            Write-FilteredLog $line
                        }
                        $parsedChoco = ConvertFrom-ChocoOutput $rawChoco
                        $combinedResults += $parsedChoco
                    }
                }
                finally {
                    if ($chocoPs) { try { $chocoPs.Dispose() } catch {} }
                }

                $Hash.Result = $combinedResults
            }
            'Installed' {
                $combinedResults = @()
                $hasChoco = [bool](Get-Command choco -ErrorAction SilentlyContinue)

                # Launch Chocolatey list & outdated in parallel while Winget list (or native scan) runs
                $chocoListPs = $null; $chocoListAsync = $null
                $chocoOutPs = $null;  $chocoOutAsync = $null
                if ($hasChoco -and $Hash.RunspacePool) {
                    $chocoListArgs = Get-ChocoListArgs
                    $Hash.LogQueue.Enqueue(">>> Executing (parallel): choco $($chocoListArgs -join ' ') & choco outdated")
                    $chocoListPs = [PowerShell]::Create().AddScript({
                        param($cArgs)
                        $raw = [System.Collections.Generic.List[string]]::new()
                        & choco @cArgs 2>&1 | ForEach-Object { $raw.Add($_.ToString()) }
                        return (ConvertFrom-ChocoOutput $raw)
                    }).AddArgument($chocoListArgs)
                    $chocoListPs.RunspacePool = $Hash.RunspacePool
                    $chocoListAsync = $chocoListPs.BeginInvoke()

                    $chocoOutPs = [PowerShell]::Create().AddScript({
                        $raw = [System.Collections.Generic.List[string]]::new()
                        & choco outdated -r 2>&1 | ForEach-Object { $raw.Add($_.ToString()) }
                        return (ConvertFrom-ChocoOutdated $raw)
                    })
                    $chocoOutPs.RunspacePool = $Hash.RunspacePool
                    $chocoOutAsync = $chocoOutPs.BeginInvoke()
                }

                try {
                    # 1. Fetch Winget Packages (or Fallback to Native)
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

                    # 2. Collect parallel Chocolatey results (if started)
                    if ($chocoListPs -and $chocoListAsync -and $chocoOutPs -and $chocoOutAsync) {
                        $parsedChoco = @($chocoListPs.EndInvoke($chocoListAsync))
                        $updatesRes  = $chocoOutPs.EndInvoke($chocoOutAsync)
                        $updates = if ($updatesRes -and $updatesRes.Count -gt 0) { $updatesRes[0] } else { @{} }
                        foreach ($p in $parsedChoco) {
                            if ($updates -is [hashtable] -and $updates.ContainsKey($p.Id)) {
                                $p.HasUpdate = $true
                                $p.Extra = $updates[$p.Id]
                            }
                        }
                        $combinedResults += $parsedChoco
                    }
                }
                finally {
                    if ($chocoListPs) { try { $chocoListPs.Dispose() } catch {} }
                    if ($chocoOutPs)  { try { $chocoOutPs.Dispose() } catch {} }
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
            'UtilHibernateOn' {
                $Hash.LogQueue.Enqueue(">>> Enabling hibernation (S4) and creating hiberfil.sys...")
                $out = (& powercfg.exe /hibernate on 2>&1 | Out-String).Trim()
                if ($out) { ($out -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { $Hash.LogQueue.Enqueue("    $($_.Trim())") } }
                $hiberFile = Join-Path $env:SystemDrive 'hiberfil.sys'
                if (Test-Path -LiteralPath $hiberFile) {
                    $Hash.LogQueue.Enqueue("[+] Hibernation enabled. 'Hibernate' and 'Fast Startup' now appear in Power Options.")
                    $Hash.Result = "Success"
                } else {
                    $Hash.LogQueue.Enqueue("[-] Windows did not create hiberfil.sys, so hibernation is still unavailable.")
                    try {
                        if ((Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).HypervisorPresent) {
                            $Hash.LogQueue.Enqueue("    Cause: a hypervisor is running (Hyper-V, WSL2, Windows Sandbox or VBS / Memory Integrity).")
                            $Hash.LogQueue.Enqueue("    Turn off Memory Integrity in Windows Security > Device security > Core isolation, reboot, then retry.")
                        }
                    } catch {}
                    $Hash.Result = "Error: Hibernation could not be enabled."
                }
            }
            'UtilHibernateOff' {
                $Hash.LogQueue.Enqueue(">>> Disabling hibernation and deleting hiberfil.sys...")
                $out = (& powercfg.exe /hibernate off 2>&1 | Out-String).Trim()
                if ($out) { ($out -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { $Hash.LogQueue.Enqueue("    $($_.Trim())") } }
                try { Set-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -Name 'HiberbootEnabled' -Value 0 -Type DWord -ErrorAction SilentlyContinue } catch {}
                $hiberFile = Join-Path $env:SystemDrive 'hiberfil.sys'
                if (-not (Test-Path -LiteralPath $hiberFile)) {
                    $Hash.LogQueue.Enqueue("[+] Hibernation disabled. 'Hibernate' and 'Fast Startup' are now hidden in Power Options.")
                    $Hash.Result = "Success"
                } else {
                    $Hash.Result = "Error: hiberfil.sys is still present."
                }
            }
            'UtilFastStartupOn' {
                $Hash.LogQueue.Enqueue(">>> Enabling Fast Startup...")
                $hiberFile = Join-Path $env:SystemDrive 'hiberfil.sys'
                if (-not (Test-Path -LiteralPath $hiberFile)) {
                    $Hash.LogQueue.Enqueue("    Hibernation is off; enabling it first (Fast Startup requires hiberfil.sys)...")
                    $out = (& powercfg.exe /hibernate on 2>&1 | Out-String).Trim()
                    if ($out) { ($out -split "`r?`n") | Where-Object { $_.Trim() } | ForEach-Object { $Hash.LogQueue.Enqueue("    $($_.Trim())") } }
                }
                if (Test-Path -LiteralPath $hiberFile) {
                    try {
                        Set-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -Name 'HiberbootEnabled' -Value 1 -Type DWord -ErrorAction Stop
                        $Hash.LogQueue.Enqueue("[+] Fast Startup enabled. It applies to the next 'Shut down' (Restart always performs a full boot).")
                        $Hash.Result = "Success"
                    } catch {
                        $Hash.Result = "Error: $($_.Exception.Message)"
                    }
                } else {
                    $Hash.LogQueue.Enqueue("[-] Fast Startup needs hibernation, which Windows refused to enable.")
                    $Hash.Result = "Error: Hibernation is unavailable."
                }
            }
            'UtilFastStartupOff' {
                $Hash.LogQueue.Enqueue(">>> Disabling Fast Startup...")
                try {
                    Set-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' -Name 'HiberbootEnabled' -Value 0 -Type DWord -ErrorAction Stop
                    $Hash.LogQueue.Enqueue("[+] Fast Startup disabled. 'Shut down' now performs a full shutdown (hibernation stays available).")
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
                
                # Resolve the user's Downloads folder (respects OneDrive/redirection), then create the dedicated folder there
                $DownloadsPath = (Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -Name '{374DE290-123F-4565-9164-39C4925E467B}' -ErrorAction SilentlyContinue).'{374DE290-123F-4565-9164-39C4925E467B}'
                if ($DownloadsPath) { $DownloadsPath = [Environment]::ExpandEnvironmentVariables($DownloadsPath) }
                if (-not $DownloadsPath -or -not (Test-Path $DownloadsPath)) { $DownloadsPath = Join-Path $env:USERPROFILE "Downloads" }
                $SDIODir = Join-Path $DownloadsPath "SDIO"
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

            'WinBackup_Run' {
                $script:WBSyncHash = $Hash
                $Hash.CancelRequested = $false
                $Hash.ActiveChildPid = $null
                $payload = $Query
                try {
                    $workerCount = if ($payload.PSObject.Properties['ParallelWorkers'] -and $payload.ParallelWorkers -ge 1) { [Math]::Min(3, [int]$payload.ParallelWorkers) } else { 2 }
                    $cfg = Get-WinBackupDefaultConfig
                    $cfg.excludeSteamGames = [bool]$payload.ExcludeSteamGames
                    $cfg.robocopyThreads = [Math]::Max(2, [int][Math]::Floor(8 / $workerCount))

                    $ctx = Get-CurrentUserContext
                    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
                    $backupDir = Join-Path -Path $payload.DestinationRoot -ChildPath ("WinBackup_{0}_{1}" -f $ctx.ComputerName, $stamp)
                    $isDryRun = [bool]$payload.DryRun

                    if (-not $isDryRun) {
                        Ensure-WBDirectory -Path $backupDir
                        $logPath = Join-Path -Path $backupDir -ChildPath 'backup.log'
                        Initialize-WBLogFile -Path $logPath
                        $Hash.WBLogFilePath = $logPath
                    }

                    Write-WBLog "Starting WinBackup ($(if ($isDryRun) { 'DRY-RUN' } else { 'LIVE' }), Workers: $workerCount, Robocopy /MT:$($cfg.robocopyThreads))" -Level INFO
                    Write-WBLog "Source: $($ctx.UserDomain)\$($ctx.UserName) on $($ctx.ComputerName) ($($ctx.OSCaption))" -Level INFO
                    Write-WBLog "Target: $backupDir" -Level INFO
                    Write-WBLog "Categories: $($payload.Categories -join ', ')" -Level INFO
                    if ($payload.ExtraExcludeDirs -and $payload.ExtraExcludeDirs.Count -gt 0) {
                        Write-WBLog "Extra excluded folders: $($payload.ExtraExcludeDirs -join ', ')" -Level INFO
                    }
                    if ($payload.ExtraExcludeFiles -and $payload.ExtraExcludeFiles.Count -gt 0) {
                        Write-WBLog "Extra excluded files: $($payload.ExtraExcludeFiles -join ', ')" -Level INFO
                    }
                    if (-not (Test-WBIsAdmin)) {
                        Write-WBLog 'Not running as Administrator. Wi-Fi key export and some system operations may fail.' -Level WARN
                    }

                    $allOrder = @('UserData', 'AppData', 'BrowserData', 'Credentials', 'WifiProfiles', 'InstalledApps')
                    $orderedCategories = @($allOrder | Where-Object { $payload.Categories -contains $_ })
                    $totalCategories = $orderedCategories.Count
                    $workflowStart = Get-Date
                    $results = [ordered]@{}

                    $runSingleBackupCategory = {
                        param($category, $catIdx, $totCats, $backupDir, $cfg, $payload, $isDryRun, $sharedHash, $reportProgress)
                        $script:WBSyncHash = $sharedHash
                        Test-WBCancelled
                        $activity = "[$catIdx/$totCats] $category"
                        Write-WBLog "--- Category $catIdx of ${totCats}: $category ---" -Level INFO
                        $categoryStart = Get-Date
                        $catRes = $null
                        switch ($category) {
                            'UserData' {
                                $catRes = Backup-UserData -BackupDir $backupDir -Config $cfg `
                                    -SelectedFolders $payload.SelectedFolders `
                                    -SelectedDotfiles $payload.SelectedDotfiles `
                                    -ExtraExcludeDirs $payload.ExtraExcludeDirs `
                                    -ExtraExcludeFiles $payload.ExtraExcludeFiles `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'AppData' {
                                $catRes = Backup-AppData -BackupDir $backupDir -Config $cfg `
                                    -SelectedScopes $payload.SelectedAppDataScopes `
                                    -SelectedAppDataItems $payload.SelectedAppDataItems `
                                    -ExtraExcludeDirs $payload.ExtraExcludeDirs `
                                    -ExtraExcludeFiles $payload.ExtraExcludeFiles `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'BrowserData' {
                                $catRes = Backup-BrowserData -BackupDir $backupDir -Config $cfg `
                                    -SelectedBrowsers $payload.SelectedBrowsers `
                                    -CloseRunningBrowsers:([bool]$payload.CloseRunningBrowsers) `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'Credentials' {
                                $catRes = Backup-WindowsCredentials -BackupDir $backupDir `
                                    -EncryptionPassword $payload.EncryptionPassword -DryRun:$isDryRun
                            }
                            'WifiProfiles' {
                                $catRes = Backup-WifiProfiles -BackupDir $backupDir `
                                    -EncryptionPassword $payload.EncryptionPassword -DryRun:$isDryRun
                            }
                            'InstalledApps' {
                                $catRes = Backup-InstalledApps -BackupDir $backupDir -Config $cfg -DryRun:$isDryRun
                            }
                        }
                        $categoryElapsed = (Get-Date) - $categoryStart
                        Write-WBLog ("Category {0} finished in {1}." -f $category, (Format-Duration -Seconds $categoryElapsed.TotalSeconds)) -Level INFO
                        return $catRes
                    }

                    if ($workerCount -gt 1 -and $totalCategories -gt 1 -and $Hash.RunspacePool) {
                        $pending = New-Object System.Collections.Queue
                        for ($i = 0; $i -lt $totalCategories; $i++) {
                            $pending.Enqueue([PSCustomObject]@{ Category = $orderedCategories[$i]; Index = ($i + 1) })
                        }
                        $running = New-Object System.Collections.Generic.List[object]
                        $completedCount = 0

                        try {
                            while ($pending.Count -gt 0 -or $running.Count -gt 0) {
                                if ($Hash.CancelRequested) {
                                    foreach ($r in $running) { try { $r.PS.BeginStop($null, $null) | Out-Null } catch {} }
                                    throw 'Operation cancelled by user.'
                                }

                                while ($pending.Count -gt 0 -and $running.Count -lt $workerCount) {
                                    $next = $pending.Dequeue()
                                    $subPs = [PowerShell]::Create().AddScript($runSingleBackupCategory).AddArgument($next.Category).AddArgument($next.Index).AddArgument($totalCategories).AddArgument($backupDir).AddArgument($cfg).AddArgument($payload).AddArgument($isDryRun).AddArgument($Hash).AddArgument($false)
                                    $subPs.RunspacePool = $Hash.RunspacePool
                                    $subAsync = $subPs.BeginInvoke()
                                    $running.Add([PSCustomObject]@{ Category = $next.Category; PS = $subPs; Async = $subAsync })
                                }

                                $activeNames = @($running | ForEach-Object { $_.Category }) -join ', '
                                $Hash.StatusMsg = "Backing up ($completedCount/$totalCategories done, active: $activeNames)"
                                $Hash.Progress = [int][Math]::Floor(($completedCount * 100.0) / $totalCategories)

                                $finishedNow = @($running | Where-Object { $_.Async.IsCompleted })
                                foreach ($fin in $finishedNow) {
                                    $out = $fin.PS.EndInvoke($fin.Async)
                                    $results[$fin.Category] = if ($out -and $out.Count -gt 0) { $out[-1] } else { $null }
                                    try { $fin.PS.Dispose() } catch {}
                                    [void]$running.Remove($fin)
                                    $completedCount++
                                }

                                if ($running.Count -gt 0 -and $finishedNow.Count -eq 0) {
                                    Start-Sleep -Milliseconds 120
                                }
                            }
                            $Hash.Progress = 100
                        }
                        finally {
                            foreach ($r in $running) {
                                try { $r.PS.BeginStop($null, $null) | Out-Null } catch {}
                                try { $r.PS.Dispose() } catch {}
                            }
                        }
                    }
                    else {
                        for ($i = 0; $i -lt $totalCategories; $i++) {
                            $cat = $orderedCategories[$i]
                            $Hash.StatusMsg = "[$($i + 1)/$totalCategories] $cat..."
                            $results[$cat] = & $runSingleBackupCategory $cat ($i + 1) $totalCategories $backupDir $cfg $payload $isDryRun $Hash $true
                        }
                    }

                    if (-not $isDryRun) {
                        $manifest = [ordered]@{
                            schemaVersion      = 1
                            createdAt          = (Get-Date -Format 'o')
                            source             = $ctx
                            categories         = @($orderedCategories)
                            encryptedSensitive = ($null -ne $payload.EncryptionPassword)
                            results            = $results
                        }
                        Write-BackupManifest -BackupDir $backupDir -ManifestData $manifest | Out-Null
                        $totalElapsed = (Get-Date) - $workflowStart
                        Write-WBLog ("Backup completed successfully in {0}: {1}" -f (Format-Duration -Seconds $totalElapsed.TotalSeconds), $backupDir) -Level OK
                    }
                    else {
                        Write-WBLog '[DryRun] Dry-run backup complete. No files were written.' -Level DRYRUN
                    }

                    $Hash.Result = [PSCustomObject]@{ Success = $true; BackupDir = $backupDir; DryRun = $isDryRun }
                }
                finally {
                    Reset-WBLogFile
                    $Hash.WBLogFilePath = $null
                    $Hash.ActiveChildPid = $null
                }
            }

            'WinBackup_Restore' {
                $script:WBSyncHash = $Hash
                $Hash.CancelRequested = $false
                $Hash.ActiveChildPid = $null
                $payload = $Query
                try {
                    $workerCount = if ($payload.PSObject.Properties['ParallelWorkers'] -and $payload.ParallelWorkers -ge 1) { [Math]::Min(3, [int]$payload.ParallelWorkers) } else { 2 }
                    $cfg = Get-WinBackupDefaultConfig
                    $cfg.robocopyThreads = [Math]::Max(2, [int][Math]::Floor(8 / $workerCount))

                    $targetDir = $payload.BackupDir
                    $isDryRun = [bool]$payload.DryRun
                    $policy = [string]$payload.ConflictPolicy

                    if (-not (Test-Path -LiteralPath $targetDir)) {
                        throw "Backup folder not found: $targetDir"
                    }

                    $manifest = Read-BackupManifest -BackupDir $targetDir
                    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
                    $preRestoreRoot = ''
                    if ($policy -eq 'BackupBeforeOverwrite') {
                        $preRestoreRoot = Join-Path -Path $env:USERPROFILE -ChildPath ("WinBackup_PreRestore_$stamp")
                    }

                    if (-not $isDryRun) {
                        $logPath = Join-Path -Path $targetDir -ChildPath ("restore_$stamp.log")
                        Initialize-WBLogFile -Path $logPath
                        $Hash.WBLogFilePath = $logPath
                    }

                    Write-WBLog "Starting WinBackup Restore ($(if ($isDryRun) { 'DRY-RUN' } else { 'LIVE' }), Workers: $workerCount, Robocopy /MT:$($cfg.robocopyThreads))" -Level INFO
                    Write-WBLog "Backup Source: $targetDir (from $($manifest.source.ComputerName) / $($manifest.source.UserName) at $($manifest.createdAt))" -Level INFO
                    Write-WBLog "Categories: $($payload.Categories -join ', ') | Conflict Policy: $policy" -Level INFO
                    if (-not (Test-WBIsAdmin)) {
                        Write-WBLog 'Not running as Administrator. Wi-Fi profile import and winget installs may require elevation.' -Level WARN
                    }

                    $allOrder = @('UserData', 'AppData', 'BrowserData', 'Credentials', 'WifiProfiles', 'InstalledApps')
                    $orderedCategories = @($allOrder | Where-Object { $payload.Categories -contains $_ })
                    $totalCategories = $orderedCategories.Count

                    $runSingleRestoreCategory = {
                        param($category, $catIdx, $totCats, $targetDir, $cfg, $manifest, $payload, $policy, $preRestoreRoot, $isDryRun, $sharedHash, $reportProgress)
                        $script:WBSyncHash = $sharedHash
                        Test-WBCancelled
                        $activity = "[$catIdx/$totCats] Restore $category"
                        Write-WBLog "--- Category $catIdx of ${totCats}: $category ---" -Level INFO
                        switch ($category) {
                            'UserData' {
                                Restore-UserData -BackupDir $targetDir -Config $cfg `
                                    -SelectedFolders $payload.SelectedFolders `
                                    -SelectedDotfiles $payload.SelectedDotfiles `
                                    -ConflictPolicy $policy -PreRestoreRoot $preRestoreRoot `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'AppData' {
                                Restore-AppData -BackupDir $targetDir -Config $cfg `
                                    -SelectedScopes $payload.SelectedAppDataScopes `
                                    -SelectedAppDataItems $payload.SelectedAppDataItems `
                                    -ConflictPolicy $policy -PreRestoreRoot $preRestoreRoot `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'BrowserData' {
                                Restore-BrowserData -BackupDir $targetDir -Config $cfg -Manifest $manifest `
                                    -SelectedBrowsers $payload.SelectedBrowsers `
                                    -CloseRunningBrowsers:([bool]$payload.CloseRunningBrowsers) `
                                    -ConflictPolicy $policy -PreRestoreRoot $preRestoreRoot `
                                    -DryRun:$isDryRun -ShowProgress:($reportProgress -and -not $isDryRun) -Activity $activity
                            }
                            'Credentials' {
                                Restore-WindowsCredentials -BackupDir $targetDir `
                                    -EncryptionPassword $payload.EncryptionPassword `
                                    -ConflictPolicy $policy -DryRun:$isDryRun
                            }
                            'WifiProfiles' {
                                Restore-WifiProfiles -BackupDir $targetDir `
                                    -EncryptionPassword $payload.EncryptionPassword -DryRun:$isDryRun
                            }
                            'InstalledApps' {
                                Restore-InstalledApps -BackupDir $targetDir -DryRun:$isDryRun
                            }
                        }
                    }

                    if ($workerCount -gt 1 -and $totalCategories -gt 1 -and $Hash.RunspacePool) {
                        $pending = New-Object System.Collections.Queue
                        for ($i = 0; $i -lt $totalCategories; $i++) {
                            $pending.Enqueue([PSCustomObject]@{ Category = $orderedCategories[$i]; Index = ($i + 1) })
                        }
                        $running = New-Object System.Collections.Generic.List[object]
                        $completedCount = 0

                        try {
                            while ($pending.Count -gt 0 -or $running.Count -gt 0) {
                                if ($Hash.CancelRequested) {
                                    foreach ($r in $running) { try { $r.PS.BeginStop($null, $null) | Out-Null } catch {} }
                                    throw 'Operation cancelled by user.'
                                }

                                while ($pending.Count -gt 0 -and $running.Count -lt $workerCount) {
                                    $next = $pending.Dequeue()
                                    $subPs = [PowerShell]::Create().AddScript($runSingleRestoreCategory).AddArgument($next.Category).AddArgument($next.Index).AddArgument($totalCategories).AddArgument($targetDir).AddArgument($cfg).AddArgument($manifest).AddArgument($payload).AddArgument($policy).AddArgument($preRestoreRoot).AddArgument($isDryRun).AddArgument($Hash).AddArgument($false)
                                    $subPs.RunspacePool = $Hash.RunspacePool
                                    $subAsync = $subPs.BeginInvoke()
                                    $running.Add([PSCustomObject]@{ Category = $next.Category; PS = $subPs; Async = $subAsync })
                                }

                                $activeNames = @($running | ForEach-Object { $_.Category }) -join ', '
                                $Hash.StatusMsg = "Restoring ($completedCount/$totalCategories done, active: $activeNames)"
                                $Hash.Progress = [int][Math]::Floor(($completedCount * 100.0) / $totalCategories)

                                $finishedNow = @($running | Where-Object { $_.Async.IsCompleted })
                                foreach ($fin in $finishedNow) {
                                    $null = $fin.PS.EndInvoke($fin.Async)
                                    try { $fin.PS.Dispose() } catch {}
                                    [void]$running.Remove($fin)
                                    $completedCount++
                                }

                                if ($running.Count -gt 0 -and $finishedNow.Count -eq 0) {
                                    Start-Sleep -Milliseconds 120
                                }
                            }
                            $Hash.Progress = 100
                        }
                        finally {
                            foreach ($r in $running) {
                                try { $r.PS.BeginStop($null, $null) | Out-Null } catch {}
                                try { $r.PS.Dispose() } catch {}
                            }
                        }
                    }
                    else {
                        for ($i = 0; $i -lt $totalCategories; $i++) {
                            $cat = $orderedCategories[$i]
                            $Hash.StatusMsg = "[$($i + 1)/$totalCategories] Restore $cat..."
                            & $runSingleRestoreCategory $cat ($i + 1) $totalCategories $targetDir $cfg $manifest $payload $policy $preRestoreRoot $isDryRun $Hash $true
                        }
                    }

                    if ($preRestoreRoot -and (Test-Path -LiteralPath $preRestoreRoot)) {
                        Write-WBLog "Pre-restore backups of overwritten files were saved to: $preRestoreRoot" -Level INFO
                    }

                    Write-WBLog "Restore workflow finished ($(if ($isDryRun) { 'DRY-RUN' } else { 'LIVE' }))." -Level OK
                    $Hash.Result = [PSCustomObject]@{ Success = $true; BackupDir = $targetDir; DryRun = $isDryRun; PreRestoreRoot = $preRestoreRoot }
                }
                finally {
                    Reset-WBLogFile
                    $Hash.WBLogFilePath = $null
                    $Hash.ActiveChildPid = $null
                }
            }

            'WinBackup_Verify' {
                $script:WBSyncHash = $Hash
                $Hash.CancelRequested = $false
                $Hash.ActiveChildPid = $null
                $payload = $Query
                try {
                    $vRes = Invoke-WinBackupVerify -BackupDir $payload.BackupDir -EncryptionPassword $payload.EncryptionPassword
                    $Hash.Result = $vRes
                }
                finally {
                    Reset-WBLogFile
                    $Hash.ActiveChildPid = $null
                }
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

function Stop-WinToolsJob {
    param([Parameter(Mandatory = $true)]$Job)

    if (-not $Job -or $Job.Stopping) { return }
    $Job.Stopping = $true
    $Job.Hash.CancelRequested = $true
    $Job.Hash.StatusMsg = "Stopping $($Job.Action)..."
    if ($Job.StopButton) { $Job.StopButton.IsEnabled = $false }

    if ($Job.Hash.ActiveChildPids) {
        foreach ($pidKey in @($Job.Hash.ActiveChildPids.Keys)) {
            try { Stop-Process -Id $pidKey -Force -ErrorAction SilentlyContinue } catch {}
        }
    }
    if ($Job.Hash.ActiveChildPid) {
        try { Stop-Process -Id $Job.Hash.ActiveChildPid -Force -ErrorAction SilentlyContinue } catch {}
    }

    try { $Job.PS.BeginStop($null, $null) | Out-Null } catch {}

    # Terminate winget only if no other active job is also using winget
    if ($Job.Action -in @('Search', 'Installed', 'Install', 'Uninstall', 'Update', 'ShowDetails', 'UtilWingetRepair', 'WinBackup_Run', 'WinBackup_Restore')) {
        $otherWinget = @($script:ActiveJobs | Where-Object {
            $_.JobId -ne $Job.JobId -and -not $_.Stopping -and $_.Action -in @('Search', 'Installed', 'Install', 'Uninstall', 'Update', 'ShowDetails', 'UtilWingetRepair', 'WinBackup_Run', 'WinBackup_Restore')
        })
        if ($otherWinget.Count -eq 0) {
            Get-Process -Name winget -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-ActiveTaskRow {
    param([Parameter(Mandatory = $true)]$Job)

    $row = New-Object System.Windows.Controls.DockPanel
    $row.Margin = New-Object System.Windows.Thickness(0, 2, 0, 2)

    $stopBtn = New-Object System.Windows.Controls.Button
    $stopBtn.Content = 'Stop'
    $stopBtn.Padding = New-Object System.Windows.Thickness(10, 1, 10, 1)
    $stopBtn.FontSize = 11
    $stopBtn.FontWeight = 'Bold'
    $stopBtn.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#CC3333'))
    $stopBtn.Foreground = [System.Windows.Media.Brushes]::White
    $stopBtn.Margin = New-Object System.Windows.Thickness(8, 0, 0, 0)
    [System.Windows.Controls.DockPanel]::SetDock($stopBtn, 'Right')

    $pbar = New-Object System.Windows.Controls.ProgressBar
    $pbar.Width = 110
    $pbar.Height = 12
    $pbar.IsIndeterminate = $true
    $pbar.Margin = New-Object System.Windows.Thickness(8, 0, 0, 0)
    $pbar.VerticalAlignment = 'Center'
    [System.Windows.Controls.DockPanel]::SetDock($pbar, 'Right')

    $lbl = New-Object System.Windows.Controls.TextBlock
    $lbl.Text = "[#$($Job.JobId)] $($Job.Hash.StatusMsg)"
    $lbl.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#D4D4D4'))
    $lbl.FontSize = 11
    $lbl.VerticalAlignment = 'Center'
    $lbl.TextTrimming = 'CharacterEllipsis'

    $row.Children.Add($stopBtn) | Out-Null
    $row.Children.Add($pbar) | Out-Null
    $row.Children.Add($lbl) | Out-Null

    $jobRef = $Job
    $stopBtn.Add_Click({
        Stop-WinToolsJob -Job $jobRef
    }.GetNewClosure())

    $Job.UiRow = $row
    $Job.UiLabel = $lbl
    $Job.UiProgress = $pbar
    $Job.StopButton = $stopBtn
    $ActiveTasksPanel.Children.Add($row) | Out-Null
}

function Update-ActiveTasksUi {
    $count = $script:ActiveJobs.Count
    if ($count -eq 0) {
        $ActiveTasksBorder.Visibility = 'Collapsed'
        $JobProgress.IsIndeterminate = $false
        $JobProgress.Visibility = 'Hidden'
        $StopJobBtn.Visibility = 'Hidden'
        return
    }

    $StopJobBtn.Visibility = 'Visible'
    $StopJobBtn.IsEnabled = $true

    if ($count -eq 1) {
        $ActiveTasksBorder.Visibility = 'Collapsed'
        $StopJobBtn.Content = 'Stop'
        $j = $script:ActiveJobs[0]
        $JobProgress.Visibility = 'Visible'
        if ($null -ne $j.Hash.Progress) {
            if ($JobProgress.IsIndeterminate) { $JobProgress.IsIndeterminate = $false }
            $pct = [math]::Min(100, [math]::Max(0, [int]$j.Hash.Progress))
            $JobProgress.Value = $pct
            $StatusText.Text = "$($j.Hash.StatusMsg) - $pct%"
        } else {
            $JobProgress.IsIndeterminate = $true
            $StatusText.Text = $j.Hash.StatusMsg
        }
    } else {
        $ActiveTasksBorder.Visibility = 'Visible'
        $StopJobBtn.Content = "Stop All ($count)"
        $JobProgress.Visibility = 'Visible'
        $JobProgress.IsIndeterminate = $true
        $names = @($script:ActiveJobs | ForEach-Object { "#$($_.JobId) $($_.Action)" }) -join ', '
        $StatusText.Text = "$count tasks running in parallel ($names)"
    }

    foreach ($j in $script:ActiveJobs) {
        if ($j.UiLabel) {
            if ($null -ne $j.Hash.Progress) {
                $pct = [math]::Min(100, [math]::Max(0, [int]$j.Hash.Progress))
                $j.UiProgress.IsIndeterminate = $false
                $j.UiProgress.Value = $pct
                $j.UiLabel.Text = "[#$($j.JobId)] $($j.Hash.StatusMsg) - $pct%"
            } else {
                $j.UiProgress.IsIndeterminate = $true
                $j.UiLabel.Text = "[#$($j.JobId)] $($j.Hash.StatusMsg)"
            }
        }
    }
}

function Start-WingetJob($Action, $Query, $Id, $StatusMsg, $IsAdmin = $false, $CreateRestore = $false, $Manager = "Winget") {
    # Check conflict-group safety policy instead of blocking all tasks globally
    $check = Test-CanStartJob -Action $Action -ActiveJobs $script:ActiveJobs.ToArray()
    if (-not $check.Allowed) {
        $blocker = $check.BlockingJob
        [System.Windows.MessageBox]::Show(
            "Cannot start '$Action' right now because '[#$($blocker.JobId)] $($blocker.Action)' is already running in the '$($check.Group)' group.`n`nIndependent tasks (like Search or Backup/Verify) can still run in parallel. Wait for the conflicting task to finish or click Stop.",
            "Conflicting Task in Progress",
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Warning
        ) | Out-Null
        return
    }

    if ($null -eq $script:runspacePool -or $script:runspacePool.RunspacePoolStateInfo.State -ne 'Opened') {
        try { if ($script:runspacePool) { $script:runspacePool.Close(); $script:runspacePool.Dispose() } } catch {}
        $script:runspacePool = New-WorkerRunspacePool -MaxRunspaces 8
    }

    $jobId = $script:NextJobId
    $script:NextJobId++

    # Only clear the live console log when starting fresh with no other jobs running
    if ($script:ActiveJobs.Count -eq 0) {
        $script:LastLogWasProgress = $false
        $script:LogBuffer.Clear()
        $LogTextBox.Clear()
        $dummy = [string]::Empty
        while ($syncHash.LogQueue.TryDequeue([ref]$dummy)) {}
    } else {
        $syncHash.LogQueue.Enqueue("`r`n--- [#$jobId $Action] Started in parallel ---")
    }

    # Auto-expand the log panel if we are making system changes
    if ($Action -in @('Install', 'Uninstall', 'Update', 'UtilSystemScan', 'UtilResetWU', 'UtilRestorePoint', 'UtilLongPath', 'UtilDisableLongPath', 'UtilResetNet', 'UtilSMB', 'UtilDisableSMB', 'UtilFileSharing', 'UtilDisableFileSharing', 'UtilHibernateOn', 'UtilHibernateOff', 'UtilFastStartupOn', 'UtilFastStartupOff', 'UtilDriverUpdate', 'UtilSDIO', 'UtilWingetRepair', 'UtilStoreRepair', 'UtilDiskCleanup', 'UtilIconCache', 'UtilClearLogs', 'ApplyOptimizations', 'UtilExportODBC', 'UtilImportODBC', 'WinBackup_Run', 'WinBackup_Restore', 'WinBackup_Verify')) {
        $LogExpander.IsExpanded = $true
    }

    $jobHash = [hashtable]::Synchronized(@{
        JobId           = $jobId
        JobPrefix       = "[#$jobId]"
        Action          = $Action
        ConflictGroup   = $check.Group
        StatusMsg       = $StatusMsg
        Progress        = $null
        Result          = $null
        CancelRequested = $false
        ActiveChildPid  = $null
        ActiveChildPids = [System.Collections.Concurrent.ConcurrentDictionary[int, bool]]::new()
        LogQueue        = $syncHash.LogQueue
        AppPath         = $syncHash.AppPath
        RunspacePool    = $script:runspacePool
        TargetApps      = $syncHash.TargetApps
        WBLogLock       = [object]::new()
        WBLogFilePath   = $null
    })

    $ps = [PowerShell]::Create().AddScript($bgJobBlock).AddArgument($Action).AddArgument($Query).AddArgument($Id).AddArgument($jobHash).AddArgument($IsAdmin).AddArgument($CreateRestore).AddArgument($Manager)
    $ps.RunspacePool = $script:runspacePool
    $asyncRes = $ps.BeginInvoke()

    $jobObj = [PSCustomObject]@{
        JobId         = $jobId
        Action        = $Action
        ConflictGroup = $check.Group
        PS            = $ps
        AsyncResult   = $asyncRes
        Hash          = $jobHash
        Stopping      = $false
        UiRow         = $null
        UiLabel       = $null
        UiProgress    = $null
        StopButton    = $null
    }

    $script:ActiveJobs.Add($jobObj)
    New-ActiveTaskRow -Job $jobObj
    Update-ActiveTasksUi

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

    if ($script:ActiveJobs.Count -eq 0) { return }

    $completedJobs = @($script:ActiveJobs | Where-Object { $_.AsyncResult -ne $null -and $_.AsyncResult.IsCompleted })

    foreach ($job in $completedJobs) {
        try {
            $job.PS.EndInvoke($job.AsyncResult)
        } catch {
            $job.Hash.Result = "Error: Operation was cancelled by the user."
        }

        try { $job.PS.Dispose() } catch {}
        if ($job.UiRow) {
            try { $ActiveTasksPanel.Children.Remove($job.UiRow) } catch {}
        }
        [void]$script:ActiveJobs.Remove($job)

        $res = $job.Hash.Result
        $action = $job.Action
        $targetApps = $job.Hash.TargetApps

        if ($res -is [string] -and $res -match "^Error") {
            $StatusText.Text = "[#$($job.JobId)] Operation failed: $res"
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
                    if ($targetApps) {
                        foreach ($app in $targetApps) {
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
                }
                'Update' {
                    $StatusText.Text = "Update finished."
                    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg "Refreshing installed packages..."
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
                'UtilHibernateOn' { $StatusText.Text = "Hibernation enabled." }
                'UtilHibernateOff' { $StatusText.Text = "Hibernation disabled." }
                'UtilFastStartupOn' { $StatusText.Text = "Fast Startup enabled." }
                'UtilFastStartupOff' { $StatusText.Text = "Fast Startup disabled." }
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
                'WinBackup_Run' {
                    if ($res -and $res.DryRun) {
                        $StatusText.Text = "Backup Dry-Run preview finished (no files written)."
                    } elseif ($res -and $res.BackupDir) {
                        $StatusText.Text = "Backup completed: $($res.BackupDir)"
                        $script:InModalDialog = $true
                        try {
                            [System.Windows.MessageBox]::Show("Backup completed successfully!`n`nSaved to:`n$($res.BackupDir)", "Backup Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
                        } finally { $script:InModalDialog = $false }
                    } else {
                        $StatusText.Text = "Backup finished."
                    }
                }
                'WinBackup_Restore' {
                    if ($res -and $res.DryRun) {
                        $StatusText.Text = "Restore Dry-Run preview finished (no files modified)."
                    } else {
                        $StatusText.Text = "Restore completed successfully."
                        $extra = if ($res -and $res.PreRestoreRoot -and (Test-Path -LiteralPath $res.PreRestoreRoot)) { "`n`nPre-restore copies saved to:`n$($res.PreRestoreRoot)" } else { "" }
                        $script:InModalDialog = $true
                        try {
                            [System.Windows.MessageBox]::Show("Restore workflow finished! Check the Live Console Log for details.$extra", "Restore Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
                        } finally { $script:InModalDialog = $false }
                    }
                }
                'WinBackup_Verify' {
                    if ($res -and $res.Success) {
                        $StatusText.Text = "Backup verification passed."
                        $script:InModalDialog = $true
                        try {
                            [System.Windows.MessageBox]::Show("Backup verification passed! See the Live Console Log for details.", "Verify Backup", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
                        } finally { $script:InModalDialog = $false }
                    } else {
                        $StatusText.Text = "Backup verification found issues (see log)."
                        $script:InModalDialog = $true
                        try {
                            [System.Windows.MessageBox]::Show("Backup verification detected one or more failures (for example, wrong encryption password). Check the Live Console Log for details.", "Verify Backup", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
                        } finally { $script:InModalDialog = $false }
                    }
                }
            }
        }

        if ($action -in @('UtilHibernateOn', 'UtilHibernateOff', 'UtilFastStartupOn', 'UtilFastStartupOff')) {
            Update-PowerToggles
        }
    }

    Update-ActiveTasksUi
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
    if ($script:ActiveJobs.Count -gt 0) {
        $StatusText.Text = "Stopping active task(s)..."
        $StopJobBtn.IsEnabled = $false
        foreach ($j in @($script:ActiveJobs)) {
            Stop-WinToolsJob -Job $j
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

$ChkHibernate.Add_Click({
    if ($script:IsJobRunning) { Update-PowerToggles; $StatusText.Text = "Another task is already running. Wait for it to finish before changing power settings."; return }
    if ($ChkHibernate.IsChecked -eq $true) {
        $msgResult = [System.Windows.MessageBox]::Show("Enable hibernation?`n`nWindows will create C:\hiberfil.sys (roughly 40% of installed RAM) and add 'Hibernate' and 'Fast Startup' to Power Options.`n`nContinue?", "Enable Hibernate", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
        if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilHibernateOn" -Query "" -Id "" -StatusMsg "Enabling hibernation..." } else { Update-PowerToggles }
    } else {
        $msgResult = [System.Windows.MessageBox]::Show("Disable hibernation?`n`nThis deletes C:\hiberfil.sys, frees the disk space, and also turns off Fast Startup and the 'Hibernate' option in the power menu.`n`nContinue?", "Disable Hibernate", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
        if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilHibernateOff" -Query "" -Id "" -StatusMsg "Disabling hibernation..." } else { Update-PowerToggles }
    }
})

$ChkFastStartup.Add_Click({
    if ($script:IsJobRunning) { Update-PowerToggles; $StatusText.Text = "Another task is already running. Wait for it to finish before changing power settings."; return }
    if ($ChkFastStartup.IsChecked -eq $true) {
        $msgResult = [System.Windows.MessageBox]::Show("Enable Fast Startup?`n`nWindows will hibernate the kernel session when you shut down, so the next boot is faster. Restart still performs a full boot.`n`nContinue?", "Enable Fast Startup", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
        if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilFastStartupOn" -Query "" -Id "" -StatusMsg "Enabling Fast Startup..." } else { Update-PowerToggles }
    } else {
        $msgResult = [System.Windows.MessageBox]::Show("Disable Fast Startup?`n`n'Shut down' will perform a full shutdown again. Hibernation stays available.`n`nContinue?", "Disable Fast Startup", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
        if ($msgResult -eq 'Yes') { Start-WingetJob -Action "UtilFastStartupOff" -Query "" -Id "" -StatusMsg "Disabling Fast Startup..." } else { Update-PowerToggles }
    }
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
    $msgResult = [System.Windows.MessageBox]::Show("This will launch Snappy Driver Installer Origin (SDIO).`n`nIf this is your first time, it will automatically download the tool and extract it to an 'SDIO' folder inside your Downloads folder.`n`nContinue?", "Snappy Driver Installer", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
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

#region Backup & Restore UI Logic

$script:BackupFolderCheckboxes       = @()
$script:BackupDotfileCheckboxes      = @()
$script:BackupAppDataCheckboxes      = @()
$script:BackupAppDataScopeCheckboxes = @{}
$script:BackupBrowserCheckboxes      = @()
$script:SyncingBackupChecks     = $false
$script:CurrentRestoreSummary   = $null
$script:RestoreControlMap       = $null
$script:SyncingRestoreChecks    = $false

function Split-ExclusionInput {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    return @($Text -split "[,;`r`n]+" | ForEach-Object { $_.Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

function Show-WinBackupPasswordDialog {
    param(
        [string]$Title = 'Encryption Password',
        [string]$Prompt = 'Enter encryption password for sensitive data (Wi-Fi & Credentials):',
        [switch]$Confirm
    )

    $script:InModalDialog = $true
    try {
        $dlg = New-Object System.Windows.Window
        $dlg.Title = $Title
        $dlg.Width = 430
        $dlg.SizeToContent = 'Height'
        $dlg.WindowStartupLocation = 'CenterOwner'
        $dlg.Owner = $Window
        $dlg.ResizeMode = 'NoResize'
        $dlg.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#1E1E1E'))
        $dlg.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#D4D4D4'))

        $root = New-Object System.Windows.Controls.StackPanel
        $root.Margin = New-Object System.Windows.Thickness(16)

        $lbl = New-Object System.Windows.Controls.TextBlock
        $lbl.Text = $Prompt
        $lbl.TextWrapping = 'Wrap'
        $lbl.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
        $root.Children.Add($lbl) | Out-Null

        $pb1 = New-Object System.Windows.Controls.PasswordBox
        $pb1.Padding = New-Object System.Windows.Thickness(6, 4, 6, 4)
        $pb1.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
        $pb1.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#2D2D30'))
        $pb1.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#FFFFFF'))
        $pb1.BorderBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#3F3F46'))
        $root.Children.Add($pb1) | Out-Null

        $pb2 = $null
        if ($Confirm) {
            $lbl2 = New-Object System.Windows.Controls.TextBlock
            $lbl2.Text = 'Confirm encryption password:'
            $lbl2.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6)
            $root.Children.Add($lbl2) | Out-Null

            $pb2 = New-Object System.Windows.Controls.PasswordBox
            $pb2.Padding = New-Object System.Windows.Thickness(6, 4, 6, 4)
            $pb2.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
            $pb2.Background = $pb1.Background
            $pb2.Foreground = $pb1.Foreground
            $pb2.BorderBrush = $pb1.BorderBrush
            $root.Children.Add($pb2) | Out-Null
        }

        $errTxt = New-Object System.Windows.Controls.TextBlock
        $errTxt.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#FF6B6B'))
        $errTxt.FontSize = 11
        $errTxt.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8)
        $errTxt.Visibility = 'Collapsed'
        $root.Children.Add($errTxt) | Out-Null

        $btnPanel = New-Object System.Windows.Controls.StackPanel
        $btnPanel.Orientation = 'Horizontal'
        $btnPanel.HorizontalAlignment = 'Right'

        $okBtn = New-Object System.Windows.Controls.Button
        $okBtn.Content = 'OK'
        $okBtn.IsDefault = $true
        $okBtn.Width = 85
        $okBtn.Padding = New-Object System.Windows.Thickness(10, 5, 10, 5)
        $okBtn.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $okBtn.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#007ACC'))
        $okBtn.Foreground = [System.Windows.Media.Brushes]::White
        $okBtn.FontWeight = 'SemiBold'

        $cancelBtn = New-Object System.Windows.Controls.Button
        $cancelBtn.Content = 'Cancel'
        $cancelBtn.IsCancel = $true
        $cancelBtn.Width = 85
        $cancelBtn.Padding = New-Object System.Windows.Thickness(10, 5, 10, 5)
        $cancelBtn.Background = $pb1.Background
        $cancelBtn.Foreground = $dlg.Foreground

        $btnPanel.Children.Add($okBtn) | Out-Null
        $btnPanel.Children.Add($cancelBtn) | Out-Null
        $root.Children.Add($btnPanel) | Out-Null

        $dlg.Content = $root

        $script:WBPwResult = $null
        $okBtn.Add_Click({
            if ([string]::IsNullOrEmpty($pb1.Password)) {
                $errTxt.Text = 'Password cannot be empty.'
                $errTxt.Visibility = 'Visible'
                return
            }
            if ($Confirm -and ($pb1.Password -cne $pb2.Password)) {
                $errTxt.Text = 'Passwords do not match. Please try again.'
                $errTxt.Visibility = 'Visible'
                return
            }
            $script:WBPwResult = $pb1.SecurePassword.Copy()
            $dlg.DialogResult = $true
            $dlg.Close()
        })

        $dlg.Add_Loaded({ $pb1.Focus() | Out-Null })
        $shown = $dlg.ShowDialog()
        if ($shown -eq $true) { return $script:WBPwResult }
        return $null
    }
    finally {
        $script:InModalDialog = $false
    }
}

function Show-RunningBrowsersDialog {
    param([string[]]$RunningProcesses)

    $script:InModalDialog = $true
    try {
        $dlg = New-Object System.Windows.Window
        $dlg.Title = 'Running Browsers Detected'
        $dlg.Width = 460
        $dlg.SizeToContent = 'Height'
        $dlg.WindowStartupLocation = 'CenterOwner'
        $dlg.Owner = $Window
        $dlg.ResizeMode = 'NoResize'
        $dlg.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#1E1E1E'))
        $dlg.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#D4D4D4'))

        $root = New-Object System.Windows.Controls.StackPanel
        $root.Margin = New-Object System.Windows.Thickness(16)

        $msg = New-Object System.Windows.Controls.TextBlock
        $msg.Text = "The following browser process(es) are currently running:`n`n  $($RunningProcesses -join ', ')`n`nOpen browsers lock SQLite databases (bookmarks, history, logins). Close them now for a clean copy?"
        $msg.TextWrapping = 'Wrap'
        $msg.Margin = New-Object System.Windows.Thickness(0, 0, 0, 14)
        $root.Children.Add($msg) | Out-Null

        $btnPanel = New-Object System.Windows.Controls.StackPanel
        $btnPanel.Orientation = 'Horizontal'
        $btnPanel.HorizontalAlignment = 'Right'

        $script:WBBrowserChoice = 'Cancel'

        $closeBtn = New-Object System.Windows.Controls.Button
        $closeBtn.Content = 'Close Browsers & Continue'
        $closeBtn.Padding = New-Object System.Windows.Thickness(12, 6, 12, 6)
        $closeBtn.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $closeBtn.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#007ACC'))
        $closeBtn.Foreground = [System.Windows.Media.Brushes]::White
        $closeBtn.FontWeight = 'SemiBold'
        $closeBtn.Add_Click({ $script:WBBrowserChoice = 'Close'; $dlg.DialogResult = $true; $dlg.Close() })

        $contBtn = New-Object System.Windows.Controls.Button
        $contBtn.Content = 'Continue Anyway'
        $contBtn.Padding = New-Object System.Windows.Thickness(12, 6, 12, 6)
        $contBtn.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $contBtn.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#2D2D30'))
        $contBtn.Foreground = $dlg.Foreground
        $contBtn.Add_Click({ $script:WBBrowserChoice = 'Continue'; $dlg.DialogResult = $true; $dlg.Close() })

        $cancelBtn = New-Object System.Windows.Controls.Button
        $cancelBtn.Content = 'Cancel'
        $cancelBtn.IsCancel = $true
        $cancelBtn.Padding = New-Object System.Windows.Thickness(12, 6, 12, 6)
        $cancelBtn.Background = $contBtn.Background
        $cancelBtn.Foreground = $dlg.Foreground
        $cancelBtn.Add_Click({ $script:WBBrowserChoice = 'Cancel'; $dlg.Close() })

        $btnPanel.Children.Add($closeBtn) | Out-Null
        $btnPanel.Children.Add($contBtn) | Out-Null
        $btnPanel.Children.Add($cancelBtn) | Out-Null
        $root.Children.Add($btnPanel) | Out-Null

        $dlg.Content = $root
        $dlg.ShowDialog() | Out-Null
        return $script:WBBrowserChoice
    }
    finally {
        $script:InModalDialog = $false
    }
}

function New-WBSubCheckBox {
    param(
        [string]$Label,
        [string]$TagValue,
        [bool]$Checked = $true,
        [bool]$Available = $true,
        [string]$ToolTipText = ''
    )
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.Content = if ($Available) { $Label } else { "$Label (not found)" }
    $cb.Tag = $TagValue
    $cb.IsChecked = ($Checked -and $Available)
    $cb.IsEnabled = $Available
    $cb.Margin = New-Object System.Windows.Thickness(0, 2, 16, 4)
    $cb.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString($(if ($Available) { '#D4D4D4' } else { '#777777' })))
    if ($ToolTipText) { $cb.ToolTip = $ToolTipText }
    return $cb
}

function Populate-BackupItemsUi {
    $cfg = Get-WinBackupDefaultConfig

    # 1. UserData Known Folders
    $BackupUserFoldersPanel.Children.Clear()
    $script:BackupFolderCheckboxes = @()
    foreach ($folderName in $cfg.userFolders) {
        $resolved = Resolve-KnownFolderPath -FolderName $folderName
        $exists = Test-Path -LiteralPath $resolved
        $cb = New-WBSubCheckBox -Label $folderName -TagValue $folderName -Checked $exists -Available $exists -ToolTipText $resolved
        $cb.Add_Click({
            if ($script:SyncingBackupChecks) { return }
            $script:SyncingBackupChecks = $true
            try {
                $anyChecked = (@($script:BackupFolderCheckboxes + $script:BackupDotfileCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                $ChkBackupUserData.IsChecked = $anyChecked
            } finally { $script:SyncingBackupChecks = $false }
        })
        $BackupUserFoldersPanel.Children.Add($cb) | Out-Null
        $script:BackupFolderCheckboxes += $cb
    }

    # 2. UserData Dotfiles
    $BackupUserDotfilesPanel.Children.Clear()
    $script:BackupDotfileCheckboxes = @()
    foreach ($dotItem in $cfg.userDotfiles) {
        $fullPath = Join-Path -Path $env:USERPROFILE -ChildPath $dotItem
        $exists = Test-Path -LiteralPath $fullPath
        $cb = New-WBSubCheckBox -Label $dotItem -TagValue $dotItem -Checked $exists -Available $exists -ToolTipText $fullPath
        $cb.Add_Click({
            if ($script:SyncingBackupChecks) { return }
            $script:SyncingBackupChecks = $true
            try {
                $anyChecked = (@($script:BackupFolderCheckboxes + $script:BackupDotfileCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                $ChkBackupUserData.IsChecked = $anyChecked
            } finally { $script:SyncingBackupChecks = $false }
        })
        $BackupUserDotfilesPanel.Children.Add($cb) | Out-Null
        $script:BackupDotfileCheckboxes += $cb
    }

    # 3. AppData Detected Apps (grouped by Roaming, Local, LocalLow — all selected by default)
    $BackupAppDataScopesPanel.Children.Clear()
    $script:BackupAppDataCheckboxes = @()
    $script:BackupAppDataScopeCheckboxes = @{}
    $detectedAppData = @(Get-AppDataEntries -Config $cfg)

    function Update-BackupAppDataSummary {
        $total = $script:BackupAppDataCheckboxes.Count
        $checked = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count
        $BackupAppDataCountText.Text = "$checked / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    }

    foreach ($scope in $cfg.appDataScopes) {
        $scopeEntries = @($detectedAppData | Where-Object { $_.Scope -eq $scope })
        if ($scopeEntries.Count -eq 0) { continue }

        $scopeContainer = New-Object System.Windows.Controls.StackPanel
        $scopeContainer.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8)

        $scopeCb = New-Object System.Windows.Controls.CheckBox
        $scopeCb.Content = "$scope ($($scopeEntries.Count) folders)"
        $scopeCb.Tag = $scope
        $scopeCb.IsChecked = $true
        $scopeCb.FontWeight = 'SemiBold'
        $scopeCb.FontSize = 11
        $scopeCb.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#9CDCFE'))
        $scopeCb.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)
        $scopeContainer.Children.Add($scopeCb) | Out-Null
        $script:BackupAppDataScopeCheckboxes[$scope] = $scopeCb

        $wp = New-Object System.Windows.Controls.WrapPanel
        $wp.Margin = New-Object System.Windows.Thickness(16, 0, 0, 0)

        $scopeItemCbs = @()
        foreach ($entry in $scopeEntries) {
            $cb = New-WBSubCheckBox -Label $entry.Name -TagValue $entry.Key -Checked $true -Available $true -ToolTipText $entry.Path
            $wp.Children.Add($cb) | Out-Null
            $script:BackupAppDataCheckboxes += $cb
            $scopeItemCbs += $cb
        }

        $scopeCb.Add_Click({
            if ($script:SyncingBackupChecks) { return }
            $script:SyncingBackupChecks = $true
            try {
                $st = ($scopeCb.IsChecked -eq $true)
                foreach ($itemCb in $scopeItemCbs) {
                    if ($itemCb.Visibility -eq 'Visible') { $itemCb.IsChecked = $st }
                }
                $anyAll = (@($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                $ChkBackupAppData.IsChecked = $anyAll
                Update-BackupAppDataSummary
            } finally { $script:SyncingBackupChecks = $false }
        }.GetNewClosure())

        foreach ($itemCb in $scopeItemCbs) {
            $itemCb.Add_Click({
                if ($script:SyncingBackupChecks) { return }
                $script:SyncingBackupChecks = $true
                try {
                    $anyInScope = (@($scopeItemCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    $scopeCb.IsChecked = $anyInScope
                    $anyAll = (@($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    $ChkBackupAppData.IsChecked = $anyAll
                    Update-BackupAppDataSummary
                } finally { $script:SyncingBackupChecks = $false }
            }.GetNewClosure())
        }

        $scopeContainer.Children.Add($wp) | Out-Null
        $BackupAppDataScopesPanel.Children.Add($scopeContainer) | Out-Null
    }
    if ($script:BackupAppDataCheckboxes.Count -eq 0) {
        $ChkBackupAppData.IsChecked = $false
    }
    Update-BackupAppDataSummary

    # 4. Detected Browsers
    $BackupBrowsersPanel.Children.Clear()
    $script:BackupBrowserCheckboxes = @()
    $detectedBrowsers = @(Get-InstalledBrowserDefinitions | Where-Object { Test-Path -LiteralPath $_.Path })
    if ($detectedBrowsers.Count -eq 0) {
        $BackupNoBrowsersText.Visibility = 'Visible'
        $ChkBackupBrowserData.IsChecked = $false
    }
    else {
        $BackupNoBrowsersText.Visibility = 'Collapsed'
        foreach ($b in $detectedBrowsers) {
            $cb = New-WBSubCheckBox -Label "$($b.Name) ($($b.Engine))" -TagValue $b.Name -Checked $true -Available $true -ToolTipText $b.Path
            $cb.Add_Click({
                if ($script:SyncingBackupChecks) { return }
                $script:SyncingBackupChecks = $true
                try {
                    $anyChecked = (@($script:BackupBrowserCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    $ChkBackupBrowserData.IsChecked = $anyChecked
                } finally { $script:SyncingBackupChecks = $false }
            })
            $BackupBrowsersPanel.Children.Add($cb) | Out-Null
            $script:BackupBrowserCheckboxes += $cb
        }
    }
}

# Master <-> sub-item sync for Backup category checkboxes
$ChkBackupUserData.Add_Click({
    if ($script:SyncingBackupChecks) { return }
    $script:SyncingBackupChecks = $true
    try {
        $state = ($ChkBackupUserData.IsChecked -eq $true)
        foreach ($cb in ($script:BackupFolderCheckboxes + $script:BackupDotfileCheckboxes)) {
            if ($cb.IsEnabled) { $cb.IsChecked = $state }
        }
    } finally { $script:SyncingBackupChecks = $false }
})

$ChkBackupAppData.Add_Click({
    if ($script:SyncingBackupChecks) { return }
    $script:SyncingBackupChecks = $true
    try {
        $state = ($ChkBackupAppData.IsChecked -eq $true)
        foreach ($scb in $script:BackupAppDataScopeCheckboxes.Values) { $scb.IsChecked = $state }
        foreach ($cb in $script:BackupAppDataCheckboxes) {
            if ($cb.IsEnabled) { $cb.IsChecked = $state }
        }
        $total = $script:BackupAppDataCheckboxes.Count
        $checked = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count
        $BackupAppDataCountText.Text = "$checked / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    } finally { $script:SyncingBackupChecks = $false }
})

$BackupAppDataFilterBox.Add_TextChanged({
    $q = $BackupAppDataFilterBox.Text.Trim()
    foreach ($cb in $script:BackupAppDataCheckboxes) {
        if ([string]::IsNullOrWhiteSpace($q)) {
            $cb.Visibility = 'Visible'
        }
        else {
            $cb.Visibility = if (([string]$cb.Tag).IndexOf($q, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' }
        }
    }
})

$BackupAppDataAllBtn.Add_Click({
    $script:SyncingBackupChecks = $true
    try {
        foreach ($cb in $script:BackupAppDataCheckboxes) {
            if ($cb.Visibility -eq 'Visible' -and $cb.IsEnabled) { $cb.IsChecked = $true }
        }
        foreach ($sc in $script:BackupAppDataScopeCheckboxes.Keys) {
            $any = (@($script:BackupAppDataCheckboxes | Where-Object { ([string]$_.Tag).StartsWith("$sc\") -and $_.IsChecked -eq $true }).Count -gt 0)
            $script:BackupAppDataScopeCheckboxes[$sc].IsChecked = $any
        }
        $ChkBackupAppData.IsChecked = (@($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
        $total = $script:BackupAppDataCheckboxes.Count
        $checked = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count
        $BackupAppDataCountText.Text = "$checked / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    } finally { $script:SyncingBackupChecks = $false }
})

$BackupAppDataNoneBtn.Add_Click({
    $script:SyncingBackupChecks = $true
    try {
        foreach ($cb in $script:BackupAppDataCheckboxes) {
            if ($cb.Visibility -eq 'Visible') { $cb.IsChecked = $false }
        }
        foreach ($sc in $script:BackupAppDataScopeCheckboxes.Keys) {
            $any = (@($script:BackupAppDataCheckboxes | Where-Object { ([string]$_.Tag).StartsWith("$sc\") -and $_.IsChecked -eq $true }).Count -gt 0)
            $script:BackupAppDataScopeCheckboxes[$sc].IsChecked = $any
        }
        $ChkBackupAppData.IsChecked = (@($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
        $total = $script:BackupAppDataCheckboxes.Count
        $checked = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count
        $BackupAppDataCountText.Text = "$checked / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    } finally { $script:SyncingBackupChecks = $false }
})

$ChkBackupBrowserData.Add_Click({
    if ($script:SyncingBackupChecks) { return }
    $script:SyncingBackupChecks = $true
    try {
        $state = ($ChkBackupBrowserData.IsChecked -eq $true)
        foreach ($cb in $script:BackupBrowserCheckboxes) {
            if ($cb.IsEnabled) { $cb.IsChecked = $state }
        }
    } finally { $script:SyncingBackupChecks = $false }
})

$BackupBrowseDestBtn.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Select destination folder for Windows Backups (e.g. D:\WinBackups)'
    if (-not [string]::IsNullOrWhiteSpace($BackupDestTextBox.Text) -and (Test-Path -LiteralPath $BackupDestTextBox.Text)) {
        $fbd.SelectedPath = $BackupDestTextBox.Text
    }
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $BackupDestTextBox.Text = $fbd.SelectedPath
    }
})

$BackupSelectAllBtn.Add_Click({
    $script:SyncingBackupChecks = $true
    try {
        $ChkBackupUserData.IsChecked = $true
        $ChkBackupAppData.IsChecked = $true
        $ChkBackupBrowserData.IsChecked = ($script:BackupBrowserCheckboxes.Count -gt 0)
        $ChkBackupCredentials.IsChecked = $true
        $ChkBackupWifiProfiles.IsChecked = $true
        $ChkBackupInstalledApps.IsChecked = $true
        foreach ($scb in $script:BackupAppDataScopeCheckboxes.Values) { $scb.IsChecked = $true }
        foreach ($cb in ($script:BackupFolderCheckboxes + $script:BackupDotfileCheckboxes + $script:BackupAppDataCheckboxes + $script:BackupBrowserCheckboxes)) {
            if ($cb.IsEnabled) { $cb.IsChecked = $true }
        }
        $total = $script:BackupAppDataCheckboxes.Count
        $checked = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true }).Count
        $BackupAppDataCountText.Text = "$checked / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    } finally { $script:SyncingBackupChecks = $false }
})

$BackupSelectNoneBtn.Add_Click({
    $script:SyncingBackupChecks = $true
    try {
        $ChkBackupUserData.IsChecked = $false
        $ChkBackupAppData.IsChecked = $false
        $ChkBackupBrowserData.IsChecked = $false
        $ChkBackupCredentials.IsChecked = $false
        $ChkBackupWifiProfiles.IsChecked = $false
        $ChkBackupInstalledApps.IsChecked = $false
        foreach ($scb in $script:BackupAppDataScopeCheckboxes.Values) { $scb.IsChecked = $false }
        foreach ($cb in ($script:BackupFolderCheckboxes + $script:BackupDotfileCheckboxes + $script:BackupAppDataCheckboxes + $script:BackupBrowserCheckboxes)) {
            $cb.IsChecked = $false
        }
        $total = $script:BackupAppDataCheckboxes.Count
        $BackupAppDataCountText.Text = "0 / $total app folder(s) selected (excludes caches/temp/browser profiles)"
    } finally { $script:SyncingBackupChecks = $false }
})

$BackupRefreshItemsBtn.Add_Click({
    Populate-BackupItemsUi
    $StatusText.Text = 'Refreshed detected folders, dotfiles, and browsers.'
})

$StartBackupBtn.Add_Click({
    $destRoot = $BackupDestTextBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($destRoot)) {
        [System.Windows.MessageBox]::Show('Please select a backup destination folder first.', 'Backup Destination Required', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }

    $selectedCategories = New-Object System.Collections.Generic.List[string]
    $selFolders      = @($script:BackupFolderCheckboxes  | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selDotfiles     = @($script:BackupDotfileCheckboxes | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selAppDataItems = @($script:BackupAppDataCheckboxes | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selBrowsers     = @($script:BackupBrowserCheckboxes | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })

    if (($ChkBackupUserData.IsChecked -eq $true) -and ($selFolders.Count -gt 0 -or $selDotfiles.Count -gt 0)) { $selectedCategories.Add('UserData') }
    if (($ChkBackupAppData.IsChecked -eq $true) -and ($selAppDataItems.Count -gt 0)) { $selectedCategories.Add('AppData') }
    if (($ChkBackupBrowserData.IsChecked -eq $true) -and ($selBrowsers.Count -gt 0)) { $selectedCategories.Add('BrowserData') }
    if ($ChkBackupCredentials.IsChecked -eq $true) { $selectedCategories.Add('Credentials') }
    if ($ChkBackupWifiProfiles.IsChecked -eq $true) { $selectedCategories.Add('WifiProfiles') }
    if ($ChkBackupInstalledApps.IsChecked -eq $true) { $selectedCategories.Add('InstalledApps') }

    if ($selectedCategories.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Please select at least one category or item to back up.', 'Nothing Selected', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }

    $isDryRun = ($ChkBackupDryRun.IsChecked -eq $true)
    $closeBrowsers = $false

    if (($selectedCategories -contains 'BrowserData') -and -not $isDryRun) {
        $runningProcs = Get-RunningBrowserProcesses -BrowserNames $selBrowsers
        if ($runningProcs.Count -gt 0) {
            $choice = Show-RunningBrowsersDialog -RunningProcesses $runningProcs
            if ($choice -eq 'Cancel') { return }
            $closeBrowsers = ($choice -eq 'Close')
        }
    }

    $encPassword = $null
    $needsSensitive = ($selectedCategories -contains 'Credentials') -or ($selectedCategories -contains 'WifiProfiles')
    if ($needsSensitive -and ($ChkBackupEncrypt.IsChecked -eq $true) -and -not $isDryRun) {
        $encPassword = Show-WinBackupPasswordDialog -Title 'Encrypt Sensitive Backup Data' -Prompt 'Enter a password to encrypt Windows Credentials and Wi-Fi profiles (AES-256-CBC + HMAC-SHA256):' -Confirm
        if ($null -eq $encPassword) { return }
    }

    $workerSel = $BackupWorkersCombo.SelectedItem
    $parallelWorkers = if ($workerSel -and $workerSel.Tag) { [int]$workerSel.Tag } else { 2 }

    $payload = [PSCustomObject]@{
        DestinationRoot       = $destRoot
        Categories            = $selectedCategories.ToArray()
        SelectedFolders       = $selFolders
        SelectedDotfiles      = $selDotfiles
        SelectedAppDataScopes = $null
        SelectedAppDataItems  = $selAppDataItems
        SelectedBrowsers      = $selBrowsers
        ExcludeSteamGames     = ($ChkBackupExcludeSteamGames.IsChecked -eq $true)
        ExtraExcludeDirs      = (Split-ExclusionInput -Text $BackupExcludeDirsBox.Text)
        ExtraExcludeFiles     = (Split-ExclusionInput -Text $BackupExcludeFilesBox.Text)
        EncryptionPassword    = $encPassword
        CloseRunningBrowsers  = $closeBrowsers
        ParallelWorkers       = $parallelWorkers
        DryRun                = $isDryRun
    }

    $statusMsg = if ($isDryRun) { 'Previewing backup (Dry-Run)...' } else { "Backing up $($selectedCategories.Count) category(ies) to $destRoot..." }
    Start-WingetJob -Action 'WinBackup_Run' -Query $payload -Id '' -StatusMsg $statusMsg
})

# --- Restore & Verify UI Logic ---

function Build-RestoreCategoryCard {
    param(
        [string]$CategoryKey,
        [string]$Title,
        [string]$Subtitle,
        [string[]]$SubItems = @(),
        [string]$SubHeader = '',
        [string[]]$SubItems2 = @(),
        [string]$SubHeader2 = ''
    )

    $card = New-Object System.Windows.Controls.Border
    $card.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#2D2D30'))
    $card.BorderBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#3F3F46'))
    $card.BorderThickness = New-Object System.Windows.Thickness(1)
    $card.CornerRadius = New-Object System.Windows.CornerRadius(4)
    $card.Padding = New-Object System.Windows.Thickness(10, 8, 10, 8)
    $card.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8)

    $sp = New-Object System.Windows.Controls.StackPanel

    $headerDock = New-Object System.Windows.Controls.DockPanel
    $masterCb = New-Object System.Windows.Controls.CheckBox
    $masterCb.Content = $Title
    $masterCb.Tag = $CategoryKey
    $masterCb.IsChecked = $true
    $masterCb.FontWeight = 'SemiBold'
    $masterCb.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#D4D4D4'))
    $masterCb.VerticalAlignment = 'Center'

    $subTxt = New-Object System.Windows.Controls.TextBlock
    $subTxt.Text = $Subtitle
    $subTxt.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#999999'))
    $subTxt.FontSize = 11
    $subTxt.HorizontalAlignment = 'Right'
    $subTxt.VerticalAlignment = 'Center'

    $headerDock.Children.Add($masterCb) | Out-Null
    $headerDock.Children.Add($subTxt) | Out-Null
    $sp.Children.Add($headerDock) | Out-Null

    $subList1 = @()
    $subList2 = @()

    if ($SubItems.Count -gt 0 -or $SubItems2.Count -gt 0) {
        $exp = New-Object System.Windows.Controls.Expander
        $exp.Header = 'Choose specific items to restore'
        $exp.IsExpanded = $false
        $exp.Margin = New-Object System.Windows.Thickness(18, 6, 0, 0)
        $exp.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#CCCCCC'))

        $expBody = New-Object System.Windows.Controls.StackPanel
        $expBody.Margin = New-Object System.Windows.Thickness(6, 6, 0, 2)

        if ($SubItems.Count -gt 0) {
            if ($SubHeader) {
                $h1 = New-Object System.Windows.Controls.TextBlock
                $h1.Text = $SubHeader
                $h1.FontWeight = 'SemiBold'
                $h1.FontSize = 11
                $h1.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#AAAAAA'))
                $h1.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)
                $expBody.Children.Add($h1) | Out-Null
            }
            $wp1 = New-Object System.Windows.Controls.WrapPanel
            $wp1.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6)
            foreach ($item in $SubItems) {
                $cb = New-WBSubCheckBox -Label $item -TagValue $item -Checked $true -Available $true
                $wp1.Children.Add($cb) | Out-Null
                $subList1 += $cb
            }
            $expBody.Children.Add($wp1) | Out-Null
        }

        if ($SubItems2.Count -gt 0) {
            if ($SubHeader2) {
                $h2 = New-Object System.Windows.Controls.TextBlock
                $h2.Text = $SubHeader2
                $h2.FontWeight = 'SemiBold'
                $h2.FontSize = 11
                $h2.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#AAAAAA'))
                $h2.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)
                $expBody.Children.Add($h2) | Out-Null
            }
            $wp2 = New-Object System.Windows.Controls.WrapPanel
            foreach ($item in $SubItems2) {
                $cb = New-WBSubCheckBox -Label $item -TagValue $item -Checked $true -Available $true
                $wp2.Children.Add($cb) | Out-Null
                $subList2 += $cb
            }
            $expBody.Children.Add($wp2) | Out-Null
        }

        if ($SubItems.Count -gt 20) {
            $sv = New-Object System.Windows.Controls.ScrollViewer
            $sv.MaxHeight = 220
            $sv.VerticalScrollBarVisibility = 'Auto'
            $sv.Content = $expBody
            $exp.Content = $sv
        }
        else {
            $exp.Content = $expBody
        }
        $sp.Children.Add($exp) | Out-Null

        # Sync master <-> sub-item checkboxes
        $allSubs = @($subList1 + $subList2)
        $masterCb.Add_Click({
            if ($script:SyncingRestoreChecks) { return }
            $script:SyncingRestoreChecks = $true
            try {
                $state = ($masterCb.IsChecked -eq $true)
                foreach ($c in $allSubs) { $c.IsChecked = $state }
            } finally { $script:SyncingRestoreChecks = $false }
        }.GetNewClosure())

        foreach ($subCb in $allSubs) {
            $subCb.Add_Click({
                if ($script:SyncingRestoreChecks) { return }
                $script:SyncingRestoreChecks = $true
                try {
                    $any = (@($allSubs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    $masterCb.IsChecked = $any
                } finally { $script:SyncingRestoreChecks = $false }
            }.GetNewClosure())
        }
    }

    $card.Child = $sp
    $RestoreItemsPanel.Children.Add($card) | Out-Null

    return [PSCustomObject]@{
        MasterCheck = $masterCb
        SubChecks1  = $subList1
        SubChecks2  = $subList2
    }
}

function Build-RestoreAppDataCard {
    param(
        [string[]]$AppDataItems,
        [string[]]$AppDataScopes
    )

    $card = New-Object System.Windows.Controls.Border
    $card.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#2D2D30'))
    $card.BorderBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#3F3F46'))
    $card.BorderThickness = New-Object System.Windows.Thickness(1)
    $card.CornerRadius = New-Object System.Windows.CornerRadius(4)
    $card.Padding = New-Object System.Windows.Thickness(10, 8, 10, 8)
    $card.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8)

    $sp = New-Object System.Windows.Controls.StackPanel

    $headerDock = New-Object System.Windows.Controls.DockPanel
    $masterCb = New-Object System.Windows.Controls.CheckBox
    $masterCb.Content = 'AppData (Roaming, Local, LocalLow)'
    $masterCb.Tag = 'AppData'
    $masterCb.IsChecked = $true
    $masterCb.FontWeight = 'SemiBold'
    $masterCb.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#D4D4D4'))
    $masterCb.VerticalAlignment = 'Center'

    $countTxt = New-Object System.Windows.Controls.TextBlock
    $countTxt.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#999999'))
    $countTxt.FontSize = 11
    $countTxt.HorizontalAlignment = 'Right'
    $countTxt.VerticalAlignment = 'Center'

    $headerDock.Children.Add($masterCb) | Out-Null
    $headerDock.Children.Add($countTxt) | Out-Null
    $sp.Children.Add($headerDock) | Out-Null

    $exp = New-Object System.Windows.Controls.Expander
    $exp.Header = 'Choose AppData Folders to Restore (All Selected by Default)'
    $exp.IsExpanded = $false
    $exp.Margin = New-Object System.Windows.Thickness(18, 6, 0, 0)
    $exp.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#CCCCCC'))

    $expOuter = New-Object System.Windows.Controls.StackPanel
    $expOuter.Margin = New-Object System.Windows.Thickness(6, 6, 0, 2)

    # Filter + All / None bar
    $filterDock = New-Object System.Windows.Controls.DockPanel
    $filterDock.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6)

    $filterLbl = New-Object System.Windows.Controls.TextBlock
    $filterLbl.Text = 'Filter:'
    $filterLbl.VerticalAlignment = 'Center'
    $filterLbl.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#AAAAAA'))
    $filterLbl.FontSize = 11
    $filterLbl.Margin = New-Object System.Windows.Thickness(0, 0, 6, 0)
    [System.Windows.Controls.DockPanel]::SetDock($filterLbl, 'Left')

    $btnPanel = New-Object System.Windows.Controls.StackPanel
    $btnPanel.Orientation = 'Horizontal'
    $btnPanel.Margin = New-Object System.Windows.Thickness(8, 0, 0, 0)
    [System.Windows.Controls.DockPanel]::SetDock($btnPanel, 'Right')

    $allBtn = New-Object System.Windows.Controls.Button
    $allBtn.Content = 'All'
    $allBtn.Padding = New-Object System.Windows.Thickness(8, 2, 8, 2)
    $allBtn.FontSize = 11
    $allBtn.Margin = New-Object System.Windows.Thickness(0, 0, 4, 0)

    $noneBtn = New-Object System.Windows.Controls.Button
    $noneBtn.Content = 'None'
    $noneBtn.Padding = New-Object System.Windows.Thickness(8, 2, 8, 2)
    $noneBtn.FontSize = 11

    $btnPanel.Children.Add($allBtn) | Out-Null
    $btnPanel.Children.Add($noneBtn) | Out-Null

    $filterBox = New-Object System.Windows.Controls.TextBox
    $filterBox.Padding = New-Object System.Windows.Thickness(5, 2, 5, 2)
    $filterBox.FontSize = 11
    $filterBox.ToolTip = 'Type to filter backed-up AppData folders by name.'

    $filterDock.Children.Add($filterLbl) | Out-Null
    $filterDock.Children.Add($btnPanel) | Out-Null
    $filterDock.Children.Add($filterBox) | Out-Null
    $expOuter.Children.Add($filterDock) | Out-Null

    $sv = New-Object System.Windows.Controls.ScrollViewer
    $sv.MaxHeight = 240
    $sv.VerticalScrollBarVisibility = 'Auto'
    $sv.Padding = New-Object System.Windows.Thickness(0, 0, 4, 0)

    $scopesStack = New-Object System.Windows.Controls.StackPanel

    $allItemCbs = New-Object System.Collections.Generic.List[object]
    $scopeCbsMap = @{}

    $updateCount = {
        $tot = $allItemCbs.Count
        $chk = @($allItemCbs | Where-Object { $_.IsChecked -eq $true }).Count
        $countTxt.Text = "$chk / $tot app folder(s) selected"
    }.GetNewClosure()

    foreach ($scope in $AppDataScopes) {
        $prefix = "$scope\"
        $scopeItems = @($AppDataItems | Where-Object { $_.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase) })
        if ($scopeItems.Count -eq 0) { continue }

        $scPanel = New-Object System.Windows.Controls.StackPanel
        $scPanel.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8)

        $scCb = New-Object System.Windows.Controls.CheckBox
        $scCb.Content = "$scope ($($scopeItems.Count) folders)"
        $scCb.Tag = $scope
        $scCb.IsChecked = $true
        $scCb.FontWeight = 'SemiBold'
        $scCb.FontSize = 11
        $scCb.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#9CDCFE'))
        $scCb.Margin = New-Object System.Windows.Thickness(0, 0, 0, 4)
        $scPanel.Children.Add($scCb) | Out-Null
        $scopeCbsMap[$scope] = $scCb

        $wp = New-Object System.Windows.Controls.WrapPanel
        $wp.Margin = New-Object System.Windows.Thickness(16, 0, 0, 0)

        $thisScopeCbs = New-Object System.Collections.Generic.List[object]
        foreach ($key in $scopeItems) {
            $appName = $key.Substring($prefix.Length)
            $cb = New-WBSubCheckBox -Label $appName -TagValue $key -Checked $true -Available $true -ToolTipText $key
            $wp.Children.Add($cb) | Out-Null
            $allItemCbs.Add($cb)
            $thisScopeCbs.Add($cb)
        }

        $scCb.Add_Click({
            if ($script:SyncingRestoreChecks) { return }
            $script:SyncingRestoreChecks = $true
            try {
                $st = ($scCb.IsChecked -eq $true)
                foreach ($c in $thisScopeCbs) {
                    if ($c.Visibility -eq 'Visible') { $c.IsChecked = $st }
                }
                $masterCb.IsChecked = (@($allItemCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                & $updateCount
            } finally { $script:SyncingRestoreChecks = $false }
        }.GetNewClosure())

        foreach ($c in $thisScopeCbs) {
            $c.Add_Click({
                if ($script:SyncingRestoreChecks) { return }
                $script:SyncingRestoreChecks = $true
                try {
                    $scCb.IsChecked = (@($thisScopeCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    $masterCb.IsChecked = (@($allItemCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
                    & $updateCount
                } finally { $script:SyncingRestoreChecks = $false }
            }.GetNewClosure())
        }

        $scPanel.Children.Add($wp) | Out-Null
        $scopesStack.Children.Add($scPanel) | Out-Null
    }

    $masterCb.Add_Click({
        if ($script:SyncingRestoreChecks) { return }
        $script:SyncingRestoreChecks = $true
        try {
            $st = ($masterCb.IsChecked -eq $true)
            foreach ($s in $scopeCbsMap.Values) { $s.IsChecked = $st }
            foreach ($c in $allItemCbs) { $c.IsChecked = $st }
            & $updateCount
        } finally { $script:SyncingRestoreChecks = $false }
    }.GetNewClosure())

    $filterBox.Add_TextChanged({
        $q = $filterBox.Text.Trim()
        foreach ($c in $allItemCbs) {
            if ([string]::IsNullOrWhiteSpace($q)) {
                $c.Visibility = 'Visible'
            }
            else {
                $c.Visibility = if (([string]$c.Tag).IndexOf($q, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' }
            }
        }
    }.GetNewClosure())

    $allBtn.Add_Click({
        $script:SyncingRestoreChecks = $true
        try {
            foreach ($c in $allItemCbs) {
                if ($c.Visibility -eq 'Visible') { $c.IsChecked = $true }
            }
            foreach ($sc in $scopeCbsMap.Keys) {
                $scopeCbsMap[$sc].IsChecked = (@($allItemCbs | Where-Object { ([string]$_.Tag).StartsWith("$sc\") -and $_.IsChecked -eq $true }).Count -gt 0)
            }
            $masterCb.IsChecked = (@($allItemCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
            & $updateCount
        } finally { $script:SyncingRestoreChecks = $false }
    }.GetNewClosure())

    $noneBtn.Add_Click({
        $script:SyncingRestoreChecks = $true
        try {
            foreach ($c in $allItemCbs) {
                if ($c.Visibility -eq 'Visible') { $c.IsChecked = $false }
            }
            foreach ($sc in $scopeCbsMap.Keys) {
                $scopeCbsMap[$sc].IsChecked = (@($allItemCbs | Where-Object { ([string]$_.Tag).StartsWith("$sc\") -and $_.IsChecked -eq $true }).Count -gt 0)
            }
            $masterCb.IsChecked = (@($allItemCbs | Where-Object { $_.IsChecked -eq $true }).Count -gt 0)
            & $updateCount
        } finally { $script:SyncingRestoreChecks = $false }
    }.GetNewClosure())

    & $updateCount

    $sv.Content = $scopesStack
    $expOuter.Children.Add($sv) | Out-Null
    $exp.Content = $expOuter
    $sp.Children.Add($exp) | Out-Null

    $card.Child = $sp
    $RestoreItemsPanel.Children.Add($card) | Out-Null

    return [PSCustomObject]@{
        MasterCheck     = $masterCb
        ItemChecks      = $allItemCbs.ToArray()
        ScopeChecks     = $scopeCbsMap
        UpdateCountFunc = $updateCount
    }
}

function Load-SelectedRestoreBackup {
    param([string]$BackupDir)

    $RestoreItemsPanel.Children.Clear()
    $script:CurrentRestoreSummary = $null
    $script:RestoreControlMap = $null
    $RestoreAppsToolsPanel.Visibility = 'Collapsed'
    $VerifyBackupBtn.IsEnabled = $false
    $StartRestoreBtn.IsEnabled = $false
    $RestoreSelectAllBtn.IsEnabled = $false
    $RestoreSelectNoneBtn.IsEnabled = $false

    if ([string]::IsNullOrWhiteSpace($BackupDir) -or -not (Test-Path -LiteralPath $BackupDir)) {
        $RestoreManifestInfoText.Text = 'Select a backup folder above to inspect its contents and choose what to restore.'
        return
    }

    try {
        $summary = Get-BackupContentsSummary -BackupDir $BackupDir
        $script:CurrentRestoreSummary = $summary
        $m = $summary.Manifest

        $encLabel = if ($summary.HasAnyEncrypted) { 'Yes (AES-256)' } elseif ($m.encryptedSensitive) { 'Yes' } else { 'No' }
        $RestoreManifestInfoText.Text = "Created: $($m.createdAt)  |  Source: $($m.source.ComputerName) ($($m.source.UserName))`nOS: $($m.source.OSCaption)  |  Encrypted Sensitive Data: $encLabel"

        if ($summary.HasWingetApps -or $summary.HasAppsSummary) {
            $RestoreAppsToolsPanel.Visibility = 'Visible'
            $RestoreLoadQueueBtn.IsEnabled = $summary.HasWingetApps
            $RestoreOpenSummaryBtn.IsEnabled = $summary.HasAppsSummary
        }

        $map = @{
            CategoryChecks = @{}
            FolderChecks   = @()
            DotfileChecks  = @()
            AppDataChecks  = @()
            BrowserChecks  = @()
        }

        if ($summary.AvailableCategories -contains 'UserData') {
            $built = Build-RestoreCategoryCard -CategoryKey 'UserData' -Title 'User Data (Known Folders & Dotfiles)' `
                -Subtitle "$($summary.UserFolders.Count) folder(s), $($summary.UserDotfiles.Count) dotfile(s)" `
                -SubItems $summary.UserFolders -SubHeader 'Backed-up Known Folders:' `
                -SubItems2 $summary.UserDotfiles -SubHeader2 'Backed-up Dotfiles:'
            $map.CategoryChecks['UserData'] = $built.MasterCheck
            $map.FolderChecks = $built.SubChecks1
            $map.DotfileChecks = $built.SubChecks2
        }

        if ($summary.AvailableCategories -contains 'AppData') {
            if ($summary.AppDataItems -and $summary.AppDataItems.Count -gt 0) {
                $built = Build-RestoreAppDataCard -AppDataItems $summary.AppDataItems -AppDataScopes $summary.AppDataScopes
                $map.CategoryChecks['AppData'] = $built.MasterCheck
                $map.AppDataChecks = $built.ItemChecks
                $map.AppDataScopeChecks = $built.ScopeChecks
                $map.UpdateAppDataCount = $built.UpdateCountFunc
                $map.AppDataUsesItems = $true
            }
            else {
                $built = Build-RestoreCategoryCard -CategoryKey 'AppData' -Title 'AppData' `
                    -Subtitle "Scopes: $($summary.AppDataScopes -join ', ')" `
                    -SubItems $summary.AppDataScopes -SubHeader 'Backed-up Scopes:'
                $map.CategoryChecks['AppData'] = $built.MasterCheck
                $map.AppDataChecks = $built.SubChecks1
                $map.AppDataUsesItems = $false
            }
        }

        if ($summary.AvailableCategories -contains 'BrowserData') {
            $built = Build-RestoreCategoryCard -CategoryKey 'BrowserData' -Title 'Browser Data' `
                -Subtitle "Browsers: $($summary.Browsers -join ', ')" `
                -SubItems $summary.Browsers -SubHeader 'Backed-up Browsers:'
            $map.CategoryChecks['BrowserData'] = $built.MasterCheck
            $map.BrowserChecks = $built.SubChecks1
        }

        if ($summary.AvailableCategories -contains 'Credentials') {
            $credNote = if ($summary.HasEncryptedCreds) { 'Encrypted (.enc) — password required' } else { 'Unencrypted (.json)' }
            $built = Build-RestoreCategoryCard -CategoryKey 'Credentials' -Title 'Windows Generic Credentials' -Subtitle $credNote
            $map.CategoryChecks['Credentials'] = $built.MasterCheck
        }

        if ($summary.AvailableCategories -contains 'WifiProfiles') {
            $wifiNote = if ($summary.HasEncryptedWifi) { 'Encrypted (.enc) — password required' } else { 'Unencrypted (.xml)' }
            $built = Build-RestoreCategoryCard -CategoryKey 'WifiProfiles' -Title 'Wi-Fi Profiles & Keys' -Subtitle $wifiNote
            $map.CategoryChecks['WifiProfiles'] = $built.MasterCheck
        }

        if ($summary.AvailableCategories -contains 'InstalledApps') {
            $appsNote = if ($summary.HasWingetApps) { 'Runs winget import (or use "Load Apps into Install Queue" above)' } else { 'Reference inventory only (no winget-apps.json)' }
            $built = Build-RestoreCategoryCard -CategoryKey 'InstalledApps' -Title 'Installed Apps (Winget Import)' -Subtitle $appsNote
            $map.CategoryChecks['InstalledApps'] = $built.MasterCheck
        }

        if ($map.CategoryChecks.Count -eq 0) {
            $emptyTxt = New-Object System.Windows.Controls.TextBlock
            $emptyTxt.Text = 'Manifest loaded, but no restorable category folders were found in this backup.'
            $emptyTxt.Foreground = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString('#FFB74D'))
            $RestoreItemsPanel.Children.Add($emptyTxt) | Out-Null
        }

        $script:RestoreControlMap = $map
        $VerifyBackupBtn.IsEnabled = $true
        $StartRestoreBtn.IsEnabled = ($map.CategoryChecks.Count -gt 0)
        $RestoreSelectAllBtn.IsEnabled = ($map.CategoryChecks.Count -gt 0)
        $RestoreSelectNoneBtn.IsEnabled = ($map.CategoryChecks.Count -gt 0)
    }
    catch {
        $RestoreManifestInfoText.Text = "Could not load backup: $($_.Exception.Message)"
    }
}

function Load-RestoreBackupsFromPath {
    param([string]$RootPath)

    $RestoreBackupCombo.Items.Clear()
    $RestoreBackupCombo.IsEnabled = $false

    if ([string]::IsNullOrWhiteSpace($RootPath) -or -not (Test-Path -LiteralPath $RootPath)) {
        Load-SelectedRestoreBackup -BackupDir ''
        return
    }

    $folders = @(Get-BackupFolders -RootDir $RootPath)
    if ($folders.Count -eq 0) {
        $RestoreManifestInfoText.Text = "No valid WinBackup folders (containing manifest.json) found in '$RootPath'."
        $RestoreItemsPanel.Children.Clear()
        $RestoreAppsToolsPanel.Visibility = 'Collapsed'
        $VerifyBackupBtn.IsEnabled = $false
        $StartRestoreBtn.IsEnabled = $false
        $RestoreSelectAllBtn.IsEnabled = $false
        $RestoreSelectNoneBtn.IsEnabled = $false
        return
    }

    foreach ($f in $folders) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Content = $f.Name
        $item.Tag = $f.FullName
        $RestoreBackupCombo.Items.Add($item) | Out-Null
    }
    $RestoreBackupCombo.IsEnabled = $true
    $RestoreBackupCombo.SelectedIndex = 0
}

$RestoreBrowseSourceBtn.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = 'Select a WinBackup_* folder or parent folder containing backups'
    if (-not [string]::IsNullOrWhiteSpace($RestoreSourceTextBox.Text) -and (Test-Path -LiteralPath $RestoreSourceTextBox.Text)) {
        $fbd.SelectedPath = $RestoreSourceTextBox.Text
    }
    elseif (-not [string]::IsNullOrWhiteSpace($BackupDestTextBox.Text) -and (Test-Path -LiteralPath $BackupDestTextBox.Text)) {
        $fbd.SelectedPath = $BackupDestTextBox.Text
    }
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $RestoreSourceTextBox.Text = $fbd.SelectedPath
        Load-RestoreBackupsFromPath -RootPath $fbd.SelectedPath
    }
})

$RestoreRefreshBtn.Add_Click({
    Load-RestoreBackupsFromPath -RootPath $RestoreSourceTextBox.Text.Trim()
})

$RestoreBackupCombo.Add_SelectionChanged({
    $sel = $RestoreBackupCombo.SelectedItem
    if ($sel -and $sel.Tag) {
        Load-SelectedRestoreBackup -BackupDir ([string]$sel.Tag)
    }
})

$RestoreSelectAllBtn.Add_Click({
    if (-not $script:RestoreControlMap) { return }
    $script:SyncingRestoreChecks = $true
    try {
        foreach ($cb in $script:RestoreControlMap.CategoryChecks.Values) { $cb.IsChecked = $true }
        if ($script:RestoreControlMap.AppDataScopeChecks) {
            foreach ($scb in $script:RestoreControlMap.AppDataScopeChecks.Values) { $scb.IsChecked = $true }
        }
        foreach ($cb in ($script:RestoreControlMap.FolderChecks + $script:RestoreControlMap.DotfileChecks + $script:RestoreControlMap.AppDataChecks + $script:RestoreControlMap.BrowserChecks)) {
            $cb.IsChecked = $true
        }
        if ($script:RestoreControlMap.UpdateAppDataCount) { & $script:RestoreControlMap.UpdateAppDataCount }
    } finally { $script:SyncingRestoreChecks = $false }
})

$RestoreSelectNoneBtn.Add_Click({
    if (-not $script:RestoreControlMap) { return }
    $script:SyncingRestoreChecks = $true
    try {
        foreach ($cb in $script:RestoreControlMap.CategoryChecks.Values) { $cb.IsChecked = $false }
        if ($script:RestoreControlMap.AppDataScopeChecks) {
            foreach ($scb in $script:RestoreControlMap.AppDataScopeChecks.Values) { $scb.IsChecked = $false }
        }
        foreach ($cb in ($script:RestoreControlMap.FolderChecks + $script:RestoreControlMap.DotfileChecks + $script:RestoreControlMap.AppDataChecks + $script:RestoreControlMap.BrowserChecks)) {
            $cb.IsChecked = $false
        }
        if ($script:RestoreControlMap.UpdateAppDataCount) { & $script:RestoreControlMap.UpdateAppDataCount }
    } finally { $script:SyncingRestoreChecks = $false }
})

$RestoreOpenSummaryBtn.Add_Click({
    if ($script:CurrentRestoreSummary -and $script:CurrentRestoreSummary.HasAppsSummary) {
        Start-Process -FilePath $script:CurrentRestoreSummary.AppsSummaryPath
    }
})

$RestoreLoadQueueBtn.Add_Click({
    if (-not $script:CurrentRestoreSummary -or -not $script:CurrentRestoreSummary.HasWingetApps) { return }
    $pkgs = @(Get-WingetPackagesFromBackup -WingetJsonPath $script:CurrentRestoreSummary.WingetAppsPath)
    if ($pkgs.Count -eq 0) {
        [System.Windows.MessageBox]::Show('No packages were found in winget-apps.json.', 'Install Queue', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }

    $added = 0
    foreach ($p in $pkgs) {
        $exists = $false
        foreach ($q in $script:InstallQueue) {
            if ($q.Id -eq $p.Id) { $exists = $true; break }
        }
        if (-not $exists) {
            $script:InstallQueue.Add([PSCustomObject]@{ Name = $p.Name; Id = $p.Id; Version = $p.Version; Manager = 'Winget' })
            $added++
        }
    }

    $StatusText.Text = "Added $added package(s) from backup to Install Queue."
    $go = [System.Windows.MessageBox]::Show("Added $added package(s) (out of $($pkgs.Count)) from backup into the Discover / Install Queue.`n`nSwitch to the Discover / Install tab to review and install them?", 'Loaded into Install Queue', [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($go -eq 'Yes' -and $DiscoverTab.IsEnabled) {
        $MainTabs.SelectedItem = $DiscoverTab
    }
})

$VerifyBackupBtn.Add_Click({
    if (-not $script:CurrentRestoreSummary) { return }
    $encPassword = $null
    if ($script:CurrentRestoreSummary.HasAnyEncrypted) {
        $ask = [System.Windows.MessageBox]::Show('Encrypted sensitive files were detected in this backup. Test your decryption password during verification?', 'Verify Encryption Password', [System.Windows.MessageBoxButton]::YesNoCancel, [System.Windows.MessageBoxImage]::Question)
        if ($ask -eq 'Cancel') { return }
        if ($ask -eq 'Yes') {
            $encPassword = Show-WinBackupPasswordDialog -Title 'Verify Encryption Password' -Prompt 'Enter the backup encryption password to test decryption:'
            if ($null -eq $encPassword) { return }
        }
    }

    $payload = [PSCustomObject]@{
        BackupDir          = $script:CurrentRestoreSummary.BackupDir
        EncryptionPassword = $encPassword
    }
    Start-WingetJob -Action 'WinBackup_Verify' -Query $payload -Id '' -StatusMsg "Verifying backup..."
})

$StartRestoreBtn.Add_Click({
    if (-not $script:CurrentRestoreSummary -or -not $script:RestoreControlMap) { return }

    $map = $script:RestoreControlMap
    $selectedCategories = New-Object System.Collections.Generic.List[string]
    $selFolders  = @($map.FolderChecks  | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selDotfiles = @($map.DotfileChecks | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selAppDataChecked = @($map.AppDataChecks | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })
    $selScopes       = if (-not $map.AppDataUsesItems) { $selAppDataChecked } else { $null }
    $selAppDataItems = if ($map.AppDataUsesItems) { $selAppDataChecked } else { $null }
    $selBrowsers = @($map.BrowserChecks | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag })

    if ($map.CategoryChecks.ContainsKey('UserData') -and ($map.CategoryChecks['UserData'].IsChecked -eq $true) -and ($selFolders.Count -gt 0 -or $selDotfiles.Count -gt 0)) { $selectedCategories.Add('UserData') }
    if ($map.CategoryChecks.ContainsKey('AppData') -and ($map.CategoryChecks['AppData'].IsChecked -eq $true) -and ($selAppDataChecked.Count -gt 0)) { $selectedCategories.Add('AppData') }
    if ($map.CategoryChecks.ContainsKey('BrowserData') -and ($map.CategoryChecks['BrowserData'].IsChecked -eq $true) -and ($selBrowsers.Count -gt 0)) { $selectedCategories.Add('BrowserData') }
    if ($map.CategoryChecks.ContainsKey('Credentials') -and ($map.CategoryChecks['Credentials'].IsChecked -eq $true)) { $selectedCategories.Add('Credentials') }
    if ($map.CategoryChecks.ContainsKey('WifiProfiles') -and ($map.CategoryChecks['WifiProfiles'].IsChecked -eq $true)) { $selectedCategories.Add('WifiProfiles') }
    if ($map.CategoryChecks.ContainsKey('InstalledApps') -and ($map.CategoryChecks['InstalledApps'].IsChecked -eq $true)) { $selectedCategories.Add('InstalledApps') }

    if ($selectedCategories.Count -eq 0) {
        [System.Windows.MessageBox]::Show('Please select at least one category or item to restore.', 'Nothing Selected', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }

    $policyItem = $RestoreConflictPolicyCombo.SelectedItem
    $policy = if ($policyItem) { [string]$policyItem.Content } else { 'BackupBeforeOverwrite' }
    $isDryRun = ($ChkRestoreDryRun.IsChecked -eq $true)

    if (-not $isDryRun) {
        $confirm = [System.Windows.MessageBox]::Show(
            "Start LIVE restore of:`n  $($selectedCategories -join ', ')`n`nConflict Policy: $policy`nBackup: $($script:CurrentRestoreSummary.BackupDir)`n`nProceed?",
            'Confirm Restore',
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning
        )
        if ($confirm -ne 'Yes') { return }
    }

    $closeBrowsers = $false
    if (($selectedCategories -contains 'BrowserData') -and -not $isDryRun) {
        $runningProcs = Get-RunningBrowserProcesses -BrowserNames $selBrowsers
        if ($runningProcs.Count -gt 0) {
            $choice = Show-RunningBrowsersDialog -RunningProcesses $runningProcs
            if ($choice -eq 'Cancel') { return }
            $closeBrowsers = ($choice -eq 'Close')
        }
    }

    $needsDecrypt = (($selectedCategories -contains 'Credentials') -and $script:CurrentRestoreSummary.HasEncryptedCreds) -or
                    (($selectedCategories -contains 'WifiProfiles') -and $script:CurrentRestoreSummary.HasEncryptedWifi)
    $encPassword = $null
    if ($needsDecrypt) {
        $encPassword = Show-WinBackupPasswordDialog -Title 'Decrypt Sensitive Backup Data' -Prompt 'Enter the encryption password for this backup:'
        if ($null -eq $encPassword) { return }
    }

    $workerSel = $RestoreWorkersCombo.SelectedItem
    $parallelWorkers = if ($workerSel -and $workerSel.Tag) { [int]$workerSel.Tag } else { 2 }

    $payload = [PSCustomObject]@{
        BackupDir             = $script:CurrentRestoreSummary.BackupDir
        Categories            = $selectedCategories.ToArray()
        SelectedFolders       = $selFolders
        SelectedDotfiles      = $selDotfiles
        SelectedAppDataScopes = $selScopes
        SelectedAppDataItems  = $selAppDataItems
        SelectedBrowsers      = $selBrowsers
        ConflictPolicy        = $policy
        EncryptionPassword    = $encPassword
        CloseRunningBrowsers  = $closeBrowsers
        ParallelWorkers       = $parallelWorkers
        DryRun                = $isDryRun
    }

    $statusMsg = if ($isDryRun) { 'Previewing restore (Dry-Run)...' } else { "Restoring $($selectedCategories.Count) category(ies)..." }
    Start-WingetJob -Action 'WinBackup_Restore' -Query $payload -Id '' -StatusMsg $statusMsg
})

#endregion

# --- Auto-Load Installed Apps on Startup (Non-Blocking) ---
$Window.Add_Loaded({
    $timer.Start()
    Read-OptimizeStates
    Populate-BackupItemsUi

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

foreach ($j in @($script:ActiveJobs)) {
    try { Stop-WinToolsJob -Job $j } catch {}
    try { $j.PS.Dispose() } catch {}
}
$script:ActiveJobs.Clear()

if ($script:netPollerPS) {
    try { $script:netPollerPS.BeginStop($null, $null) | Out-Null } catch {}
    try { $script:netPollerPS.Dispose() } catch {}
}
if ($script:runspacePool) {
    try { $script:runspacePool.Close() } catch {}
    try { $script:runspacePool.Dispose() } catch {}
}
#endregion