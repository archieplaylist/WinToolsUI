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
                IsHeldLocal      = $false
                IsPinnedNative   = $false
                IsHeld           = $false
                HoldStatus       = ""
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
                IsHeldLocal      = $false
                IsPinnedNative   = $false
                IsHeld           = $false
                HoldStatus       = ""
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

function Test-SafeInstallLocation {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return $false }
    $clean = $Path.Trim().Trim('"').TrimEnd('\')
    if ($clean.Length -lt 6) { return $false }
    if ($clean -notmatch '^[a-zA-Z]:\\') { return $false }
    if ($clean -match '(\.\.|[*?"<>|])') { return $false }

    $blocked = @(
        $env:SystemRoot,
        $env:ProgramFiles,
        ${env:ProgramFiles(x86)},
        $env:ProgramData,
        $env:USERPROFILE,
        $env:LOCALAPPDATA,
        $env:APPDATA,
        $env:PUBLIC,
        $env:TEMP,
        $env:TMP
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim().TrimEnd('\').ToLowerInvariant() }

    $lower = $clean.ToLowerInvariant()
    if ($lower -in $blocked) { return $false }

    # Block Windows system subdirectories and root user/program directories
    if ($lower -match '^[a-z]:\\(windows|users|program files|program files \(x86\)|programdata|perflogs|recovery|system volume information|\$recycle\.bin)$') {
        return $false
    }
    if ($lower -match '^[a-z]:\\windows\\') { return $false }

    # Must have at least 2 path segments below drive root (e.g. C:\Program Files\MyApp or C:\Tools\MyApp)
    $segments = @($clean.Split('\') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($segments.Count -lt 3) { return $false }

    # Reject generic shared vendor containers directly under Program Files / AppData
    $leaf = $segments[$segments.Count - 1].ToLowerInvariant()
    $unsafeLeaves = @(
        'common files','windowsapps','windows nt','internet explorer','windows defender',
        'microsoft','windows','system32','syswow64','packages','temp','local','roaming','locallow'
    )
    if ($leaf -in $unsafeLeaves) { return $false }

    return $true
}

function Get-RegistryUninstallEntries {
    param(
        [string[]]$RegistryPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        )
    )

    $entries = [System.Collections.Generic.List[psobject]]::new()
    foreach ($regPath in @($RegistryPaths)) {
        if ([string]::IsNullOrWhiteSpace($regPath)) { continue }
        $items = @(Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue)
        foreach ($item in $items) {
            if ($null -eq $item) { continue }
            $dispName = if ($item.PSObject.Properties['DisplayName']) { [string]$item.DisplayName } else { '' }
            if ([string]::IsNullOrWhiteSpace($dispName)) { continue }

            # Skip OS/internal system components and Windows updates
            if ($item.PSObject.Properties['SystemComponent'] -and $item.SystemComponent -eq 1) { continue }
            if ($item.PSObject.Properties['ReleaseType'] -and ([string]$item.ReleaseType) -in @('Security Update', 'Update Rollup', 'Hotfix')) { continue }
            if ($item.PSObject.Properties['ParentKeyName'] -and -not [string]::IsNullOrWhiteSpace([string]$item.ParentKeyName)) { continue }

            $uStr = if ($item.PSObject.Properties['UninstallString']) { [string]$item.UninstallString } else { '' }
            $qStr = if ($item.PSObject.Properties['QuietUninstallString']) { [string]$item.QuietUninstallString } else { '' }
            $keyName = if ($item.PSObject.Properties['PSChildName']) { [string]$item.PSChildName } else { '' }
            $psPath = if ($item.PSObject.Properties['PSPath']) { ([string]$item.PSPath) -replace '^Microsoft\.PowerShell\.Core\\Registry::', '' } else { '' }
            $normRegPath = if (-not [string]::IsNullOrWhiteSpace($psPath)) {
                $p = $psPath -replace '^HKEY_LOCAL_MACHINE\\', 'HKLM:\' -replace '^HKEY_CURRENT_USER\\', 'HKCU:\'
                $p
            } else { '' }

            $instLoc = if ($item.PSObject.Properties['InstallLocation']) { ([string]$item.InstallLocation).Trim().Trim('"').TrimEnd('\') } else { '' }
            $pub     = if ($item.PSObject.Properties['Publisher']) { ([string]$item.Publisher).Trim() } else { '' }
            $ver     = if ($item.PSObject.Properties['DisplayVersion']) { ([string]$item.DisplayVersion).Trim() } else { '' }
            $isMsi   = ($item.PSObject.Properties['WindowsInstaller'] -and $item.WindowsInstaller -eq 1)
            $sizeKb  = if ($item.PSObject.Properties['EstimatedSize'] -and $item.EstimatedSize -is [ValueType]) { [int64]$item.EstimatedSize } else { 0 }

            $productCode = $null
            if ($keyName -match '^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$') {
                $productCode = $keyName.ToUpperInvariant()
            } elseif ($uStr -match '(?i)msiexec(?:\.exe)?\s+[^\r\n]*(\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\})') {
                $productCode = $matches[1].ToUpperInvariant()
                $isMsi = $true
            } elseif ($qStr -match '(?i)msiexec(?:\.exe)?\s+[^\r\n]*(\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\})') {
                $productCode = $matches[1].ToUpperInvariant()
                $isMsi = $true
            }

            # Fallback InstallLocation derivation from UninstallString when InstallLocation is empty
            if ([string]::IsNullOrWhiteSpace($instLoc) -and -not $isMsi -and -not [string]::IsNullOrWhiteSpace($uStr)) {
                $parsedU = Split-CommandLine -CommandLine $uStr
                if ($parsedU -and -not [string]::IsNullOrWhiteSpace($parsedU.FilePath)) {
                    $candidateDir = Split-Path -Path $parsedU.FilePath -Parent -ErrorAction SilentlyContinue
                    if (Test-SafeInstallLocation -Path $candidateDir) {
                        $instLoc = $candidateDir
                    }
                }
            }

            $entries.Add([PSCustomObject]@{
                Name                 = $dispName.Trim()
                KeyName              = $keyName
                RegistryKeyPath      = $normRegPath
                Version              = if ([string]::IsNullOrWhiteSpace($ver)) { 'Unknown' } else { $ver }
                Publisher            = $pub
                InstallLocation      = $instLoc
                UninstallString      = $uStr.Trim()
                QuietUninstallString = $qStr.Trim()
                WindowsInstaller     = $isMsi
                ProductCode          = $productCode
                EstimatedSizeKB      = $sizeKb
            })
        }
    }
    return @($entries)
}

function Merge-InstalledAppsWithRegistry {
    param(
        [object[]]$Apps = @(),
        [object[]]$RegistryEntries = @()
    )

    $byKeyName = @{}
    $byNormName = @{}
    foreach ($re in @($RegistryEntries)) {
        if ($null -eq $re) { continue }
        if (-not [string]::IsNullOrWhiteSpace($re.KeyName)) {
            $kn = $re.KeyName.ToLowerInvariant()
            if (-not $byKeyName.ContainsKey($kn)) { $byKeyName[$kn] = $re }
        }
        if (-not [string]::IsNullOrWhiteSpace($re.Name)) {
            $nn = ($re.Name.Trim().ToLowerInvariant() -replace '\s+', ' ')
            if (-not $byNormName.ContainsKey($nn)) { $byNormName[$nn] = $re }
        }
    }

    $matchedRegPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $matchedNames    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $result          = [System.Collections.Generic.List[psobject]]::new()

    foreach ($app in @($Apps)) {
        if ($null -eq $app) { continue }
        $match = $null

        $appIdStr = if ($app.PSObject.Properties['Id']) { [string]$app.Id } else { '' }
        $appNameStr = if ($app.PSObject.Properties['Name']) { [string]$app.Name } else { '' }

        # 1. Match ARP\<Scope>\<Arch>\<KeyName> or direct GUID/KeyName
        if ($appIdStr -match '^ARP\\[^\\]+\\[^\\]+\\(.+)$') {
            $arpKey = $matches[1].ToLowerInvariant()
            if ($byKeyName.ContainsKey($arpKey)) { $match = $byKeyName[$arpKey] }
        } elseif ($byKeyName.ContainsKey($appIdStr.ToLowerInvariant())) {
            $match = $byKeyName[$appIdStr.ToLowerInvariant()]
        }

        # 2. Match by normalized exact DisplayName
        if ($null -eq $match -and -not [string]::IsNullOrWhiteSpace($appNameStr)) {
            $normApp = ($appNameStr.Trim().ToLowerInvariant() -replace '\s+', ' ')
            if ($byNormName.ContainsKey($normApp)) {
                $match = $byNormName[$normApp]
            } else {
                # 3. Try stripping trailing version number from app name (e.g. "7-Zip 24.05 (x64)")
                $stripped = ($normApp -replace '\s+v?\d+(\.\d+)+.*$', '').Trim()
                if ($stripped.Length -ge 4 -and $byNormName.ContainsKey($stripped)) {
                    $match = $byNormName[$stripped]
                }
            }
        }

        # Ensure metadata properties exist on every app object
        $metaProps = @{
            Publisher            = if ($match) { $match.Publisher } else { '' }
            InstallLocation      = if ($match) { $match.InstallLocation } else { '' }
            RegistryKeyPath      = if ($match) { $match.RegistryKeyPath } else { '' }
            QuietUninstallString = if ($match) { $match.QuietUninstallString } else { '' }
            ProductCode          = if ($match) { $match.ProductCode } else { $null }
            WindowsInstaller     = if ($match) { [bool]$match.WindowsInstaller } else { $false }
        }
        foreach ($k in $metaProps.Keys) {
            if ($app.PSObject.Properties[$k]) {
                if ([string]::IsNullOrWhiteSpace([string]$app.$k) -and $null -ne $metaProps[$k]) {
                    $app.$k = $metaProps[$k]
                }
            } else {
                $app | Add-Member -MemberType NoteProperty -Name $k -Value $metaProps[$k] -Force
            }
        }

        if ($match) {
            if ([string]::IsNullOrWhiteSpace([string]$app.UninstallCommand)) {
                $app.UninstallCommand = if (-not [string]::IsNullOrWhiteSpace($match.UninstallString)) { $match.UninstallString } else { $match.QuietUninstallString }
            }
            if (-not [string]::IsNullOrWhiteSpace($match.RegistryKeyPath)) {
                [void]$matchedRegPaths.Add($match.RegistryKeyPath)
            }
            if (-not [string]::IsNullOrWhiteSpace($match.Name)) {
                [void]$matchedNames.Add(($match.Name.Trim().ToLowerInvariant() -replace '\s+', ' '))
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($appNameStr)) {
            [void]$matchedNames.Add(($appNameStr.Trim().ToLowerInvariant() -replace '\s+', ' '))
        }

        $result.Add($app)
    }

    # Add unmatched Registry-only apps (that have an uninstall command)
    $addedNativeNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($re in @($RegistryEntries)) {
        if ($null -eq $re) { continue }
        $hasCmd = (-not [string]::IsNullOrWhiteSpace($re.UninstallString)) -or (-not [string]::IsNullOrWhiteSpace($re.QuietUninstallString))
        if (-not $hasCmd) { continue }
        if (-not [string]::IsNullOrWhiteSpace($re.RegistryKeyPath) -and $matchedRegPaths.Contains($re.RegistryKeyPath)) { continue }

        $normReName = ($re.Name.Trim().ToLowerInvariant() -replace '\s+', ' ')
        if ($matchedNames.Contains($normReName)) { continue }
        if (-not $addedNativeNames.Add($normReName)) { continue }

        $result.Add([PSCustomObject]@{
            Name                 = $re.Name
            Id                   = if (-not [string]::IsNullOrWhiteSpace($re.KeyName)) { $re.KeyName } else { $re.Name }
            Version              = $re.Version
            Extra                = ""
            Source               = "Registry (Native)"
            HasUpdate            = $false
            Manager              = "Native"
            UninstallCommand     = if (-not [string]::IsNullOrWhiteSpace($re.UninstallString)) { $re.UninstallString } else { $re.QuietUninstallString }
            QuietUninstallString = $re.QuietUninstallString
            Publisher            = $re.Publisher
            InstallLocation      = $re.InstallLocation
            RegistryKeyPath      = $re.RegistryKeyPath
            ProductCode          = $re.ProductCode
            WindowsInstaller     = [bool]$re.WindowsInstaller
            IsSelected           = $false
            IsHeldLocal          = $false
            IsPinnedNative       = $false
            IsHeld               = $false
            HoldStatus           = ""
        })
    }

    return @($result)
}

function Get-UninstallExitCodeInfo {
    param([int]$ExitCode)
    switch ($ExitCode) {
        0 {
            return [PSCustomObject]@{ ExitCode = 0; Success = $true; RebootRequired = $false; Status = 'Succeeded'; Message = 'Completed successfully (exit code 0).' }
        }
        3010 {
            return [PSCustomObject]@{ ExitCode = 3010; Success = $true; RebootRequired = $true; Status = 'Reboot Required'; Message = 'Uninstalled successfully; system restart required (exit code 3010).' }
        }
        1641 {
            return [PSCustomObject]@{ ExitCode = 1641; Success = $true; RebootRequired = $true; Status = 'Reboot Required'; Message = 'Uninstalled successfully; installer initiated restart (exit code 1641).' }
        }
        1605 {
            return [PSCustomObject]@{ ExitCode = 1605; Success = $true; RebootRequired = $false; Status = 'Already Removed'; Message = 'Product is already uninstalled (exit code 1605).' }
        }
        1602 {
            return [PSCustomObject]@{ ExitCode = 1602; Success = $false; RebootRequired = $false; Status = 'Cancelled'; Message = 'Uninstallation cancelled by user (exit code 1602).' }
        }
        1223 {
            return [PSCustomObject]@{ ExitCode = 1223; Success = $false; RebootRequired = $false; Status = 'Cancelled'; Message = 'Uninstallation cancelled by user / UAC (exit code 1223).' }
        }
        default {
            return [PSCustomObject]@{ ExitCode = $ExitCode; Success = $false; RebootRequired = $false; Status = 'Failed'; Message = "Uninstaller exited with code $ExitCode." }
        }
    }
}

function Get-MsiUninstallArguments {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProductCode,
        [switch]$Interactive
    )
    $cleanCode = $ProductCode.Trim()
    if ($Interactive) {
        return "/x $cleanCode /qb /norestart"
    }
    return "/x $cleanCode /qn /norestart"
}

function Build-UninstallPlan {
    param(
        [Parameter(Mandatory = $true)]
        [psobject]$App,
        [ValidateSet('Silent', 'Interactive', 'Force')]
        [string]$Mode = 'Silent'
    )

    $steps = [System.Collections.Generic.List[psobject]]::new()
    $id      = if ($App.PSObject.Properties['Id']) { [string]$App.Id } else { '' }
    $mgr     = if ($App.PSObject.Properties['Manager'] -and -not [string]::IsNullOrWhiteSpace([string]$App.Manager)) { [string]$App.Manager } else { 'Winget' }
    $src     = if ($App.PSObject.Properties['Source']) { [string]$App.Source } else { '' }
    $uCmd    = if ($App.PSObject.Properties['UninstallCommand']) { [string]$App.UninstallCommand } else { '' }
    $qCmd    = if ($App.PSObject.Properties['QuietUninstallString']) { [string]$App.QuietUninstallString } else { '' }
    $msiCode = if ($App.PSObject.Properties['ProductCode']) { [string]$App.ProductCode } else { '' }
    $isStore = ($src -eq 'msstore') -or ($mgr -eq 'NativeAppx') -or ($id -match '_[a-zA-Z0-9]{13}$') -or ($id -match '^MSIX\\')

    if ($Mode -eq 'Force') {
        $steps.Add([PSCustomObject]@{
            Method        = 'ForceRemove'
            Command       = $null
            Arguments     = $null
            IsInteractive = $false
            Description   = 'Force-remove broken uninstall registry entry and scan leftovers'
        })
        return @($steps)
    }

    if ($mgr -eq 'NativeAppx') {
        $steps.Add([PSCustomObject]@{
            Method        = 'NativeAppx'
            Command       = $id
            Arguments     = $null
            IsInteractive = $false
            Description   = 'Remove Windows Store / Appx package natively'
        })
        return @($steps)
    }

    if ($mgr -eq 'Chocolatey') {
        $steps.Add([PSCustomObject]@{
            Method        = 'Choco'
            Command       = 'choco'
            Arguments     = @('uninstall', $id, '-y')
            IsInteractive = $false
            Description   = "Chocolatey uninstall ($id)"
        })
        if (-not [string]::IsNullOrWhiteSpace($msiCode)) {
            $steps.Add([PSCustomObject]@{
                Method        = if ($Mode -eq 'Interactive') { 'MsiInteractive' } else { 'MsiSilent' }
                Command       = 'msiexec.exe'
                Arguments     = (Get-MsiUninstallArguments -ProductCode $msiCode -Interactive:($Mode -eq 'Interactive'))
                IsInteractive = ($Mode -eq 'Interactive')
                Description   = "Fallback MSI uninstall ($msiCode)"
            })
        }
        if ($Mode -eq 'Silent' -and -not [string]::IsNullOrWhiteSpace($qCmd)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeQuiet'
                Command       = $qCmd
                Arguments     = $null
                IsInteractive = $false
                Description   = 'Fallback native QuietUninstallString'
            })
        }
        if (-not [string]::IsNullOrWhiteSpace($uCmd) -and $uCmd -ne $qCmd) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeInteractive'
                Command       = $uCmd
                Arguments     = $null
                IsInteractive = $true
                Description   = 'Fallback native UninstallString'
            })
        }
        return @($steps)
    }

    if ($mgr -eq 'Winget') {
        if ($Mode -eq 'Interactive') {
            $steps.Add([PSCustomObject]@{
                Method        = 'WingetInteractive'
                Command       = 'winget'
                Arguments     = @('uninstall', '--id', $id, '--exact', '--interactive')
                IsInteractive = $true
                Description   = "Winget interactive uninstall ($id)"
            })
            if ($isStore) {
                $steps.Add([PSCustomObject]@{
                    Method        = 'NativeAppx'
                    Command       = $id
                    Arguments     = $null
                    IsInteractive = $false
                    Description   = 'Fallback Remove-AppxPackage for Store app'
                })
            }
            if (-not [string]::IsNullOrWhiteSpace($msiCode)) {
                $steps.Add([PSCustomObject]@{
                    Method        = 'MsiInteractive'
                    Command       = 'msiexec.exe'
                    Arguments     = (Get-MsiUninstallArguments -ProductCode $msiCode -Interactive)
                    IsInteractive = $true
                    Description   = "Fallback MSI interactive uninstall ($msiCode)"
                })
            }
            if (-not [string]::IsNullOrWhiteSpace($uCmd)) {
                $steps.Add([PSCustomObject]@{
                    Method        = 'NativeInteractive'
                    Command       = $uCmd
                    Arguments     = $null
                    IsInteractive = $true
                    Description   = 'Fallback native UninstallString'
                })
            }
            return @($steps)
        }

        # Silent mode with full fallback chain
        $steps.Add([PSCustomObject]@{
            Method        = 'WingetSilent'
            Command       = 'winget'
            Arguments     = @('uninstall', '--id', $id, '--exact', '--silent', '--disable-interactivity')
            IsInteractive = $false
            Description   = "Winget silent uninstall ($id)"
        })
        if ($isStore) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeAppx'
                Command       = $id
                Arguments     = $null
                IsInteractive = $false
                Description   = 'Fallback Remove-AppxPackage for Store app'
            })
        }
        if (-not [string]::IsNullOrWhiteSpace($msiCode)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'MsiSilent'
                Command       = 'msiexec.exe'
                Arguments     = (Get-MsiUninstallArguments -ProductCode $msiCode)
                IsInteractive = $false
                Description   = "Fallback MSI silent uninstall ($msiCode)"
            })
        }
        if (-not [string]::IsNullOrWhiteSpace($qCmd)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeQuiet'
                Command       = $qCmd
                Arguments     = $null
                IsInteractive = $false
                Description   = 'Fallback native QuietUninstallString'
            })
        }
        if (-not [string]::IsNullOrWhiteSpace($uCmd)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeInteractive'
                Command       = $uCmd
                Arguments     = $null
                IsInteractive = $true
                Description   = 'Fallback native interactive UninstallString'
            })
        } elseif (-not $isStore) {
            $steps.Add([PSCustomObject]@{
                Method        = 'WingetInteractive'
                Command       = 'winget'
                Arguments     = @('uninstall', '--id', $id, '--exact', '--interactive')
                IsInteractive = $true
                Description   = "Fallback Winget interactive uninstall ($id)"
            })
        }
        return @($steps)
    }

    # Native Registry apps
    if ($Mode -eq 'Interactive') {
        if (-not [string]::IsNullOrWhiteSpace($msiCode)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'MsiInteractive'
                Command       = 'msiexec.exe'
                Arguments     = (Get-MsiUninstallArguments -ProductCode $msiCode -Interactive)
                IsInteractive = $true
                Description   = "MSI interactive uninstall ($msiCode)"
            })
        }
        if (-not [string]::IsNullOrWhiteSpace($uCmd)) {
            $steps.Add([PSCustomObject]@{
                Method        = 'NativeInteractive'
                Command       = $uCmd
                Arguments     = $null
                IsInteractive = $true
                Description   = 'Native interactive UninstallString'
            })
        }
        return @($steps)
    }

    if (-not [string]::IsNullOrWhiteSpace($msiCode)) {
        $steps.Add([PSCustomObject]@{
            Method        = 'MsiSilent'
            Command       = 'msiexec.exe'
            Arguments     = (Get-MsiUninstallArguments -ProductCode $msiCode)
            IsInteractive = $false
            Description   = "MSI silent uninstall ($msiCode)"
        })
    }
    if (-not [string]::IsNullOrWhiteSpace($qCmd)) {
        $steps.Add([PSCustomObject]@{
            Method        = 'NativeQuiet'
            Command       = $qCmd
            Arguments     = $null
            IsInteractive = $false
            Description   = 'Native QuietUninstallString'
        })
    }
    if (-not [string]::IsNullOrWhiteSpace($uCmd) -and $uCmd -ne $qCmd) {
        $steps.Add([PSCustomObject]@{
            Method        = 'NativeInteractive'
            Command       = $uCmd
            Arguments     = $null
            IsInteractive = $true
            Description   = 'Fallback native interactive UninstallString'
        })
    }
    return @($steps)
}

function Find-RunningAppProcesses {
    param(
        [object[]]$Apps = @(),
        [object[]]$ProcessList = $null
    )

    $ignoredNames = @(
        'msiexec','cmd','powershell','pwsh','conhost','rundll32','explorer','svchost','csrss',
        'wininit','services','lsass','dwm','taskhostw','sihost','dllhost','regsvr32','setup',
        'uninstall','uninst','unins000','unins001','installer','updater','update'
    )

    $procs = if ($null -ne $ProcessList) {
        @($ProcessList)
    } else {
        @(Get-Process -ErrorAction SilentlyContinue | ForEach-Object {
            $pPath = $null
            try { $pPath = $_.MainModule.FileName } catch {}
            [PSCustomObject]@{
                Id              = $_.Id
                ProcessName     = $_.ProcessName
                Path            = $pPath
                MainWindowTitle = $_.MainWindowTitle
            }
        })
    }

    $matches = [System.Collections.Generic.List[psobject]]::new()
    $seenPid = New-Object 'System.Collections.Generic.HashSet[int]'

    foreach ($app in @($Apps)) {
        if ($null -eq $app) { continue }
        $appName = if ($app.PSObject.Properties['Name']) { [string]$app.Name } else { '' }
        $instLoc = if ($app.PSObject.Properties['InstallLocation']) { [string]$app.InstallLocation } else { '' }
        $hasSafeLoc = Test-SafeInstallLocation -Path $instLoc
        $normLoc = if ($hasSafeLoc) { $instLoc.Trim().TrimEnd('\').ToLowerInvariant() + '\' } else { '' }

        $exeHint = ''
        if ($app.PSObject.Properties['UninstallCommand'] -and -not [string]::IsNullOrWhiteSpace([string]$app.UninstallCommand)) {
            $parsed = Split-CommandLine -CommandLine ([string]$app.UninstallCommand)
            if ($parsed -and -not [string]::IsNullOrWhiteSpace($parsed.FilePath)) {
                $base = [System.IO.Path]::GetFileNameWithoutExtension($parsed.FilePath).ToLowerInvariant()
                if ($base -notin $ignoredNames -and $base.Length -ge 4 -and $base -notmatch '^unins') {
                    $exeHint = $base
                }
            }
        }

        foreach ($p in $procs) {
            if ($null -eq $p) { continue }
            $pName = if ($p.PSObject.Properties['ProcessName']) { ([string]$p.ProcessName).ToLowerInvariant() } else { '' }
            if ([string]::IsNullOrWhiteSpace($pName) -or $pName -in $ignoredNames) { continue }
            if ($p.Id -eq $PID) { continue }

            $pPath = if ($p.PSObject.Properties['Path'] -and $p.Path) { ([string]$p.Path).ToLowerInvariant() } else { '' }
            $isMatch = $false
            if ($hasSafeLoc -and -not [string]::IsNullOrWhiteSpace($pPath) -and $pPath.StartsWith($normLoc)) {
                $isMatch = $true
            } elseif (-not [string]::IsNullOrWhiteSpace($exeHint) -and $pName -eq $exeHint) {
                $isMatch = $true
            }

            if ($isMatch -and $seenPid.Add([int]$p.Id)) {
                $matches.Add([PSCustomObject]@{
                    Selected        = $true
                    Id              = [int]$p.Id
                    ProcessName     = [string]$p.ProcessName
                    Path            = if ($p.PSObject.Properties['Path']) { [string]$p.Path } else { '' }
                    MainWindowTitle = if ($p.PSObject.Properties['MainWindowTitle']) { [string]$p.MainWindowTitle } else { '' }
                    AppName         = $appName
                })
            }
        }
    }
    return @($matches)
}

function Get-UninstallBackupDir {
    param([string]$OverrideBaseDir)
    $baseDir = if (-not [string]::IsNullOrWhiteSpace($OverrideBaseDir)) {
        $OverrideBaseDir
    } else {
        $appData = if (-not [string]::IsNullOrWhiteSpace($env:APPDATA)) { $env:APPDATA } else { [Environment]::GetFolderPath('ApplicationData') }
        Join-Path (Join-Path $appData 'WinToolsUI') 'UninstallBackups'
    }
    $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
    return (Join-Path $baseDir $stamp)
}

function Export-RegistryKeyBackup {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RegistryPath,
        [Parameter(Mandatory = $true)]
        [string]$BackupDir
    )
    try {
        if (-not (Test-Path -LiteralPath $BackupDir)) {
            New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null
        }
        $nativeKey = $RegistryPath -replace '^HKLM:\\', 'HKLM\' -replace '^HKCU:\\', 'HKCU\' -replace '^HKEY_LOCAL_MACHINE\\', 'HKLM\' -replace '^HKEY_CURRENT_USER\\', 'HKCU\'
        $safeName = ($nativeKey -replace '[^a-zA-Z0-9_-]', '_')
        if ($safeName.Length -gt 80) { $safeName = $safeName.Substring($safeName.Length - 80) }
        $outFile = Join-Path $BackupDir "$safeName.reg"
        $proc = Start-Process -FilePath 'reg.exe' -ArgumentList @('export', $nativeKey, $outFile, '/y') -NoNewWindow -Wait -PassThru -ErrorAction Stop
        if ($proc.ExitCode -eq 0 -and (Test-Path -LiteralPath $outFile)) {
            return [PSCustomObject]@{ Success = $true; BackupFile = $outFile; Error = $null }
        }
        return [PSCustomObject]@{ Success = $false; BackupFile = $null; Error = "reg.exe exited with code $($proc.ExitCode)" }
    } catch {
        return [PSCustomObject]@{ Success = $false; BackupFile = $null; Error = $_.Exception.Message }
    }
}

function Get-DirectorySizeBounded {
    param(
        [string]$Path,
        [int]$MaxFiles = 1500
    )
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -ErrorAction SilentlyContinue)) {
        return [int64]0
    }
    try {
        $item = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
        if (-not $item.PSIsContainer) { return [int64]$item.Length }
        $total = [int64]0
        $count = 0
        $stack = New-Object 'System.Collections.Generic.Stack[string]'
        $stack.Push($Path)
        while ($stack.Count -gt 0 -and $count -lt $MaxFiles) {
            $cur = $stack.Pop()
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($cur)) {
                    $count++
                    try { $total += ([System.IO.FileInfo]::new($f)).Length } catch {}
                    if ($count -ge $MaxFiles) { break }
                }
                if ($count -lt $MaxFiles) {
                    foreach ($d in [System.IO.Directory]::EnumerateDirectories($cur)) {
                        try {
                            $di = [System.IO.DirectoryInfo]::new($d)
                            if (($di.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -eq 0) {
                                $stack.Push($d)
                            }
                        } catch {}
                    }
                }
            } catch {}
        }
        return $total
    } catch {
        return [int64]0
    }
}

function Format-LeftoverSize {
    param([int64]$Bytes)
    if ($Bytes -le 0) { return '-' }
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return "$Bytes B"
}

function Get-SafeLeftoverPaths {
    param(
        [string]$AppId,
        [string]$AppName,
        [string]$Manager = "Winget",
        [string]$Publisher = "",
        [string]$InstallLocation = "",
        [string]$RegistryKeyPath = "",
        [string[]]$BaseDirs = $null,
        [string[]]$RegBases = @("HKCU:\SOFTWARE", "HKLM:\SOFTWARE", "HKLM:\SOFTWARE\WOW6432Node"),
        [bool]$IncludeShortcuts = $true,
        [bool]$IncludeRunKeys = $true,
        [bool]$IncludeScheduledTasks = $true,
        [string[]]$ShortcutDirs = $null,
        [string[]]$RunKeyPaths = @(
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run',
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Run'
        ),
        [object[]]$ScheduledTaskList = $null
    )

    if ($null -eq $BaseDirs) {
        $localLow = if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) { Join-Path $env:USERPROFILE 'AppData\LocalLow' } else { $null }
        $BaseDirs = @($env:LOCALAPPDATA, $localLow, $env:APPDATA, $env:ProgramData, $env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    }

    $leftovers = [System.Collections.Generic.List[psobject]]::new()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $addLeftover = {
        param([string]$Confidence, [string]$Type, [string]$Path, [string]$ValueName = '', [int64]$SizeBytes = 0)
        $dedupKey = "$Type|$Path|$ValueName"
        if ($seen.Add($dedupKey)) {
            $leftovers.Add([PSCustomObject]@{
                Selected    = $false
                Confidence  = $Confidence
                Type        = $Type
                Path        = $Path
                ValueName   = $ValueName
                SizeBytes   = $SizeBytes
                SizeDisplay = if ($Type -in @('Folder', 'Shortcut')) { Format-LeftoverSize -Bytes $SizeBytes } else { '-' }
                AppName     = $AppName
            })
        }
    }

    # --- HIGH CONFIDENCE ---
    # 1. Exact InstallLocation (if still present and safe)
    $hasSafeInstallLoc = Test-SafeInstallLocation -Path $InstallLocation
    $normInstallLoc = ''
    if ($hasSafeInstallLoc) {
        $cleanLoc = $InstallLocation.Trim().Trim('"').TrimEnd('\')
        $normInstallLoc = $cleanLoc.ToLowerInvariant()
        if (Test-Path -LiteralPath $cleanLoc -ErrorAction SilentlyContinue) {
            $sz = Get-DirectorySizeBounded -Path $cleanLoc
            & $addLeftover 'High' 'Folder' $cleanLoc '' $sz
        }
    }

    # 2. Orphaned Uninstall Registry Key (if still present)
    if (-not [string]::IsNullOrWhiteSpace($RegistryKeyPath) -and ($RegistryKeyPath -match '^(HKLM|HKCU):\\SOFTWARE\\(WOW6432Node\\)?Microsoft\\Windows\\CurrentVersion\\Uninstall\\.+')) {
        if (Test-Path -LiteralPath $RegistryKeyPath -ErrorAction SilentlyContinue) {
            & $addLeftover 'High' 'Registry' $RegistryKeyPath '' 0
        }
    }

    # 3. Exact Publisher\AppName folders in AppData / ProgramData
    $unsafe = @(
        'microsoft','windows','intel','amd','nvidia','system','software','common','program','programs',
        'google','apple','adobe','oracle','java','video','music','documents','desktop','downloads',
        'users','admin','local','roaming','temp','open','free','smart','driver','update','runtime',
        'redistributable','visual','studio','office','tools','utility','client','server','corp','inc','llc','ltd'
    )

    $cleanPub = if (-not [string]::IsNullOrWhiteSpace($Publisher)) { ($Publisher.Trim() -replace '[:*?"<>|\[\]\\/]', '') } else { '' }
    $cleanApp = if (-not [string]::IsNullOrWhiteSpace($AppName)) { ($AppName.Trim() -replace '\s+v?\d+(\.\d+)+.*$', '' -replace '[:*?"<>|\[\]\\/]', '').Trim() } else { '' }
    if ($cleanPub.Length -gt 2 -and $cleanApp.Length -gt 3 -and ($cleanApp.ToLowerInvariant() -notin $unsafe)) {
        $pubAppRel = Join-Path $cleanPub $cleanApp
        foreach ($dir in $BaseDirs) {
            $p = Join-Path $dir $pubAppRel
            if (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue) {
                $sz = Get-DirectorySizeBounded -Path $p
                & $addLeftover 'High' 'Folder' $p '' $sz
            }
        }
        foreach ($reg in $RegBases) {
            if ([string]::IsNullOrWhiteSpace($reg)) { continue }
            $p = Join-Path $reg $pubAppRel
            if (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue) {
                & $addLeftover 'High' 'Registry' $p '' 0
            }
        }
    }

    # 4. Shortcuts (.lnk) pointing inside InstallLocation
    if ($IncludeShortcuts -and $hasSafeInstallLoc) {
        if ($null -eq $ShortcutDirs) {
            $ShortcutDirs = @(
                [Environment]::GetFolderPath('Desktop'),
                [Environment]::GetFolderPath('CommonDesktopDirectory'),
                [Environment]::GetFolderPath('StartMenu'),
                [Environment]::GetFolderPath('CommonStartMenu')
            ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique
        }
        $wsh = $null
        try { $wsh = New-Object -ComObject WScript.Shell } catch {}
        if ($wsh) {
            try {
                foreach ($sDir in @($ShortcutDirs)) {
                    if ([string]::IsNullOrWhiteSpace($sDir) -or -not (Test-Path -LiteralPath $sDir -ErrorAction SilentlyContinue)) { continue }
                    $lnks = @(Get-ChildItem -LiteralPath $sDir -Filter '*.lnk' -Recurse -ErrorAction SilentlyContinue)
                    foreach ($lnk in $lnks) {
                        try {
                            $sc = $wsh.CreateShortcut($lnk.FullName)
                            $tgt = if ($sc -and $sc.TargetPath) { ([string]$sc.TargetPath).Trim().ToLowerInvariant() } else { '' }
                            if (-not [string]::IsNullOrWhiteSpace($tgt) -and ($tgt -eq $normInstallLoc -or $tgt.StartsWith("$normInstallLoc\"))) {
                                & $addLeftover 'High' 'Shortcut' $lnk.FullName '' ([int64]$lnk.Length)
                            }
                        } catch {}
                    }
                }
            } finally {
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch {}
            }
        }
    }

    # 5. Startup Run keys pointing inside InstallLocation
    if ($IncludeRunKeys -and $hasSafeInstallLoc) {
        foreach ($rk in @($RunKeyPaths)) {
            if ([string]::IsNullOrWhiteSpace($rk) -or -not (Test-Path -LiteralPath $rk -ErrorAction SilentlyContinue)) { continue }
            try {
                $props = Get-ItemProperty -LiteralPath $rk -ErrorAction Stop
                foreach ($prop in $props.PSObject.Properties) {
                    if ($prop.Name -in @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')) { continue }
                    $valStr = ([string]$prop.Value).ToLowerInvariant()
                    if ($valStr.Contains($normInstallLoc)) {
                        & $addLeftover 'High' 'RunValue' $rk $prop.Name 0
                    }
                }
            } catch {}
        }
    }

    # 6. Scheduled Tasks pointing inside InstallLocation (lightweight COM, no ScheduledTasks module)
    if ($IncludeScheduledTasks -and $hasSafeInstallLoc) {
        $tasksToCheck = @()
        if ($null -ne $ScheduledTaskList) {
            $tasksToCheck = @($ScheduledTaskList)
        } else {
            $sched = $null
            try {
                $sched = New-Object -ComObject 'Schedule.Service'
                $sched.Connect()
                $collected = [System.Collections.Generic.List[psobject]]::new()
                $folderStack = New-Object 'System.Collections.Generic.Stack[object]'
                $folderStack.Push($sched.GetFolder('\'))
                while ($folderStack.Count -gt 0) {
                    $fld = $folderStack.Pop()
                    try {
                        foreach ($t in @($fld.GetTasks(0))) {
                            $execPaths = [System.Collections.Generic.List[string]]::new()
                            try {
                                foreach ($act in @($t.Definition.Actions)) {
                                    if ($act.Type -eq 0 -and $act.Path) { $execPaths.Add([string]$act.Path) }
                                }
                            } catch {}
                            if ($execPaths.Count -gt 0) {
                                $collected.Add([PSCustomObject]@{ TaskPath = [string]$t.Path; ExecutePaths = @($execPaths) })
                            }
                        }
                    } catch {}
                    try {
                        foreach ($sf in @($fld.GetFolders(0))) { $folderStack.Push($sf) }
                    } catch {}
                }
                $tasksToCheck = @($collected)
            } catch {} finally {
                if ($sched) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sched) } catch {} }
            }
        }

        foreach ($tk in $tasksToCheck) {
            if ($null -eq $tk) { continue }
            $tPath = if ($tk.PSObject.Properties['TaskPath']) { [string]$tk.TaskPath } else { '' }
            $ePaths = if ($tk.PSObject.Properties['ExecutePaths']) { @($tk.ExecutePaths) } else { @() }
            foreach ($ep in $ePaths) {
                $epClean = ([string]$ep).Trim().Trim('"').ToLowerInvariant()
                if (-not [string]::IsNullOrWhiteSpace($epClean) -and ($epClean -eq $normInstallLoc -or $epClean.StartsWith("$normInstallLoc\"))) {
                    & $addLeftover 'High' 'ScheduledTask' $tPath '' 0
                    break
                }
            }
        }
    }

    # --- MEDIUM CONFIDENCE ---
    $terms = [System.Collections.Generic.List[string]]::new()

    # Do not derive path tokens from Native registry uninstall commands or Appx PackageFullNames
    if ($Manager -notin @('Native', 'NativeAppx') -and -not [string]::IsNullOrWhiteSpace($AppId)) {
        if ($AppId -notmatch '[:*?"<>|]' -and $AppId -notmatch '\.\.' -and $AppId -notmatch '^ARP\\') {
            $parts = $AppId -split '\.'
            if ($parts.Count -ge 2) {
                $terms.Add("$($parts[0])\$($parts[1])")
                $terms.Add($parts[1])
            } else {
                $terms.Add($AppId)
            }
        }
    }

    # Extract clean app name and first distinct safe word of the App Name
    if ($cleanApp.Length -gt 3 -and ($cleanApp.ToLowerInvariant() -notin $unsafe)) {
        $terms.Add($cleanApp)
    }
    if (-not [string]::IsNullOrWhiteSpace($AppName)) {
        $nameWord = ($AppName -split '\s+') | Where-Object { $_.Length -gt 3 -and $_ -match '^[a-zA-Z0-9_-]+$' } | Select-Object -First 1
        if ($nameWord) { $terms.Add($nameWord) }
    }

    $validTerms = $terms | Where-Object {
        $t = $_
        if ([string]::IsNullOrWhiteSpace($t) -or $t.Length -le 3) { return $false }
        if ($t -match '(\.\.|[:*?"<>|\[\]])') { return $false }
        $segments = $t.ToLowerInvariant() -split '\\'
        if ($segments[-1] -in $unsafe) { return $false }
        if ($t.ToLowerInvariant() -in $unsafe) { return $false }
        return $true
    } | Select-Object -Unique

    foreach ($term in $validTerms) {
        foreach ($dir in $BaseDirs) {
            if ([string]::IsNullOrWhiteSpace($dir)) { continue }
            $p = Join-Path $dir $term
            if ($p.Length -gt ($dir.Length + 2) -and (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
                $sz = Get-DirectorySizeBounded -Path $p
                & $addLeftover 'Medium' 'Folder' $p '' $sz
            }
        }
        foreach ($reg in $RegBases) {
            if ([string]::IsNullOrWhiteSpace($reg)) { continue }
            $p = Join-Path $reg $term
            if ($p.Length -gt ($reg.Length + 2) -and (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
                & $addLeftover 'Medium' 'Registry' $p '' 0
            }
        }
    }

    # Sort High confidence first, then Type, then Path
    return @($leftovers | Sort-Object @{ Expression = { if ($_.Confidence -eq 'High') { 0 } else { 1 } } }, Type, Path)
}

function Remove-LeftoverItemSafe {
    param(
        [Parameter(Mandatory = $true)]
        [psobject]$Item,
        [bool]$UseRecycleBin = $true,
        [string]$BackupDir = $null
    )

    $type = [string]$Item.Type
    $path = [string]$Item.Path
    $valName = if ($Item.PSObject.Properties['ValueName']) { [string]$Item.ValueName } else { '' }
    $backupFile = $null

    try {
        switch ($type) {
            'Folder' {
                if (-not (Test-Path -LiteralPath $path)) {
                    return [PSCustomObject]@{ Success = $true; Message = 'Already removed'; BackupFile = $null }
                }
                if ($UseRecycleBin) {
                    Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
                    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
                        $path,
                        [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
                        [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
                    )
                    return [PSCustomObject]@{ Success = $true; Message = 'Moved to Recycle Bin'; BackupFile = $null }
                } else {
                    Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
                    return [PSCustomObject]@{ Success = $true; Message = 'Permanently deleted'; BackupFile = $null }
                }
            }
            'Shortcut' {
                if (-not (Test-Path -LiteralPath $path)) {
                    return [PSCustomObject]@{ Success = $true; Message = 'Already removed'; BackupFile = $null }
                }
                if ($UseRecycleBin) {
                    Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
                    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
                        $path,
                        [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
                        [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
                    )
                    return [PSCustomObject]@{ Success = $true; Message = 'Moved to Recycle Bin'; BackupFile = $null }
                } else {
                    Remove-Item -LiteralPath $path -Force -ErrorAction Stop
                    return [PSCustomObject]@{ Success = $true; Message = 'Permanently deleted'; BackupFile = $null }
                }
            }
            'Registry' {
                if (-not (Test-Path -LiteralPath $path)) {
                    return [PSCustomObject]@{ Success = $true; Message = 'Already removed'; BackupFile = $null }
                }
                if (-not [string]::IsNullOrWhiteSpace($BackupDir)) {
                    $bk = Export-RegistryKeyBackup -RegistryPath $path -BackupDir $BackupDir
                    if ($bk.Success) { $backupFile = $bk.BackupFile }
                }
                Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop
                return [PSCustomObject]@{ Success = $true; Message = if ($backupFile) { 'Backed up & removed' } else { 'Removed' }; BackupFile = $backupFile }
            }
            'RunValue' {
                if (-not [string]::IsNullOrWhiteSpace($BackupDir)) {
                    $bk = Export-RegistryKeyBackup -RegistryPath $path -BackupDir $BackupDir
                    if ($bk.Success) { $backupFile = $bk.BackupFile }
                }
                Remove-ItemProperty -LiteralPath $path -Name $valName -Force -ErrorAction Stop
                return [PSCustomObject]@{ Success = $true; Message = if ($backupFile) { 'Backed up & removed startup entry' } else { 'Removed startup entry' }; BackupFile = $backupFile }
            }
            'ScheduledTask' {
                $proc = Start-Process -FilePath 'schtasks.exe' -ArgumentList @('/Delete', '/TN', $path, '/F') -NoNewWindow -Wait -PassThru -ErrorAction Stop
                if ($proc.ExitCode -eq 0) {
                    return [PSCustomObject]@{ Success = $true; Message = 'Scheduled task deleted'; BackupFile = $null }
                }
                return [PSCustomObject]@{ Success = $false; Message = "schtasks exited with code $($proc.ExitCode)"; BackupFile = $null }
            }
            default {
                return [PSCustomObject]@{ Success = $false; Message = "Unsupported leftover type: $type"; BackupFile = $null }
            }
        }
    } catch {
        return [PSCustomObject]@{ Success = $false; Message = $_.Exception.Message; BackupFile = $backupFile }
    }
}

function ConvertFrom-WingetPinOutput {
    param($RawLines)
    $pins = @{}
    if (-not $RawLines) { return $pins }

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

    $headerIdx = -1
    for ($i = 1; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match "^-{5,}") {
            $headerIdx = $i - 1
            break
        }
    }
    if ($headerIdx -lt 0) { return $pins }

    $headerLine = $lines[$headerIdx]
    $colIndices = [System.Collections.Generic.List[int]]::new()
    $colNames   = [System.Collections.Generic.List[string]]::new()
    $headerMatches = [regex]::Matches($headerLine, '\S+(?: \S+)*')
    foreach ($m in $headerMatches) {
        $textVal = $m.Value
        $splitMatch = [regex]::Match($textVal, '^(.+?)\s+(Source|Quelle|Origen|Origine|Pin type)$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($splitMatch.Success) {
            $colIndices.Add($m.Index)
            $colNames.Add($splitMatch.Groups[1].Value.Trim().ToLowerInvariant())
            $colIndices.Add($m.Index + $splitMatch.Groups[2].Index)
            $colNames.Add($splitMatch.Groups[2].Value.Trim().ToLowerInvariant())
        } else {
            $colIndices.Add($m.Index)
            $colNames.Add($textVal.Trim().ToLowerInvariant())
        }
    }

    if ($colIndices.Count -lt 2) { return $pins }

    $idCol = 1
    $pinTypeCol = -1
    for ($c = 0; $c -lt $colNames.Count; $c++) {
        $h = $colNames[$c]
        if ($h -eq 'id') { $idCol = $c }
        elseif ($pinTypeCol -lt 0 -and $h -match 'pin') { $pinTypeCol = $c }
    }

    for ($i = $headerIdx + 2; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        $cols = [System.Collections.Generic.List[string]]::new()
        for ($c = 0; $c -lt $colIndices.Count; $c++) {
            $start = $colIndices[$c]
            if ($start -ge $line.Length) {
                $cols.Add("")
            } else {
                $len = if ($c -eq $colIndices.Count - 1) { $line.Length - $start } else { $colIndices[$c + 1] - $start }
                if ($start + $len -gt $line.Length) { $len = $line.Length - $start }
                $val = $line.Substring($start, $len).Trim()
                $val = $val -replace '(\u0393\u00C7\u00AA)+$', ''
                $val = $val -replace '(\u0393\u00C7\u00F6)+$', ''
                $val = $val -replace '\u2026+$', ''
                $cols.Add($val.Trim())
            }
        }

        if ($idCol -lt $cols.Count -and -not [string]::IsNullOrWhiteSpace($cols[$idCol])) {
            $pkgId = $cols[$idCol]
            $pinType = if ($pinTypeCol -ge 0 -and $pinTypeCol -lt $cols.Count -and -not [string]::IsNullOrWhiteSpace($cols[$pinTypeCol])) {
                $cols[$pinTypeCol]
            } else {
                "Pinning"
            }
            $pins[$pkgId.ToLowerInvariant()] = $pinType
        }
    }
    return $pins
}

function ConvertFrom-ChocoPinOutput {
    param($RawLines)
    $pins = @{}
    foreach ($line in @($RawLines)) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        if ($line -notmatch '\|') { continue }
        $parts = $line -split '\|'
        if ($parts.Count -ge 1 -and -not [string]::IsNullOrWhiteSpace($parts[0])) {
            $pkgId = $parts[0].Trim()
            $ver = if ($parts.Count -ge 2) { $parts[1].Trim() } else { "" }
            $pins[$pkgId.ToLowerInvariant()] = $ver
        }
    }
    return $pins
}

function Get-HeldAppsConfigPath {
    param([string]$OverridePath)
    if (-not [string]::IsNullOrWhiteSpace($OverridePath)) { return $OverridePath }
    $baseDir = if (-not [string]::IsNullOrWhiteSpace($env:APPDATA)) { $env:APPDATA } else { [Environment]::GetFolderPath('ApplicationData') }
    return (Join-Path (Join-Path $baseDir 'WinToolsUI') 'held-apps.json')
}

function Get-HeldAppKey {
    param(
        [string]$Id,
        [string]$Manager = "Winget"
    )
    $normId = if ($null -ne $Id) { $Id.Trim().ToLowerInvariant() } else { "" }
    $normMgr = if (-not [string]::IsNullOrWhiteSpace($Manager)) { $Manager.Trim().ToLowerInvariant() } else { "winget" }
    return "$normMgr|$normId"
}

function Get-HeldAppsConfig {
    param([string]$Path)
    $cfgPath = Get-HeldAppsConfigPath -OverridePath $Path
    $defaultCfg = [PSCustomObject]@{
        Version       = 1
        SyncNativePin = $false
        HeldApps      = @()
    }
    if (-not (Test-Path -LiteralPath $cfgPath)) { return $defaultCfg }
    try {
        $raw = [System.IO.File]::ReadAllText($cfgPath, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($raw)) { return $defaultCfg }
        $parsed = $raw | ConvertFrom-Json
        if ($null -eq $parsed) { return $defaultCfg }

        $syncPin = $false
        if ($parsed.PSObject.Properties['syncNativePin']) { $syncPin = [bool]$parsed.syncNativePin }
        elseif ($parsed.PSObject.Properties['SyncNativePin']) { $syncPin = [bool]$parsed.SyncNativePin }

        $entries = [System.Collections.Generic.List[psobject]]::new()
        $rawList = if ($parsed.PSObject.Properties['heldApps']) { $parsed.heldApps } elseif ($parsed.PSObject.Properties['HeldApps']) { $parsed.HeldApps } else { @() }
        foreach ($e in @($rawList)) {
            if ($null -eq $e) { continue }
            $eid = if ($e.PSObject.Properties['Id']) { [string]$e.Id } else { "" }
            if ([string]::IsNullOrWhiteSpace($eid)) { continue }
            $emgr = if ($e.PSObject.Properties['Manager'] -and -not [string]::IsNullOrWhiteSpace([string]$e.Manager)) { [string]$e.Manager } else { "Winget" }
            $ename = if ($e.PSObject.Properties['Name']) { [string]$e.Name } else { $eid }
            $eheldAt = if ($e.PSObject.Properties['HeldAt']) { [string]$e.HeldAt } else { "" }
            $entries.Add([PSCustomObject]@{
                Id      = $eid
                Manager = $emgr
                Name    = $ename
                HeldAt  = $eheldAt
            })
        }
        return [PSCustomObject]@{
            Version       = 1
            SyncNativePin = $syncPin
            HeldApps      = @($entries)
        }
    } catch {
        return $defaultCfg
    }
}

function Save-HeldAppsConfig {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string]$Path
    )
    $cfgPath = Get-HeldAppsConfigPath -OverridePath $Path
    $parentDir = Split-Path -Parent $cfgPath
    if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }
    $cleanList = @()
    foreach ($e in @($Config.HeldApps)) {
        if ($null -eq $e -or [string]::IsNullOrWhiteSpace([string]$e.Id)) { continue }
        $cleanList += [ordered]@{
            Id      = [string]$e.Id
            Manager = if (-not [string]::IsNullOrWhiteSpace([string]$e.Manager)) { [string]$e.Manager } else { "Winget" }
            Name    = if (-not [string]::IsNullOrWhiteSpace([string]$e.Name)) { [string]$e.Name } else { [string]$e.Id }
            HeldAt  = if (-not [string]::IsNullOrWhiteSpace([string]$e.HeldAt)) { [string]$e.HeldAt } else { [DateTime]::UtcNow.ToString("o") }
        }
    }
    $doc = [ordered]@{
        version       = 1
        syncNativePin = [bool]$Config.SyncNativePin
        heldApps      = $cleanList
    }
    $json = $doc | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($cfgPath, $json, [System.Text.UTF8Encoding]::new($false))
    return $cfgPath
}

function Apply-HeldStateToApps {
    param(
        $Apps,
        $HeldConfig,
        [hashtable]$NativeWingetPins = $null,
        [hashtable]$NativeChocoPins = $null
    )
    $localKeySet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $HeldConfig -and $null -ne $HeldConfig.HeldApps) {
        foreach ($entry in @($HeldConfig.HeldApps)) {
            if ($null -eq $entry -or [string]::IsNullOrWhiteSpace([string]$entry.Id)) { continue }
            $null = $localKeySet.Add((Get-HeldAppKey -Id $entry.Id -Manager $entry.Manager))
        }
    }

    foreach ($app in @($Apps)) {
        if ($null -eq $app) { continue }
        $mgr = if ($app.PSObject.Properties['Manager'] -and -not [string]::IsNullOrWhiteSpace([string]$app.Manager)) { [string]$app.Manager } else { "Winget" }
        $key = Get-HeldAppKey -Id ([string]$app.Id) -Manager $mgr
        $isLocal = $localKeySet.Contains($key)

        $isNative = $false
        if ($null -ne $NativeWingetPins -and $mgr -eq 'Winget') {
            $isNative = $NativeWingetPins.ContainsKey(([string]$app.Id).ToLowerInvariant())
        } elseif ($null -ne $NativeChocoPins -and $mgr -eq 'Chocolatey') {
            $isNative = $NativeChocoPins.ContainsKey(([string]$app.Id).ToLowerInvariant())
        } elseif ($app.PSObject.Properties['IsPinnedNative']) {
            $isNative = [bool]$app.IsPinnedNative
        }

        $isHeld = ($isLocal -or $isNative)
        $status = if ($isLocal -and $isNative) {
            "Held + Pinned"
        } elseif ($isLocal) {
            "Held"
        } elseif ($isNative) {
            "Pinned (Native)"
        } else {
            ""
        }

        if ($app.PSObject.Properties['IsHeldLocal']) { $app.IsHeldLocal = $isLocal } else { $app | Add-Member -NotePropertyName IsHeldLocal -NotePropertyValue $isLocal }
        if ($app.PSObject.Properties['IsPinnedNative']) { $app.IsPinnedNative = $isNative } else { $app | Add-Member -NotePropertyName IsPinnedNative -NotePropertyValue $isNative }
        if ($app.PSObject.Properties['IsHeld']) { $app.IsHeld = $isHeld } else { $app | Add-Member -NotePropertyName IsHeld -NotePropertyValue $isHeld }
        if ($app.PSObject.Properties['HoldStatus']) { $app.HoldStatus = $status } else { $app | Add-Member -NotePropertyName HoldStatus -NotePropertyValue $status }
    }
    return @($Apps)
}

function Get-FilteredInstalledApps {
    param(
        $Apps,
        [string]$SearchText = "",
        [string]$FilterMode = "All"
    )
    if ($null -eq $Apps) { return ,@() }
    $result = @($Apps)
    if ($FilterMode -eq 'Updates') {
        $result = @($result | Where-Object { $_.HasUpdate -eq $true })
    } elseif ($FilterMode -eq 'Held') {
        $result = @($result | Where-Object { $_.IsHeld -eq $true })
    }
    if (-not [string]::IsNullOrWhiteSpace($SearchText)) {
        $result = @($result | Where-Object { $_.Name -like "*$SearchText*" -or $_.Id -like "*$SearchText*" })
    }
    return ,@($result)
}

function Resolve-UpdateTargets {
    param(
        $Candidates,
        [switch]$RequireHasUpdate
    )
    $updatable = [System.Collections.Generic.List[psobject]]::new()
    $skippedHeld = [System.Collections.Generic.List[psobject]]::new()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($app in @($Candidates)) {
        if ($null -eq $app) { continue }
        if ($RequireHasUpdate -and -not ($app.HasUpdate -eq $true)) { continue }
        $mgr = if ($app.PSObject.Properties['Manager'] -and -not [string]::IsNullOrWhiteSpace([string]$app.Manager)) { [string]$app.Manager } else { "Winget" }
        $key = Get-HeldAppKey -Id ([string]$app.Id) -Manager $mgr
        if (-not $seen.Add($key)) { continue }

        $isHeld = ($app.PSObject.Properties['IsHeld'] -and [bool]$app.IsHeld)
        if ($isHeld) {
            $skippedHeld.Add($app)
        } else {
            $updatable.Add($app)
        }
    }

    return [PSCustomObject]@{
        Updatable   = @($updatable)
        SkippedHeld = @($skippedHeld)
    }
}

function Format-WslText {
    param([Parameter(Mandatory = $false)]$RawInput)
    if ($null -eq $RawInput) { return @() }
    $lines = [System.Collections.Generic.List[string]]::new()
    foreach ($item in @($RawInput)) {
        if ($null -eq $item) { continue }
        $s = $item.ToString()
        # Strip UTF-16LE null bytes, BOM, and ANSI escape sequences
        $s = $s.Replace(([char]0).ToString(), '')
        $s = $s.TrimStart([char]0xFEFF)
        $s = $s -replace "\x1B\[[0-9;]*[a-zA-Z]", ""
        foreach ($part in ($s -split "`r?`n")) {
            $clean = $part.Replace("`r", "").TrimEnd()
            $lines.Add($clean)
        }
    }
    return @($lines)
}

function Get-WslCuratedDistros {
    return @(
        [PSCustomObject]@{ Name = 'Ubuntu';              FriendlyName = 'Ubuntu (Default)';      Display = 'Ubuntu - Ubuntu (Default)' }
        [PSCustomObject]@{ Name = 'Ubuntu-24.04';        FriendlyName = 'Ubuntu 24.04 LTS';      Display = 'Ubuntu-24.04 - Ubuntu 24.04 LTS' }
        [PSCustomObject]@{ Name = 'Ubuntu-22.04';        FriendlyName = 'Ubuntu 22.04 LTS';      Display = 'Ubuntu-22.04 - Ubuntu 22.04 LTS' }
        [PSCustomObject]@{ Name = 'Debian';              FriendlyName = 'Debian GNU/Linux';      Display = 'Debian - Debian GNU/Linux' }
        [PSCustomObject]@{ Name = 'kali-linux';          FriendlyName = 'Kali Linux Rolling';    Display = 'kali-linux - Kali Linux Rolling' }
        [PSCustomObject]@{ Name = 'FedoraLinux-42';      FriendlyName = 'Fedora Linux 42';       Display = 'FedoraLinux-42 - Fedora Linux 42' }
        [PSCustomObject]@{ Name = 'openSUSE-Tumbleweed'; FriendlyName = 'openSUSE Tumbleweed';   Display = 'openSUSE-Tumbleweed - openSUSE Tumbleweed' }
        [PSCustomObject]@{ Name = 'Alpine';              FriendlyName = 'Alpine Linux';          Display = 'Alpine - Alpine Linux' }
    )
}

function ConvertFrom-WslListVerbose {
    param($RawLines)
    $distros = [System.Collections.Generic.List[psobject]]::new()
    $lines = Format-WslText -RawInput $RawLines
    if ($lines.Count -eq 0) { return @() }

    $headerFound = $false
    foreach ($line in $lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $trimmed = $line.Trim()
        if ($trimmed -match '^NAME\s+STATE\s+VERSION$') {
            $headerFound = $true
            continue
        }
        if (-not $headerFound) { continue }

        $isDefault = $false
        $work = $line
        if ($work -match '^\s*\*\s+(.*)$') {
            $isDefault = $true
            $work = $matches[1]
        } else {
            $work = $work.TrimStart()
        }

        if ($work -match '^(?<name>.+?)\s{2,}(?<state>\S+)\s+(?<ver>\d+)\s*$') {
            $name  = $matches['name'].Trim()
            $state = $matches['state'].Trim()
            $ver   = [int]$matches['ver']
            $defTag = if ($isDefault) { ', Default' } else { '' }
            $distros.Add([PSCustomObject]@{
                Name      = $name
                State     = $state
                Version   = $ver
                IsDefault = $isDefault
                Display   = "$name (WSL $ver - $state$defTag)"
            })
        }
    }
    return @($distros)
}

function ConvertFrom-WslListOnline {
    param($RawLines)
    $distros = [System.Collections.Generic.List[psobject]]::new()
    $lines = Format-WslText -RawInput $RawLines
    if ($lines.Count -eq 0) { return @() }

    $headerFound = $false
    foreach ($line in $lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $trimmed = $line.Trim()
        if ($trimmed -match '^NAME\s+FRIENDLY NAME$') {
            $headerFound = $true
            continue
        }
        if (-not $headerFound) { continue }

        if ($trimmed -match '^(?<name>\S+)\s+(?<friendly>.+)$') {
            $name     = $matches['name'].Trim()
            $friendly = $matches['friendly'].Trim()
            if (-not [string]::IsNullOrWhiteSpace($name)) {
                $distros.Add([PSCustomObject]@{
                    Name         = $name
                    FriendlyName = $friendly
                    Display      = "$name - $friendly"
                })
            }
        }
    }
    return @($distros)
}

function ConvertFrom-WslStatusOutput {
    param($RawLines)
    $lines = Format-WslText -RawInput $RawLines
    $defaultVer = $null
    $defaultDistro = $null
    $kernelVer = $null

    foreach ($line in $lines) {
        $t = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($t)) { continue }
        if ($t -match '(?:Default Version|Standardversion|Versi[oó]n predeterminada|Version par d[eé]faut)\s*:\s*(\d+)') {
            $defaultVer = [int]$matches[1]
        } elseif ($t -match '(?:Default Distribution|Standardverteilung)\s*:\s*(.+)$') {
            $defaultDistro = $matches[1].Trim()
        } elseif ($t -match '(?:Kernel version|Kernelversion)\s*:\s*(.+)$') {
            $kernelVer = $matches[1].Trim()
        }
    }

    return [PSCustomObject]@{
        DefaultVersion      = $defaultVer
        DefaultDistribution = $defaultDistro
        KernelVersion       = $kernelVer
        RawLines            = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }
}

function ConvertFrom-DismFeatureState {
    param($RawLines)
    $lines = Format-WslText -RawInput $RawLines
    foreach ($line in $lines) {
        if ($line -match '^\s*State\s*:\s*(.+)$') {
            return $matches[1].Trim()
        }
    }
    return 'Unknown'
}

function Test-DismRebootRequired {
    param([int]$ExitCode)
    return ($ExitCode -eq 3010 -or $ExitCode -eq 1641)
}

function ConvertFrom-WmiFeatureInstallState {
    param([int]$InstallState)
    switch ($InstallState) {
        1 { return 'Enabled' }
        2 { return 'Disabled' }
        3 { return 'Disabled' }
        default { return 'Unknown' }
    }
}

function ConvertFrom-CbsPackageState {
    param([int[]]$States)
    if ($null -eq $States -or $States.Count -eq 0) { return 'Unknown' }
    # CBS CurrentState values:
    #   0x80 (128)=Permanent, 0x70 (112)=Installed,
    #   0x65 (101)=PartiallyInstalled/InstallRequested, 0x60 (96)=InstallPending,
    #   0x50 (80)=Superseded (replaced by newer update, NOT pending),
    #   0x45 (69)=StagePending/DisablePending, 0x40 (64)=Staged,
    #   0x05 (5)=UninstallPending, 0x00 (0)=Absent
    if (($States -contains 96) -or ($States -contains 101))  { return 'Enable Pending' }
    if (($States -contains 5) -or ($States -contains 69))    { return 'Disable Pending' }
    if (($States -contains 112) -or ($States -contains 128)) { return 'Enabled' }
    if (($States -contains 64) -or ($States -contains 80) -or ($States -contains 0)) { return 'Disabled' }
    return 'Unknown'
}

function Get-WslFeatureStatesFast {
    param([bool]$IsAdmin = $false)
    $wslFeat = 'Unknown'
    $vmpFeat = 'Unknown'

    # 1. Ultra-fast direct .NET CBS Registry lookup (~200ms, works for Admin & Standard User, detects Pending states)
    try {
        $hklm = [Microsoft.Win32.Registry]::LocalMachine
        $pkgKey = $hklm.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\Packages')
        if ($pkgKey) {
            $wslStates = [System.Collections.Generic.List[int]]::new()
            $vmpStates = [System.Collections.Generic.List[int]]::new()
            foreach ($name in $pkgKey.GetSubKeyNames()) {
                $isWslPkg = ($name -like 'Microsoft-Windows-Lxss-Package~*' -or $name -like 'Microsoft-Windows-Subsystem-Linux-Package~*')
                $isVmpPkg = ($name -like 'Microsoft-Windows-HyperV-OptionalFeature-VirtualMachinePlatform-Client-Package~*' -or $name -like 'Microsoft-Windows-HyperV-OptionalFeature-VirtualMachinePlatform-Package~*')
                if ($isWslPkg -or $isVmpPkg) {
                    $sub = $pkgKey.OpenSubKey($name)
                    if ($sub) {
                        $cs = $sub.GetValue('CurrentState')
                        $sub.Close()
                        if ($null -ne $cs) {
                            if ($isWslPkg) { $wslStates.Add([int]$cs) }
                            if ($isVmpPkg) { $vmpStates.Add([int]$cs) }
                        }
                    }
                }
            }
            $pkgKey.Close()
            if ($wslStates.Count -gt 0) { $wslFeat = ConvertFrom-CbsPackageState -States $wslStates.ToArray() }
            if ($vmpStates.Count -gt 0) { $vmpFeat = ConvertFrom-CbsPackageState -States $vmpStates.ToArray() }
        }
    } catch {}

    # 2. Fallback to Win32_OptionalFeature WMI only if CBS lookup returned Unknown and elevated
    if (($wslFeat -eq 'Unknown' -or $vmpFeat -eq 'Unknown') -and $IsAdmin) {
        try {
            $searcher = New-Object System.Management.ManagementObjectSearcher("SELECT Name, InstallState FROM Win32_OptionalFeature WHERE Name='Microsoft-Windows-Subsystem-Linux' OR Name='VirtualMachinePlatform'")
            foreach ($obj in $searcher.Get()) {
                $n = [string]$obj['Name']
                $st = ConvertFrom-WmiFeatureInstallState -InstallState ([int]$obj['InstallState'])
                if ($n -eq 'Microsoft-Windows-Subsystem-Linux' -and $wslFeat -eq 'Unknown') { $wslFeat = $st }
                elseif ($n -eq 'VirtualMachinePlatform' -and $vmpFeat -eq 'Unknown') { $vmpFeat = $st }
            }
            $searcher.Dispose()
        } catch {}
    }

    return [PSCustomObject]@{
        WslFeatureState = $wslFeat
        VmpFeatureState = $vmpFeat
    }
}

function Invoke-WslCommandWithTimeout {
    param(
        [Parameter(Mandatory = $true)][string]$Arguments,
        [int]$TimeoutMs = 4000
    )
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'wsl.exe'
    $psi.Arguments = $Arguments
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['WSL_UTF8'] = '1'

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    try {
        if (-not $proc.Start()) {
            return [PSCustomObject]@{ TimedOut = $false; ExitCode = -1; Output = @() }
        }
        $outTask = $proc.StandardOutput.ReadToEndAsync()
        $errTask = $proc.StandardError.ReadToEndAsync()
        $exited = $proc.WaitForExit($TimeoutMs)
        if (-not $exited) {
            try { $proc.Kill() } catch {}
            return [PSCustomObject]@{ TimedOut = $true; ExitCode = -1; Output = @() }
        }
        $proc.WaitForExit()
        $combined = @()
        $stdout = if ($outTask.Wait(1000)) { $outTask.Result } else { '' }
        $stderr = if ($errTask.Wait(1000)) { $errTask.Result } else { '' }
        if (-not [string]::IsNullOrEmpty($stdout)) { $combined += $stdout }
        if (-not [string]::IsNullOrEmpty($stderr)) { $combined += $stderr }
        return [PSCustomObject]@{
            TimedOut = $false
            ExitCode = $proc.ExitCode
            Output   = @(Format-WslText -RawInput $combined)
        }
    } catch {
        return [PSCustomObject]@{ TimedOut = $false; ExitCode = -1; Output = @() }
    } finally {
        try { $proc.Dispose() } catch {}
    }
}

function Get-WslConfigPath {
    param([string]$OverridePath)
    if (-not [string]::IsNullOrWhiteSpace($OverridePath)) { return $OverridePath }
    $profileDir = if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) { $env:USERPROFILE } else { [Environment]::GetFolderPath('UserProfile') }
    return (Join-Path $profileDir '.wslconfig')
}

function Get-WslHostHardwareInfo {
    $cpus = [Environment]::ProcessorCount
    if ($cpus -lt 1) { $cpus = 2 }
    $ramGB = 8
    try {
        Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
        $ci = New-Object Microsoft.VisualBasic.Devices.ComputerInfo
        $bytes = [double]$ci.TotalPhysicalMemory
        if ($bytes -gt 0) {
            $ramGB = [int][math]::Max(1, [math]::Round($bytes / 1GB))
        }
    } catch {
        try {
            $s = New-Object System.Management.ManagementObjectSearcher("SELECT TotalPhysicalMemory FROM Win32_ComputerSystem")
            foreach ($o in $s.Get()) {
                $bytes = [double]$o['TotalPhysicalMemory']
                if ($bytes -gt 0) { $ramGB = [int][math]::Max(1, [math]::Round($bytes / 1GB)) }
            }
            $s.Dispose()
        } catch {}
    }
    return [PSCustomObject]@{
        TotalRamGB  = $ramGB
        LogicalCpus = $cpus
    }
}

function New-EmptyWslConfig {
    return [PSCustomObject]@{
        Exists               = $false
        Memory               = ''
        Processors           = ''
        Swap                 = ''
        LocalhostForwarding  = ''
        NestedVirtualization = ''
        GuiApplications      = ''
        NetworkingMode       = ''
        DnsTunneling         = ''
        Firewall             = ''
        AutoProxy            = ''
        AutoMemoryReclaim    = ''
        SparseVhd            = ''
        HostAddressLoopback  = ''
        ExtraWsl2            = [ordered]@{}
        ExtraExperimental    = [ordered]@{}
        ExtraSections        = [ordered]@{}
    }
}

function Get-WslConfigPreset {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('Light', 'Balanced', 'Heavy', 'Defaults')][string]$Preset,
        [int]$TotalRamGB = 16,
        [int]$LogicalCpus = 8,
        $BaseConfig = $null
    )
    $cfg = New-EmptyWslConfig
    if ($null -ne $BaseConfig) {
        $cfg.Exists = [bool]$BaseConfig.Exists
        if ($BaseConfig.ExtraWsl2) { foreach ($k in $BaseConfig.ExtraWsl2.Keys) { $cfg.ExtraWsl2[$k] = $BaseConfig.ExtraWsl2[$k] } }
        if ($BaseConfig.ExtraExperimental) { foreach ($k in $BaseConfig.ExtraExperimental.Keys) { $cfg.ExtraExperimental[$k] = $BaseConfig.ExtraExperimental[$k] } }
        if ($BaseConfig.ExtraSections) {
            foreach ($sec in $BaseConfig.ExtraSections.Keys) {
                $copySec = [ordered]@{}
                foreach ($k in $BaseConfig.ExtraSections[$sec].Keys) { $copySec[$k] = $BaseConfig.ExtraSections[$sec][$k] }
                $cfg.ExtraSections[$sec] = $copySec
            }
        }
    }

    $ram  = [math]::Max(2, $TotalRamGB)
    $cpus = [math]::Max(1, $LogicalCpus)

    switch ($Preset) {
        'Light' {
            $memGB  = [int][math]::Max(2, [math]::Floor($ram * 0.25))
            $cpuCnt = [int][math]::Max(1, [math]::Floor($cpus * 0.25))
            $cfg.Memory            = "${memGB}GB"
            $cfg.Processors        = "$cpuCnt"
            $cfg.Swap              = '1GB'
            $cfg.AutoMemoryReclaim = 'gradual'
            $cfg.SparseVhd         = 'true'
        }
        'Balanced' {
            $memGB  = [int][math]::Max(2, [math]::Floor($ram * 0.50))
            $cpuCnt = [int][math]::Max(1, [math]::Floor($cpus * 0.50))
            $swapGB = [int][math]::Max(2, [math]::Floor($ram * 0.125))
            $cfg.Memory            = "${memGB}GB"
            $cfg.Processors        = "$cpuCnt"
            $cfg.Swap              = "${swapGB}GB"
            $cfg.AutoMemoryReclaim = 'gradual'
            $cfg.SparseVhd         = 'true'
        }
        'Heavy' {
            $memGB  = [int][math]::Max(4, [math]::Floor($ram * 0.75))
            $cpuCnt = [int][math]::Max(2, [math]::Floor($cpus * 0.75))
            if ($cpuCnt -gt $cpus) { $cpuCnt = $cpus }
            $swapGB = [int][math]::Max(4, [math]::Floor($ram * 0.25))
            $cfg.Memory            = "${memGB}GB"
            $cfg.Processors        = "$cpuCnt"
            $cfg.Swap              = "${swapGB}GB"
            $cfg.AutoMemoryReclaim = 'disabled'
            $cfg.SparseVhd         = 'false'
        }
        'Defaults' {
            # All known overrides left empty (WSL defaults)
        }
    }
    return $cfg
}

function Read-WslConfigFile {
    param([string]$Path)
    $cfgPath = Get-WslConfigPath -OverridePath $Path
    $cfg = New-EmptyWslConfig
    if (-not (Test-Path -LiteralPath $cfgPath)) { return $cfg }

    $cfg.Exists = $true
    try {
        $raw = [System.IO.File]::ReadAllText($cfgPath, [System.Text.Encoding]::UTF8)
    } catch {
        return $cfg
    }
    if ([string]::IsNullOrWhiteSpace($raw)) { return $cfg }

    $raw = $raw.TrimStart([char]0xFEFF)
    $currentSection = ''
    foreach ($line in ($raw -split "`r?`n")) {
        $t = $line.Trim()
        if ([string]::IsNullOrWhiteSpace($t)) { continue }
        if ($t.StartsWith('#') -or $t.StartsWith(';')) { continue }
        if ($t -match '^\[([^\]]+)\]$') {
            $currentSection = $matches[1].Trim()
            continue
        }
        $eqIdx = $t.IndexOf('=')
        if ($eqIdx -le 0) { continue }
        $key = $t.Substring(0, $eqIdx).Trim()
        $val = $t.Substring($eqIdx + 1).Trim()
        $secLow = $currentSection.ToLowerInvariant()
        $keyLow = $key.ToLowerInvariant()

        if ($secLow -eq 'wsl2') {
            switch ($keyLow) {
                'memory'               { $cfg.Memory = $val }
                'processors'           { $cfg.Processors = $val }
                'swap'                 { $cfg.Swap = $val }
                'localhostforwarding'  { $cfg.LocalhostForwarding = $val.ToLowerInvariant() }
                'nestedvirtualization' { $cfg.NestedVirtualization = $val.ToLowerInvariant() }
                'guiapplications'      { $cfg.GuiApplications = $val.ToLowerInvariant() }
                'networkingmode'       { $cfg.NetworkingMode = $val.ToLowerInvariant() }
                'dnstunneling'         { $cfg.DnsTunneling = $val.ToLowerInvariant() }
                'firewall'             { $cfg.Firewall = $val.ToLowerInvariant() }
                'autoproxy'            { $cfg.AutoProxy = $val.ToLowerInvariant() }
                default                { $cfg.ExtraWsl2[$key] = $val }
            }
        } elseif ($secLow -eq 'experimental') {
            switch ($keyLow) {
                'automemoryreclaim'    { $cfg.AutoMemoryReclaim = $val.ToLowerInvariant() }
                'sparsevhd'            { $cfg.SparseVhd = $val.ToLowerInvariant() }
                'hostaddressloopback'  { $cfg.HostAddressLoopback = $val.ToLowerInvariant() }
                default                { $cfg.ExtraExperimental[$key] = $val }
            }
        } elseif (-not [string]::IsNullOrWhiteSpace($currentSection)) {
            if (-not $cfg.ExtraSections.Contains($currentSection)) {
                $cfg.ExtraSections[$currentSection] = [ordered]@{}
            }
            $cfg.ExtraSections[$currentSection][$key] = $val
        }
    }
    return $cfg
}

function Test-WslConfigValues {
    param([Parameter(Mandatory = $true)]$Config)
    $errors = [System.Collections.Generic.List[string]]::new()

    $mem = if ($null -ne $Config.Memory) { $Config.Memory.Trim() } else { '' }
    if (-not [string]::IsNullOrWhiteSpace($mem) -and $mem -notmatch '^\d+(?:\.\d+)?(?:B|KB|MB|GB|TB)$') {
        $errors.Add("Memory must be a size like '4GB', '8192MB', or blank for default.")
    }

    $procs = if ($null -ne $Config.Processors) { $Config.Processors.Trim() } else { '' }
    if (-not [string]::IsNullOrWhiteSpace($procs)) {
        $parsedInt = 0
        if (-not [int]::TryParse($procs, [ref]$parsedInt) -or $parsedInt -lt 1) {
            $errors.Add("Processors must be a positive whole number (e.g., 4) or blank for default.")
        }
    }

    $swap = if ($null -ne $Config.Swap) { $Config.Swap.Trim() } else { '' }
    if (-not [string]::IsNullOrWhiteSpace($swap) -and $swap -ne '0' -and $swap -notmatch '^\d+(?:\.\d+)?(?:B|KB|MB|GB|TB)$') {
        $errors.Add("Swap must be '0', a size like '2GB' / '512MB', or blank for default.")
    }

    return [PSCustomObject]@{
        IsValid = ($errors.Count -eq 0)
        Errors  = @($errors)
    }
}

function ConvertTo-WslConfigIni {
    param([Parameter(Mandatory = $true)]$Config)
    $sb = New-Object System.Text.StringBuilder

    $wsl2Lines = [System.Collections.Generic.List[string]]::new()
    $knownWsl2 = @(
        @{ Key = 'memory';               Val = $Config.Memory }
        @{ Key = 'processors';           Val = $Config.Processors }
        @{ Key = 'swap';                 Val = $Config.Swap }
        @{ Key = 'localhostForwarding';  Val = $Config.LocalhostForwarding }
        @{ Key = 'nestedVirtualization'; Val = $Config.NestedVirtualization }
        @{ Key = 'guiApplications';      Val = $Config.GuiApplications }
        @{ Key = 'networkingMode';       Val = $Config.NetworkingMode }
        @{ Key = 'dnsTunneling';         Val = $Config.DnsTunneling }
        @{ Key = 'firewall';             Val = $Config.Firewall }
        @{ Key = 'autoProxy';            Val = $Config.AutoProxy }
    )
    foreach ($item in $knownWsl2) {
        if (-not [string]::IsNullOrWhiteSpace([string]$item.Val)) {
            $wsl2Lines.Add("$($item.Key)=$(([string]$item.Val).Trim())")
        }
    }
    if ($Config.ExtraWsl2) {
        foreach ($k in $Config.ExtraWsl2.Keys) {
            $wsl2Lines.Add("$k=$($Config.ExtraWsl2[$k])")
        }
    }

    $expLines = [System.Collections.Generic.List[string]]::new()
    $knownExp = @(
        @{ Key = 'autoMemoryReclaim';   Val = $Config.AutoMemoryReclaim }
        @{ Key = 'sparseVhd';           Val = $Config.SparseVhd }
        @{ Key = 'hostAddressLoopback'; Val = $Config.HostAddressLoopback }
    )
    foreach ($item in $knownExp) {
        if (-not [string]::IsNullOrWhiteSpace([string]$item.Val)) {
            $expLines.Add("$($item.Key)=$(([string]$item.Val).Trim())")
        }
    }
    if ($Config.ExtraExperimental) {
        foreach ($k in $Config.ExtraExperimental.Keys) {
            $expLines.Add("$k=$($Config.ExtraExperimental[$k])")
        }
    }

    if ($wsl2Lines.Count -gt 0) {
        [void]$sb.AppendLine('[wsl2]')
        foreach ($l in $wsl2Lines) { [void]$sb.AppendLine($l) }
    }

    if ($expLines.Count -gt 0) {
        if ($sb.Length -gt 0) { [void]$sb.AppendLine('') }
        [void]$sb.AppendLine('[experimental]')
        foreach ($l in $expLines) { [void]$sb.AppendLine($l) }
    }

    if ($Config.ExtraSections) {
        foreach ($sec in $Config.ExtraSections.Keys) {
            $secMap = $Config.ExtraSections[$sec]
            if ($secMap -and $secMap.Count -gt 0) {
                if ($sb.Length -gt 0) { [void]$sb.AppendLine('') }
                [void]$sb.AppendLine("[$sec]")
                foreach ($k in $secMap.Keys) { [void]$sb.AppendLine("$k=$($secMap[$k])") }
            }
        }
    }

    return $sb.ToString()
}

function Save-WslConfigFile {
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string]$Path,
        [switch]$CreateBackup
    )
    $cfgPath = Get-WslConfigPath -OverridePath $Path
    $parentDir = Split-Path -Parent $cfgPath
    if (-not [string]::IsNullOrWhiteSpace($parentDir) -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }
    $backupPath = $null
    if ($CreateBackup -and (Test-Path -LiteralPath $cfgPath)) {
        $backupPath = "$cfgPath.bak"
        Copy-Item -LiteralPath $cfgPath -Destination $backupPath -Force
    }
    $iniText = ConvertTo-WslConfigIni -Config $Config
    [System.IO.File]::WriteAllText($cfgPath, $iniText, [System.Text.UTF8Encoding]::new($false))
    return [PSCustomObject]@{
        Path       = $cfgPath
        BackupPath = $backupPath
        Content    = $iniText
    }
}

function Get-WslConfigDialogXaml {
    return @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="WSL2 Configuration (.wslconfig)" Height="690" Width="780" MinHeight="600" MinWidth="700"
        WindowStartupLocation="CenterOwner" Background="#1E1E1E" Foreground="#D4D4D4" FontFamily="Segoe UI">
    <Window.Resources>
        <Style TargetType="TextBlock">
            <Setter Property="Foreground" Value="#D4D4D4"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Background" Value="#2D2D30"/>
            <Setter Property="Foreground" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#46464A"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="6,4"/>
            <Setter Property="CaretBrush" Value="#FFFFFF"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Background" Value="#2D2D30"/>
            <Setter Property="Foreground" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#46464A"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="6,4"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ComboBox">
                        <Grid>
                            <ToggleButton Name="ToggleButton" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}"
                                          Focusable="False" IsChecked="{Binding Path=IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}" ClickMode="Press">
                                <ToggleButton.Template>
                                    <ControlTemplate TargetType="ToggleButton">
                                        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="2">
                                            <Grid>
                                                <Grid.ColumnDefinitions>
                                                    <ColumnDefinition Width="*"/>
                                                    <ColumnDefinition Width="22"/>
                                                </Grid.ColumnDefinitions>
                                                <Path Grid.Column="1" HorizontalAlignment="Center" VerticalAlignment="Center" Data="M 0 0 L 4 4 L 8 0 Z" Fill="#CCCCCC"/>
                                            </Grid>
                                        </Border>
                                    </ControlTemplate>
                                </ToggleButton.Template>
                            </ToggleButton>
                            <ContentPresenter Name="ContentSite" IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"
                                              Margin="8,4,26,4" VerticalAlignment="Center" HorizontalAlignment="Left"/>
                            <Popup Name="Popup" Placement="Bottom" IsOpen="{TemplateBinding IsDropDownOpen}" AllowsTransparency="True" Focusable="False" PopupAnimation="Slide">
                                <Grid Name="DropDown" SnapsToDevicePixels="True" MinWidth="{TemplateBinding ActualWidth}" MaxHeight="200">
                                    <Border Background="#2D2D30" BorderBrush="#555555" BorderThickness="1" CornerRadius="2"/>
                                    <ScrollViewer Margin="2" SnapsToDevicePixels="True">
                                        <StackPanel IsItemsHost="True" KeyboardNavigation.DirectionalNavigation="Contained"/>
                                    </ScrollViewer>
                                </Grid>
                            </Popup>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ComboBoxItem">
            <Setter Property="Background" Value="#2D2D30"/>
            <Setter Property="Foreground" Value="#FFFFFF"/>
            <Setter Property="Padding" Value="8,5"/>
            <Style.Triggers>
                <Trigger Property="IsHighlighted" Value="True">
                    <Setter Property="Background" Value="#007ACC"/>
                    <Setter Property="Foreground" Value="#FFFFFF"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style TargetType="Button">
            <Setter Property="Background" Value="#3E3E42"/>
            <Setter Property="Foreground" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#555555"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="12,6"/>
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
                                <Setter Property="Background" Value="#007ACC"/>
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
    </Window.Resources>

    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- Header -->
        <StackPanel Grid.Row="0" Margin="0,0,0,10">
            <TextBlock Text="WSL2 Global Configuration (.wslconfig)" FontSize="17" FontWeight="Bold" Foreground="#0098FF"/>
            <DockPanel Margin="0,3,0,0">
                <TextBlock Name="WslCfgPathText" Text="File: %USERPROFILE%\.wslconfig" Foreground="#AAAAAA" FontSize="12"/>
                <TextBlock Name="WslCfgHostText" Text="Host: detecting..." Foreground="#73D96B" FontSize="12" FontWeight="SemiBold" HorizontalAlignment="Right" DockPanel.Dock="Right"/>
            </DockPanel>
        </StackPanel>

        <!-- Hardware-Aware Presets Bar -->
        <Border Grid.Row="1" Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,12">
            <DockPanel>
                <TextBlock Text="Presets:" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,10,0"/>
                <WrapPanel>
                    <Button Name="WslCfgPresetLightBtn" Content="Light (25%)" Padding="10,4" Margin="0,0,8,0" ToolTip="25% host RAM &amp; CPUs, 1GB swap, gradual memory reclaim, sparse VHD."/>
                    <Button Name="WslCfgPresetBalancedBtn" Content="Balanced (50%)" Padding="10,4" Margin="0,0,8,0" ToolTip="50% host RAM &amp; CPUs, gradual memory reclaim, sparse VHD."/>
                    <Button Name="WslCfgPresetHeavyBtn" Content="Heavy (75%)" Padding="10,4" Margin="0,0,8,0" ToolTip="75% host RAM &amp; CPUs, larger swap, memory reclaim disabled."/>
                    <Button Name="WslCfgPresetDefaultsBtn" Content="Reset to Defaults" Padding="10,4" Foreground="#FFB74D" ToolTip="Clears all overrides so WSL2 uses built-in Windows defaults."/>
                </WrapPanel>
            </DockPanel>
        </Border>

        <!-- Settings Form + Live Preview -->
        <ScrollViewer Grid.Row="2" VerticalScrollBarVisibility="Auto" Margin="0,0,0,10">
            <StackPanel>
                <Grid Margin="0,0,0,12">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="16"/>
                        <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>

                    <!-- Left Column: [wsl2] Resources & Features -->
                    <Border Grid.Column="0" Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="12">
                        <StackPanel>
                            <TextBlock Text="Resources &amp; Features ([wsl2])" FontWeight="SemiBold" FontSize="13" Foreground="#0098FF" Margin="0,0,0,10"/>

                            <TextBlock Text="Memory Limit (e.g. 4GB, 8GB; blank = default 50%)" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <TextBox Name="WslCfgMemoryBox" Margin="0,0,0,8" ToolTip="Maximum RAM assigned to the WSL2 VM (e.g. 4GB, 8192MB). Leave blank for WSL default."/>

                            <TextBlock Text="Logical Processors (e.g. 4; blank = all CPUs)" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <TextBox Name="WslCfgProcessorsBox" Margin="0,0,0,8" ToolTip="Number of logical CPU cores assigned to the WSL2 VM. Leave blank for all host CPUs."/>

                            <TextBlock Text="Swap Size (e.g. 2GB, 0 to disable; blank = default)" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <TextBox Name="WslCfgSwapBox" Margin="0,0,0,8" ToolTip="Swap space size for the WSL2 VM (e.g. 2GB, 0). Leave blank for WSL default (25% RAM)."/>

                            <TextBlock Text="Localhost Forwarding" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <ComboBox Name="WslCfgLocalhostCombo" Margin="0,0,0,8" ToolTip="Bind WSL2 ports to Windows localhost automatically.">
                                <ComboBoxItem Content="Default" Tag=""/>
                                <ComboBoxItem Content="true" Tag="true"/>
                                <ComboBoxItem Content="false" Tag="false"/>
                            </ComboBox>

                            <TextBlock Text="Nested Virtualization" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <ComboBox Name="WslCfgNestedVirtCombo" Margin="0,0,0,8" ToolTip="Allow running nested VMs (KVM/QEMU) inside WSL2.">
                                <ComboBoxItem Content="Default" Tag=""/>
                                <ComboBoxItem Content="true" Tag="true"/>
                                <ComboBoxItem Content="false" Tag="false"/>
                            </ComboBox>

                            <TextBlock Text="GUI Applications (WSLg)" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                            <ComboBox Name="WslCfgGuiAppsCombo" ToolTip="Enable or disable Linux GUI app support (WSLg).">
                                <ComboBoxItem Content="Default" Tag=""/>
                                <ComboBoxItem Content="true" Tag="true"/>
                                <ComboBoxItem Content="false" Tag="false"/>
                            </ComboBox>
                        </StackPanel>
                    </Border>

                    <!-- Right Column: Networking & Experimental -->
                    <StackPanel Grid.Column="2">
                        <Border Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="12" Margin="0,0,0,12">
                            <StackPanel>
                                <TextBlock Text="Networking ([wsl2])" FontWeight="SemiBold" FontSize="13" Foreground="#0098FF" Margin="0,0,0,10"/>

                                <TextBlock Text="Networking Mode" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgNetModeCombo" Margin="0,0,0,8" ToolTip="nat (default), mirrored (Win11 22H2+ shares Windows network interfaces), or virtioproxy.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="nat" Tag="nat"/>
                                    <ComboBoxItem Content="mirrored" Tag="mirrored"/>
                                    <ComboBoxItem Content="virtioproxy" Tag="virtioproxy"/>
                                </ComboBox>

                                <TextBlock Text="DNS Tunneling" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgDnsTunnelCombo" Margin="0,0,0,8" ToolTip="Improve VPN/corporate DNS compatibility by tunneling DNS requests through Windows.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="true" Tag="true"/>
                                    <ComboBoxItem Content="false" Tag="false"/>
                                </ComboBox>

                                <TextBlock Text="Windows Firewall Integration" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgFirewallCombo" Margin="0,0,0,8" ToolTip="Allow Windows Firewall rules to filter WSL network traffic.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="true" Tag="true"/>
                                    <ComboBoxItem Content="false" Tag="false"/>
                                </ComboBox>

                                <TextBlock Text="Auto Proxy" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgAutoProxyCombo" ToolTip="Automatically inherit Windows HTTP proxy settings inside WSL.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="true" Tag="true"/>
                                    <ComboBoxItem Content="false" Tag="false"/>
                                </ComboBox>
                            </StackPanel>
                        </Border>

                        <Border Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="12">
                            <StackPanel>
                                <TextBlock Text="Experimental ([experimental])" FontWeight="SemiBold" FontSize="13" Foreground="#0098FF" Margin="0,0,0,10"/>

                                <TextBlock Text="Auto Memory Reclaim" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgReclaimCombo" Margin="0,0,0,8" ToolTip="Automatically release cached WSL2 memory back to Windows (gradual or dropcache).">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="disabled" Tag="disabled"/>
                                    <ComboBoxItem Content="gradual" Tag="gradual"/>
                                    <ComboBoxItem Content="dropcache" Tag="dropcache"/>
                                </ComboBox>

                                <TextBlock Text="Sparse VHD (auto-shrink disk)" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgSparseVhdCombo" Margin="0,0,0,8" ToolTip="Automatically allow newly created WSL2 virtual disks to shrink when files are deleted.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="true" Tag="true"/>
                                    <ComboBoxItem Content="false" Tag="false"/>
                                </ComboBox>

                                <TextBlock Text="Host Address Loopback" FontSize="11" Foreground="#BBBBBB" Margin="0,0,0,3"/>
                                <ComboBox Name="WslCfgHostLoopbackCombo" ToolTip="Allow mirrored-mode WSL2 containers to connect to Windows via host IP address.">
                                    <ComboBoxItem Content="Default" Tag=""/>
                                    <ComboBoxItem Content="true" Tag="true"/>
                                    <ComboBoxItem Content="false" Tag="false"/>
                                </ComboBox>
                            </StackPanel>
                        </Border>
                    </StackPanel>
                </Grid>

                <!-- Read-Only Live INI Preview -->
                <Border Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="10">
                    <StackPanel>
                        <TextBlock Text="Live .wslconfig Preview (custom keys in existing file are preserved)" FontSize="11" FontWeight="SemiBold" Foreground="#AAAAAA" Margin="0,0,0,5"/>
                        <TextBox Name="WslCfgPreviewBox" IsReadOnly="True" AcceptsReturn="True" Height="105" FontFamily="Consolas" FontSize="12"
                                 VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" Background="#1B1B1C" Foreground="#D4D4D4" BorderBrush="#333337"/>
                    </StackPanel>
                </Border>
            </StackPanel>
        </ScrollViewer>

        <!-- Validation Error Banner -->
        <TextBlock Name="WslCfgValidationText" Grid.Row="3" Foreground="#FF6B6B" FontSize="12" FontWeight="SemiBold" TextWrapping="Wrap" Visibility="Collapsed" Margin="0,0,0,8"/>

        <!-- Footer -->
        <DockPanel Grid.Row="4">
            <TextBlock Text="Existing .wslconfig is backed up to .wslconfig.bak before saving." Foreground="#888888" FontSize="11" VerticalAlignment="Center"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right" DockPanel.Dock="Right">
                <Button Name="WslCfgCancelBtn" Content="Cancel" Margin="0,0,8,0"/>
                <Button Name="WslCfgSaveBtn" Content="Save" Margin="0,0,8,0" Foreground="#73D96B"/>
                <Button Name="WslCfgSaveRestartBtn" Content="Save &amp; Restart WSL" Background="#007ACC" BorderBrush="#0098FF"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
'@
}

#endregion

#region Optimize & Customize Catalog Engine (Winhance v26.11.27 + O&O)

$script:OptimizeCatalogCache = $null

function Get-OptimizeCategoryDefinitions {
    return @(
        [PSCustomObject]@{ Id = 'Privacy';            Section = 'OPTIMIZE';  Title = 'Privacy & Security';      Desc = 'Telemetry, ads, Windows/Edge/Office AI, security policies, and O&O app permissions.' }
        [PSCustomObject]@{ Id = 'GamingPerformance';  Section = 'OPTIMIZE';  Title = 'Gaming & Performance';    Desc = 'CPU/GPU scheduling, graphics, network, Xbox, system services, scheduled tasks, and visual effects.' }
        [PSCustomObject]@{ Id = 'Update';             Section = 'OPTIMIZE';  Title = 'Windows Update';          Desc = 'Update policy, delivery optimization, Store updates, and driver/restart behavior.' }
        [PSCustomObject]@{ Id = 'Notifications';      Section = 'OPTIMIZE';  Title = 'Notifications';           Desc = 'System, privacy, security, and lock screen notification controls.' }
        [PSCustomObject]@{ Id = 'Power';              Section = 'OPTIMIZE';  Title = 'Power Management';        Desc = 'Power plans (including Ultimate & Winhance Power Plan), CPU power, sleep, USB, and battery.' }
        [PSCustomObject]@{ Id = 'WindowsTheme';       Section = 'CUSTOMIZE'; Title = 'Windows Theme';           Desc = 'Light/Dark mode, transparency, accent colors, wallpaper, and slideshow settings.' }
        [PSCustomObject]@{ Id = 'Explorer';           Section = 'CUSTOMIZE'; Title = 'File Explorer';           Desc = 'Desktop icons, multitasking, files & folders, associations, This PC, and navigation pane.' }
        [PSCustomObject]@{ Id = 'ContextMenu';        Section = 'CUSTOMIZE'; Title = 'Context Menu';            Desc = 'Classic context menu, Take Ownership, Compress To, Repair & Maintenance, and Troubleshooting menus.' }
        [PSCustomObject]@{ Id = 'Taskbar';            Section = 'CUSTOMIZE'; Title = 'Taskbar';                 Desc = 'Alignment, search box, icons, tray overflow, behavior, and Clean Taskbar.' }
        [PSCustomObject]@{ Id = 'StartMenu';          Section = 'CUSTOMIZE'; Title = 'Start Menu';              Desc = 'Layout, pins, recommendations, pinned folders, and Clean Start Menu.' }
        [PSCustomObject]@{ Id = 'TimeRegionLanguage'; Section = 'CUSTOMIZE'; Title = 'Time, Region & Language'; Desc = 'Time sync, time zone, regional formats, display language, and keyboard layout.' }
        [PSCustomObject]@{ Id = 'Sound';              Section = 'CUSTOMIZE'; Title = 'Sound';                   Desc = 'System sound scheme, startup sound, and communications audio ducking.' }
    )
}

function Get-WindowsBuildNumber {
    param([int]$OverrideBuild = 0)
    if ($OverrideBuild -gt 0) { return $OverrideBuild }
    try { return [int][Environment]::OSVersion.Version.Build } catch { return 22631 }
}

function Get-OptimizeCatalogRawB64 {
    return @'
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
ZeyhYCLALMFg0Mee4gLPMB7XRDTrgvYFOlpkhB1jVgxXkegtsJqo1XWFeqEQ2V3oIh5Kf9AcLToxp0R3qOaBtiCXxcwwxk+f6S3GVaMN6kV9MxSLjZuGdX8Q
vZaP4vA9BjUt2KcPX4bNLuwCJClhDqKZKFiB+2s6tB/oesOBEJb/H0sZa1OBBlbUZCMiULEHOdMZQiKEwO7chsgE2KgEduOY2hQZs1QwfTQb0H9bDJ9fVdXz
vy/U6unZZX1bFEM/NMzZRqSbMVNe6lHkwahsawbffjxqY5A63ytiAXZMzbpPwOcg9m+5H/KG8UdugsVNgc5J7oHT7aYwPA9+o9bDW279Xtu2F5qWa95oKSvI
cA7b1PW4ISMHOAo5C37rFHJ/cLJUVbWiqnWV/1NXz9RqvjJR1UYf/npmfmjf65fVgf0ev9Y+mmfXjTNVtId+/RP8w5+n7+3P0L6Sq7y7rjc+0kvHy9KT1vDb
rTr41LBGb5LJx3fmRaH4+V32NvXn/buKmvqStt5Zb6a1fr9ufTvJXJZL9MP7x4fupKSOz0rqh5pagdGr6kUdFnX2TlU/tGG+oVqpAN1Ub2EJE/W20lf7tUoF
fqh+UOv1iXr2ru83VC/UE/UWdjT58EHt9++DrrLhhnO8+/BnP1eqfAGZU26df2m1+qe3V6WTpnU56VVu3zQKekrvX5Ss3sW4Xf7afCwNK2cXk07/67A7+jS5
cDvFWzXbPL0onnxVP+upj/2a17yuNPqt9kX99t31uX7d6F+1Lk5v331oJ7MfS3Zu0hgO+mn1/RXtvL+6qha+XpycVa/bxffXj5NOo3JSLZf0BhD1p/5gdOkM
vpxWzz68n5S/DAapVL9ycpUZJ8v528+PfatTea/qb666n7Vvk7TRr7w5vZ9++/O69a19fUNPxnX1dPLm/ua24N7cau+Tjyfq5dcri44/9x+b45pbLU4/e6MP
Q10rFJyLyYf7aupE74zPiuVe7kwtX96fOMOPV+/7pmplsv2bsdZP2f1KpukU63oqlTZvPsMP0KfUGb/7nP9aVdVeh9YKeaNW7Z9/6H4b5758GdpnaqXs5S6d
4W23ak8+94sZ+mV4M3Tff7toDj60+sns58lp7/JD4Sqndt6ZowtcT8m5+DCtV6aVB2fqPtbOPpyenbx5+Pqt/rGi6v1O4Y1zcX17cq0m1dQ00766cHP1/Fcg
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
30rxt4gjqtHaXyP3Px68stT+/e8nE2C0U9xABQA=
'@
}

function Get-OptProp {
    param($Obj, [string]$Key)
    if ($null -eq $Obj) { return $null }
    if ($Obj -is [System.Collections.IDictionary]) {
        if (([System.Collections.IDictionary]$Obj).Contains($Key)) { return $Obj[$Key] }
        return $null
    }
    $p = $Obj.PSObject.Properties[$Key]
    if ($null -ne $p) { return $p.Value }
    return $null
}

function Get-OptimizeCatalog {
    param([switch]$ForceReload)
    if (-not $ForceReload -and $null -ne $script:OptimizeCatalogCache) {
        return $script:OptimizeCatalogCache
    }
    $b64 = (Get-OptimizeCatalogRawB64) -replace '\s+', ''
    $gzBytes = [Convert]::FromBase64String($b64)
    $msIn = New-Object System.IO.MemoryStream(, $gzBytes)
    $gz = New-Object System.IO.Compression.GZipStream($msIn, [System.IO.Compression.CompressionMode]::Decompress)
    $sr = New-Object System.IO.StreamReader($gz, [System.Text.Encoding]::UTF8)
    $jsonText = $sr.ReadToEnd()
    $sr.Close(); $gz.Close(); $msIn.Close()

    Add-Type -AssemblyName System.Web.Extensions -ErrorAction SilentlyContinue
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = 10485760
    $raw = $ser.DeserializeObject($jsonText)
    $jsonText = $null

    $byId = @{}
    $byFeature = @{}
    $taskPaths = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
    $cats = Get-OptimizeCategoryDefinitions
    foreach ($c in $cats) { $byFeature[$c.Id] = New-Object System.Collections.ArrayList }

    $settingsList = @($raw['s'])
    foreach ($s in $settingsList) {
        $byId[$s['id']] = $s
        $fid = $s['f']
        if (-not $byFeature.ContainsKey($fid)) {
            $byFeature[$fid] = New-Object System.Collections.ArrayList
        }
        [void]$byFeature[$fid].Add($s)
        foreach ($matKey in @('m', 'm10')) {
            if ($s.ContainsKey($matKey) -and $null -ne $s[$matKey]) {
                foreach ($t in @($s[$matKey]['tg'])) {
                    if ($t['k'] -eq 'ScheduledTask' -and $t['p']) {
                        [void]$taskPaths.Add([string]$t['p'])
                    }
                }
            }
        }
    }

    $script:OptimizeCatalogCache = [PSCustomObject]@{
        Version    = [string]$raw['v']
        Settings   = $settingsList
        ById       = $byId
        ByFeature  = $byFeature
        Categories = $cats
        TaskPaths  = @($taskPaths)
    }
    return $script:OptimizeCatalogCache
}

function Get-OptimizeRegistryMap {
    # Compatibility wrapper returning all catalog settings
    return (Get-OptimizeCatalog).Settings
}

function Test-OptimizeSettingAvailable {
    param(
        [Parameter(Mandatory = $true)]$Setting,
        [int]$Build = 0
    )
    $bNum = Get-WindowsBuildNumber -OverrideBuild $Build
    $builds = Get-OptProp $Setting 'b'
    if ($null -eq $builds -or @($builds).Count -eq 0) {
        return $true
    }
    foreach ($range in @($builds)) {
        $minOk = $true
        $maxOk = $true
        $rMin = Get-OptProp $range 'min'
        $rMax = Get-OptProp $range 'max'
        if ($null -ne $rMin) { $minOk = ($bNum -ge [int]$rMin) }
        if ($null -ne $rMax) { $maxOk = ($bNum -le [int]$rMax) }
        if ($minOk -and $maxOk) { return $true }
    }
    return $false
}

function Resolve-OptimizeSettingMatrix {
    param(
        [Parameter(Mandatory = $true)]$Setting,
        [int]$Build = 0
    )
    $bNum = Get-WindowsBuildNumber -OverrideBuild $Build
    $m10 = Get-OptProp $Setting 'm10'
    if ($bNum -lt 22000 -and $null -ne $m10) {
        return $m10
    }
    return (Get-OptProp $Setting 'm')
}

function ConvertTo-PSRegistryPath {
    param([string]$RegPath)
    if ([string]::IsNullOrWhiteSpace($RegPath)) { return '' }
    $p = $RegPath.Trim()
    if ($p -match '^HKEY_CURRENT_USER\\(.*)$')   { return 'HKCU:\' + $Matches[1] }
    if ($p -match '^HKEY_CURRENT_USER$')         { return 'HKCU:\' }
    if ($p -match '^HKCU\\(.*)$')                { return 'HKCU:\' + $Matches[1] }
    if ($p -match '^HKEY_LOCAL_MACHINE\\(.*)$')  { return 'HKLM:\' + $Matches[1] }
    if ($p -match '^HKEY_LOCAL_MACHINE$')        { return 'HKLM:\' }
    if ($p -match '^HKLM\\(.*)$')                { return 'HKLM:\' + $Matches[1] }
    if ($p -match '^HKEY_CLASSES_ROOT\\(.*)$')   { return 'Registry::HKEY_CLASSES_ROOT\' + $Matches[1] }
    if ($p -match '^HKCR\\(.*)$')                { return 'Registry::HKEY_CLASSES_ROOT\' + $Matches[1] }
    if ($p -match '^HKEY_USERS\\(.*)$')          { return 'Registry::HKEY_USERS\' + $Matches[1] }
    if ($p -match '^HKU\\(.*)$')                 { return 'Registry::HKEY_USERS\' + $Matches[1] }
    if ($p -match '^HKEY_CURRENT_CONFIG\\(.*)$') { return 'Registry::HKEY_CURRENT_CONFIG\' + $Matches[1] }
    return $p
}

function Parse-OptimizeCellSpec {
    param([string]$CellText)
    if ($null -eq $CellText) {
        return [PSCustomObject]@{ Op = 'Skip'; Value = $null; AllowAbsent = $true }
    }
    $raw = $CellText.Trim()
    if ($raw -eq '') {
        return [PSCustomObject]@{ Op = 'Skip'; Value = $null; AllowAbsent = $true }
    }
    if ($raw -match '^deletes?\s+value$' -or $raw -match '^not\s+set$' -or $raw -match '^removed?$') {
        return [PSCustomObject]@{ Op = 'DeleteValue'; Value = $null; AllowAbsent = $true }
    }
    if ($raw -match '^deletes?\s+key$' -or $raw -match '^key\s+absent$' -or $raw -match '^no\s+key$') {
        return [PSCustomObject]@{ Op = 'DeleteKey'; Value = $null; AllowAbsent = $true }
    }
    if ($raw -match '^key\s+exists$' -or $raw -match '^creates?\s+key$') {
        return [PSCustomObject]@{ Op = 'EnsureKey'; Value = ''; AllowAbsent = $false }
    }
    $allowAbsent = $false
    if ($raw -match '^(.*?)\s*\(or not set\)$') {
        $allowAbsent = $true
        $raw = $Matches[1].Trim()
    }
    if ($raw -eq '(empty)' -or $raw -eq '""' -or $raw -eq "''") {
        $raw = ''
    } elseif ($raw.Length -ge 2 -and (($raw.StartsWith('"') -and $raw.EndsWith('"')) -or ($raw.StartsWith("'") -and $raw.EndsWith("'")))) {
        $raw = $raw.Substring(1, $raw.Length - 2)
    }
    return [PSCustomObject]@{ Op = 'Set'; Value = $raw; AllowAbsent = $allowAbsent }
}

function ConvertFrom-OptimizeHexBytes {
    param([string]$HexText)
    if ([string]::IsNullOrWhiteSpace($HexText)) { return [byte[]]@() }
    $clean = $HexText -replace '0x', '' -replace '[^0-9A-Fa-f]', ''
    if ($clean.Length -eq 0 -or ($clean.Length % 2) -ne 0) { return $null }
    $bytes = New-Object byte[] ($clean.Length / 2)
    for ($i = 0; $i -lt $bytes.Length; $i++) {
        $bytes[$i] = [Convert]::ToByte($clean.Substring($i * 2, 2), 16)
    }
    return $bytes
}

function Compare-OptimizeRegistryValue {
    param(
        $ActualValue,
        [bool]$ValueExists,
        [bool]$KeyExists,
        [string]$ValueType,
        [Parameter(Mandatory = $true)]$Spec
    )
    switch ($Spec.Op) {
        'Skip'        { return $true }
        'DeleteKey'   { return (-not $KeyExists) }
        'EnsureKey'   { return $KeyExists }
        'DeleteValue' { return (-not $KeyExists -or -not $ValueExists) }
        'Set' {
            if (-not $KeyExists -or -not $ValueExists) {
                return [bool]$Spec.AllowAbsent
            }
            $exp = [string]$Spec.Value
            switch -Regex ($ValueType) {
                '^(DWord|REG_DWORD)$' {
                    try {
                        $expLong = if ($exp -match '^0x([0-9a-fA-F]+)$') { [Convert]::ToInt64($Matches[1], 16) } else { [int64]$exp }
                        $actLong = [int64]$ActualValue
                        if ($actLong -lt 0) { $actUnsigned = [uint32]([BitConverter]::ToUInt32([BitConverter]::GetBytes([int32]$actLong), 0)) } else { $actUnsigned = [uint64]$actLong }
                        if ($expLong -lt 0) { $expUnsigned = [uint32]([BitConverter]::ToUInt32([BitConverter]::GetBytes([int32]$expLong), 0)) } else { $expUnsigned = [uint64]$expLong }
                        return ($actLong -eq $expLong -or $actUnsigned -eq $expUnsigned)
                    } catch {
                        return ("$ActualValue" -eq $exp)
                    }
                }
                '^(QWord|REG_QWORD)$' {
                    try {
                        $expQ = if ($exp -match '^0x([0-9a-fA-F]+)$') { [Convert]::ToInt64($Matches[1], 16) } else { [int64]$exp }
                        return ([int64]$ActualValue -eq $expQ)
                    } catch { return ("$ActualValue" -eq $exp) }
                }
                '^Binary$' {
                    $expBytes = ConvertFrom-OptimizeHexBytes -HexText $exp
                    if ($null -eq $expBytes -or $null -eq $ActualValue) { return $false }
                    $actBytes = [byte[]]$ActualValue
                    if ($actBytes.Length -ne $expBytes.Length) { return $false }
                    for ($i = 0; $i -lt $actBytes.Length; $i++) {
                        if ($actBytes[$i] -ne $expBytes[$i]) { return $false }
                    }
                    return $true
                }
                '^MultiString$' {
                    $actStr = if ($ActualValue -is [array]) { $ActualValue -join "`n" } else { "$ActualValue" }
                    return ($actStr -eq $exp)
                }
                '^None$' {
                    return $KeyExists
                }
                default {
                    return ("$ActualValue" -ieq $exp)
                }
            }
        }
    }
    return $false
}

function Get-ActivePowerSettingsCache {
    $cache = @{ ActiveGuid = ''; Values = @{} }
    try {
        $actOut = & powercfg /getactivescheme 2>$null
        if ($actOut -match '([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})') {
            $cache.ActiveGuid = $Matches[1].ToLowerInvariant()
        }
        $qOut = & powercfg /query SCHEME_CURRENT 2>$null
        $curSub = ''
        $curSet = ''
        $curAc = $null
        $curDc = $null
        foreach ($line in $qOut) {
            if ($line -match 'Subgroup GUID:\s*([0-9a-fA-F-]{36})') {
                if ($curSub -and $curSet -and $null -ne $curAc) {
                    $cache.Values["$curSub|$curSet"] = @{ AC = $curAc; DC = $curDc }
                }
                $curSub = $Matches[1].ToLowerInvariant()
                $curSet = ''; $curAc = $null; $curDc = $null
            } elseif ($line -match 'Power Setting GUID:\s*([0-9a-fA-F-]{36})') {
                if ($curSub -and $curSet -and $null -ne $curAc) {
                    $cache.Values["$curSub|$curSet"] = @{ AC = $curAc; DC = $curDc }
                }
                $curSet = $Matches[1].ToLowerInvariant()
                $curAc = $null; $curDc = $null
            } elseif ($line -match 'Current AC Power Setting Index:\s*0x([0-9a-fA-F]+)') {
                $curAc = [Convert]::ToInt64($Matches[1], 16)
            } elseif ($line -match 'Current DC Power Setting Index:\s*0x([0-9a-fA-F]+)') {
                $curDc = [Convert]::ToInt64($Matches[1], 16)
            }
        }
        if ($curSub -and $curSet -and $null -ne $curAc) {
            $cache.Values["$curSub|$curSet"] = @{ AC = $curAc; DC = $curDc }
        }
    } catch {}
    return $cache
}

function Get-OptimizeRegistryValueFast {
    param(
        [string]$RegPath,
        [string]$ValueName,
        [string]$ValueType
    )
    $res = [PSCustomObject]@{ Kind = 'Registry'; KeyExists = $false; ValExists = $false; Value = $null; Type = $ValueType }
    if ([string]::IsNullOrWhiteSpace($RegPath)) { return $res }
    $idx = $RegPath.IndexOf('\')
    if ($idx -lt 0) { return $res }
    $hive = $RegPath.Substring(0, $idx)
    $sub = $RegPath.Substring($idx + 1)
    $base = switch ($hive) {
        'HKEY_CURRENT_USER'   { [Microsoft.Win32.Registry]::CurrentUser }
        'HKCU'                { [Microsoft.Win32.Registry]::CurrentUser }
        'HKEY_LOCAL_MACHINE'  { [Microsoft.Win32.Registry]::LocalMachine }
        'HKLM'                { [Microsoft.Win32.Registry]::LocalMachine }
        'HKEY_CLASSES_ROOT'   { [Microsoft.Win32.Registry]::ClassesRoot }
        'HKCR'                { [Microsoft.Win32.Registry]::ClassesRoot }
        'HKEY_USERS'          { [Microsoft.Win32.Registry]::Users }
        'HKU'                 { [Microsoft.Win32.Registry]::Users }
        'HKEY_CURRENT_CONFIG' { [Microsoft.Win32.Registry]::CurrentConfig }
        default { $null }
    }
    if ($null -eq $base) { return $res }
    $key = $null
    try {
        $key = $base.OpenSubKey($sub, $false)
        if ($null -ne $key) {
            $res.KeyExists = $true
            if ($ValueType -ne 'None') {
                $pn = if ($ValueName -eq '(Default)' -or $ValueName -eq '@') { '' } else { $ValueName }
                $sentinel = [object]::new()
                $val = $key.GetValue($pn, $sentinel, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                if (-not [object]::ReferenceEquals($val, $sentinel)) {
                    $res.ValExists = $true
                    $res.Value = $val
                }
            }
        }
    } catch {} finally {
        if ($null -ne $key) { $key.Dispose() }
    }
    return $res
}

function Get-ScheduledTasksStateCache {
    param([string[]]$TaskPaths = @())
    $cache = @{}
    $svc = $null
    try {
        $svc = New-Object -ComObject Schedule.Service
        $svc.Connect()
        if ($null -eq $TaskPaths -or $TaskPaths.Count -eq 0) {
            $cat = Get-OptimizeCatalog
            $TaskPaths = $cat.TaskPaths
        }
        $folderCache = @{}
        foreach ($tp in $TaskPaths) {
            if ([string]::IsNullOrWhiteSpace($tp)) { continue }
            $norm = if ($tp.StartsWith('\')) { $tp } else { '\' + $tp }
            $dir = Split-Path -Path $norm -Parent
            $name = Split-Path -Path $norm -Leaf
            if ([string]::IsNullOrEmpty($dir)) { $dir = '\' }
            try {
                if (-not $folderCache.ContainsKey($dir)) {
                    $folderCache[$dir] = $svc.GetFolder($dir)
                }
                $folder = $folderCache[$dir]
                if ($null -ne $folder) {
                    $task = $folder.GetTask($name)
                    if ($null -ne $task) {
                        $stateStr = if ($task.Enabled) { 'Enabled' } else { 'Disabled' }
                        $cache[$norm.ToLowerInvariant()] = $stateStr
                        $cache[$tp.ToLowerInvariant()] = $stateStr
                    }
                }
            } catch {}
        }
    } catch {} finally {
        if ($null -ne $svc) {
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($svc) } catch {}
        }
    }
    return $cache
}

function Get-OptimizeSettingState {
    param(
        [Parameter(Mandatory = $true)]$Setting,
        [int]$Build = 0,
        [hashtable]$PowerCache = $null,
        [hashtable]$TaskCache = $null
    )
    $mat = Resolve-OptimizeSettingMatrix -Setting $Setting -Build $Build
    if ($null -eq $mat) { return $null }

    # Special KeyedSelection live readers for Windows-supplied lists
    switch ($Setting.id) {
        'region-time-zone'        { try { return [TimeZoneInfo]::Local.Id } catch { return $null } }
        'region-format'           { try { return [System.Globalization.CultureInfo]::CurrentCulture.Name } catch { return $null } }
        'region-home-location'    { $r = Get-OptimizeRegistryValueFast 'HKEY_CURRENT_USER\Control Panel\International\Geo' 'Nation' 'String'; return $(if ($r.ValExists) { [string]$r.Value } else { $null }) }
        'region-display-language' { try { return [System.Globalization.CultureInfo]::CurrentUICulture.Name } catch { return $null } }
        'region-system-locale'    { try { return [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { return $null } }
        'region-short-date'       { $r = Get-OptimizeRegistryValueFast 'HKEY_CURRENT_USER\Control Panel\International' 'sShortDate' 'String'; return $(if ($r.ValExists) { [string]$r.Value } else { $null }) }
        'theme-wallpaper-picture' { $r = Get-OptimizeRegistryValueFast 'HKEY_CURRENT_USER\Control Panel\Desktop' 'WallPaper' 'String'; return $(if ($r.ValExists) { [string]$r.Value } else { '' }) }
        'theme-wallpaper-color'   { $r = Get-OptimizeRegistryValueFast 'HKEY_CURRENT_USER\Control Panel\Colors' 'Background' 'String'; return $(if ($r.ValExists) { [string]$r.Value } else { '0 0 0' }) }
    }

    $targets = @($mat.tg)
    $options = @($mat.op)

    # PowerPlan detection
    if ($targets.Count -eq 1 -and $targets[0].k -eq 'PowerPlan') {
        $actGuid = if ($PowerCache -and $PowerCache.ActiveGuid) { $PowerCache.ActiveGuid } else { (Get-ActivePowerSettingsCache).ActiveGuid }
        if ($actGuid) {
            foreach ($opt in $options) {
                if ($opt.v.Count -gt 0 -and $opt.v[0].ToLowerInvariant() -eq $actGuid) {
                    return [string]$opt.l
                }
            }
            return $actGuid
        }
        return $null
    }

    # Slider (PowerCfg numeric value)
    if ($Setting.c -eq 'Slider' -and $targets.Count -ge 1 -and $targets[0].k -eq 'Power') {
        $key = "$($targets[0].sg.ToLowerInvariant())|$($targets[0].st.ToLowerInvariant())"
        if ($PowerCache -and $PowerCache.Values.ContainsKey($key)) {
            $rawVal = [int64]$PowerCache.Values[$key].AC
            if ((Get-OptProp $targets[0] 'u') -eq 'Minutes') {
                return [int][Math]::Round($rawVal / 60.0)
            }
            return [int]$rawVal
        }
        return $null
    }

    # TextBox (e.g. theme-wallpaper-album)
    if ($Setting.c -eq 'TextBox') {
        return ''
    }

    if ($targets.Count -eq 0 -or $options.Count -eq 0) { return $null }

    # Read all targets once using direct .NET Registry API
    $readings = @()
    foreach ($t in $targets) {
        if ($t.k -eq 'Registry') {
            $readings += Get-OptimizeRegistryValueFast -RegPath $t.p -ValueName $t.n -ValueType $t.t
        } elseif ($t.k -eq 'ScheduledTask') {
            $taskKey = $t.p.ToLowerInvariant()
            $st = $null
            if ($TaskCache) {
                if ($TaskCache.ContainsKey($taskKey)) { $st = $TaskCache[$taskKey] }
                elseif ($TaskCache.ContainsKey(('\' + $taskKey.TrimStart('\')))) { $st = $TaskCache['\' + $taskKey.TrimStart('\')] }
            }
            $readings += [PSCustomObject]@{ Kind = 'ScheduledTask'; State = $st }
        } elseif ($t.k -eq 'Power') {
            $pKey = "$($t.sg.ToLowerInvariant())|$($t.st.ToLowerInvariant())"
            $pVal = if ($PowerCache -and $PowerCache.Values.ContainsKey($pKey)) { $PowerCache.Values[$pKey].AC } else { $null }
            $readings += [PSCustomObject]@{ Kind = 'Power'; Value = $pVal }
        } else {
            $readings += [PSCustomObject]@{ Kind = $t.k; Value = $null }
        }
    }

    # Match options (prefer exact match over AllowAbsent fallback)
    $fallbackMatch = $null
    foreach ($opt in $options) {
        $allMatch = $true
        $usedAbsentFallback = $false
        $vals = @($opt.v)
        for ($i = 0; $i -lt $targets.Count; $i++) {
            $cellText = if ($i -lt $vals.Count) { [string]$vals[$i] } else { '' }
            $rd = $readings[$i]
            if ($rd.Kind -eq 'Registry') {
                $spec = Parse-OptimizeCellSpec -CellText $cellText
                if (-not (Compare-OptimizeRegistryValue -ActualValue $rd.Value -ValueExists $rd.ValExists -KeyExists $rd.KeyExists -ValueType $rd.Type -Spec $spec)) {
                    $allMatch = $false; break
                }
                if ($spec.Op -eq 'Set' -and $spec.AllowAbsent -and (-not $rd.KeyExists -or -not $rd.ValExists)) {
                    $usedAbsentFallback = $true
                }
            } elseif ($rd.Kind -eq 'ScheduledTask') {
                if ([string]::IsNullOrEmpty($cellText)) { continue }
                if ($null -eq $rd.State) { $allMatch = $false; break }
                if ($rd.State -ine $cellText.Trim()) { $allMatch = $false; break }
            } elseif ($rd.Kind -eq 'Power') {
                if ([string]::IsNullOrEmpty($cellText)) { continue }
                if ($null -eq $rd.Value) { $allMatch = $false; break }
                try {
                    if ([int64]$rd.Value -ne [int64]$cellText) { $allMatch = $false; break }
                } catch { $allMatch = $false; break }
            }
        }
        if ($allMatch) {
            if (-not $usedAbsentFallback) { return [string]$opt.l }
            if ($null -eq $fallbackMatch) { $fallbackMatch = [string]$opt.l }
        }
    }
    return $fallbackMatch
}

function Get-OptimizeDiffPlan {
    param(
        [Parameter(Mandatory = $true)][hashtable]$CurrentStates,
        [Parameter(Mandatory = $true)][hashtable]$PendingChanges,
        [int]$Build = 0,
        $Catalog = $null
    )
    $cat = if ($null -ne $Catalog) { $Catalog } else { Get-OptimizeCatalog }
    $plan = New-Object System.Collections.ArrayList
    foreach ($id in $PendingChanges.Keys) {
        if (-not $cat.ById.ContainsKey($id)) { continue }
        $setting = $cat.ById[$id]
        $newVal = $PendingChanges[$id]
        $oldVal = if ($CurrentStates.ContainsKey($id)) { $CurrentStates[$id] } else { $null }
        if ($setting.c -ne 'Action' -and "$oldVal" -eq "$newVal") { continue }
        $mat = Resolve-OptimizeSettingMatrix -Setting $setting -Build $Build
        [void]$plan.Add([PSCustomObject]@{
            Id       = $id
            Setting  = $setting
            Matrix   = $mat
            OldValue = $oldVal
            NewValue = $newVal
        })
    }
    return , @($plan)
}

function Send-ShellSettingChange {
    try {
        if (-not ('WinToolsShellNative' -as [type])) {
            Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class WinToolsShellNative {
    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, UIntPtr wParam, string lParam, uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);
    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    public static extern bool SystemParametersInfo(uint uiAction, uint uiParam, string pvParam, uint fWinIni);
}
"@ -ErrorAction SilentlyContinue
        }
        $res = [UIntPtr]::Zero
        [void][WinToolsShellNative]::SendMessageTimeout([IntPtr]0xffff, 0x001A, [UIntPtr]::Zero, 'ImmersiveColorSet', 2, 1000, [ref]$res)
        [void][WinToolsShellNative]::SendMessageTimeout([IntPtr]0xffff, 0x001A, [UIntPtr]::Zero, 'Environment', 2, 1000, [ref]$res)
    } catch {}
}

function Invoke-OptimizeSettingApply {
    param(
        [Parameter(Mandatory = $true)]$Setting,
        [Parameter(Mandatory = $true)]$Matrix,
        $TargetValue,
        [bool]$IsAdmin = $true
    )
    $result = [PSCustomObject]@{
        Id                   = $Setting.id
        Name                 = $Setting.n
        Success              = $true
        Skipped              = $false
        Error                = ''
        NeedsExplorerRestart = ((Get-OptProp $Matrix 'rr') -eq 'explorer')
        NeedsShellBroadcast  = ($Setting.f -in @('WindowsTheme', 'Explorer', 'Taskbar', 'TimeRegionLanguage', 'Sound'))
    }

    if ((Get-OptProp $Setting 'a') -eq 1 -and -not $IsAdmin) {
        $result.Success = $false
        $result.Skipped = $true
        $result.Error = 'Requires Administrator privileges'
        return $result
    }

    try {
        # Special KeyedSelection live writers
        switch ($Setting.id) {
            'region-time-zone' {
                Set-TimeZone -Id ([string]$TargetValue) -ErrorAction Stop
                return $result
            }
            'region-format' {
                Set-Culture -CultureInfo ([string]$TargetValue) -ErrorAction Stop
                return $result
            }
            'region-home-location' {
                Set-WinHomeLocation -GeoId ([int]$TargetValue) -ErrorAction Stop
                return $result
            }
            'region-display-language' {
                Set-WinUILanguageOverride -Language ([string]$TargetValue) -ErrorAction Stop
                return $result
            }
            'region-system-locale' {
                Set-WinSystemLocale -SystemLocale ([string]$TargetValue) -ErrorAction Stop
                return $result
            }
            'region-short-date' {
                Set-ItemProperty -Path 'HKCU:\Control Panel\International' -Name 'sShortDate' -Value ([string]$TargetValue) -Type String -ErrorAction Stop
                return $result
            }
            'theme-wallpaper-picture' {
                $wpPath = [string]$TargetValue
                if (-not (Test-Path -LiteralPath $wpPath)) { throw "Wallpaper file not found: $wpPath" }
                Set-ItemProperty -Path 'HKCU:\Control Panel\Desktop' -Name 'WallPaper' -Value $wpPath -Type String -ErrorAction Stop
                Send-ShellSettingChange
                [void][WinToolsShellNative]::SystemParametersInfo(0x0014, 0, $wpPath, 3)
                return $result
            }
            'theme-wallpaper-color' {
                $rgb = [string]$TargetValue
                Set-ItemProperty -Path 'HKCU:\Control Panel\Colors' -Name 'Background' -Value $rgb -Type String -ErrorAction Stop
                Set-ItemProperty -Path 'HKCU:\Control Panel\Desktop' -Name 'WallPaper' -Value '' -Type String -ErrorAction Stop
                Send-ShellSettingChange
                [void][WinToolsShellNative]::SystemParametersInfo(0x0014, 0, '', 3)
                return $result
            }
        }

        $targets = @($Matrix.tg)
        $options = @($Matrix.op)

        # PowerPlan activation
        if ($targets.Count -eq 1 -and $targets[0].k -eq 'PowerPlan') {
            $guid = [string]$TargetValue
            $matchedOpt = $options | Where-Object { $_.l -eq $guid } | Select-Object -First 1
            if ($matchedOpt -and $matchedOpt.v.Count -gt 0) { $guid = [string]$matchedOpt.v[0] }

            $existing = (& powercfg /list 2>$null) -join "`n"
            if ($existing -notmatch [regex]::Escape($guid)) {
                if ($guid -ieq 'e9a42b02-d5df-448d-aa00-03f14749eb61') {
                    & powercfg /duplicatescheme e9a42b02-d5df-448d-aa00-03f14749eb61 2>$null | Out-Null
                } elseif ($guid -ieq '57696e68-616e-6365-506f-776572000000') {
                    # Create Winhance Power Plan cloned from High Performance with its dedicated GUID
                    & powercfg /duplicatescheme 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c 57696e68-616e-6365-506f-776572000000 2>$null | Out-Null
                    & powercfg /changename 57696e68-616e-6365-506f-776572000000 "Winhance Power Plan" "Optimized performance power plan from Winhance" 2>$null | Out-Null
                } elseif ($guid -ieq '8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c') {
                    & powercfg /duplicatescheme 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c 2>$null | Out-Null
                }
            }
            $act = & powercfg /setactive $guid 2>&1
            if ($LASTEXITCODE -ne 0) { throw "powercfg /setactive failed: $act" }
            return $result
        }

        # Slider (PowerCfg numeric value)
        if ($Setting.c -eq 'Slider' -and $targets.Count -ge 1 -and $targets[0].k -eq 'Power') {
            $numVal = [int64]$TargetValue
            if ((Get-OptProp $targets[0] 'u') -eq 'Minutes') {
                $numVal = $numVal * 60
            }
            $sg = $targets[0].sg; $st = $targets[0].st
            & powercfg /setacvalueindex SCHEME_CURRENT $sg $st $numVal 2>&1 | Out-Null
            & powercfg /setdcvalueindex SCHEME_CURRENT $sg $st $numVal 2>&1 | Out-Null
            & powercfg /setactive SCHEME_CURRENT 2>&1 | Out-Null
            return $result
        }

        # Find chosen option object (for Toggle / Selection / KeyedSelection)
        $chosenOpt = $null
        if ($Setting.c -ne 'Action' -and $Setting.c -ne 'TextBox') {
            $chosenOpt = $options | Where-Object { $_.l -eq [string]$TargetValue } | Select-Object -First 1
            if ($null -eq $chosenOpt -and $options.Count -gt 0) {
                throw "Option '$TargetValue' not found for setting '$($Setting.id)'."
            }
        }

        # Apply targets
        $serviceToSync = @()
        if ($null -ne $chosenOpt) {
            $vals = @($chosenOpt.v)
            for ($i = 0; $i -lt $targets.Count; $i++) {
                $t = $targets[$i]
                $cellText = if ($i -lt $vals.Count) { [string]$vals[$i] } else { '' }
                if ($t.k -eq 'Registry') {
                    $psPath = ConvertTo-PSRegistryPath -RegPath $t.p
                    $spec = Parse-OptimizeCellSpec -CellText $cellText
                    switch ($spec.Op) {
                        'Skip' { continue }
                        'DeleteKey' {
                            if (Test-Path -LiteralPath $psPath) {
                                Remove-Item -LiteralPath $psPath -Recurse -Force -ErrorAction Stop
                            }
                        }
                        'EnsureKey' {
                            if (-not (Test-Path -LiteralPath $psPath)) {
                                New-Item -Path $psPath -Force -ErrorAction Stop | Out-Null
                            }
                        }
                        'DeleteValue' {
                            if (Test-Path -LiteralPath $psPath) {
                                $propName = if ($t.n -eq '(Default)' -or $t.n -eq '@') { '(default)' } else { $t.n }
                                Remove-ItemProperty -LiteralPath $psPath -Name $propName -Force -ErrorAction SilentlyContinue
                            }
                        }
                        'Set' {
                            if (-not (Test-Path -LiteralPath $psPath)) {
                                New-Item -Path $psPath -Force -ErrorAction Stop | Out-Null
                            }
                            $propName = if ($t.n -eq '(Default)' -or $t.n -eq '@') { '(default)' } else { $t.n }
                            $rawVal = [string]$spec.Value
                            switch -Regex ($t.t) {
                                '^(DWord|REG_DWORD)$' {
                                    $v64 = if ($rawVal -match '^0x([0-9a-fA-F]+)$') { [Convert]::ToInt64($Matches[1], 16) } else { [int64]$rawVal }
                                    $v32 = if ($v64 -gt [int32]::MaxValue) { [BitConverter]::ToInt32([BitConverter]::GetBytes([uint32]$v64), 0) } else { [int32]$v64 }
                                    Set-ItemProperty -LiteralPath $psPath -Name $propName -Value $v32 -Type DWord -Force -ErrorAction Stop
                                }
                                '^(QWord|REG_QWORD)$' {
                                    $v64 = if ($rawVal -match '^0x([0-9a-fA-F]+)$') { [Convert]::ToInt64($Matches[1], 16) } else { [int64]$rawVal }
                                    Set-ItemProperty -LiteralPath $psPath -Name $propName -Value $v64 -Type QWord -Force -ErrorAction Stop
                                }
                                '^Binary$' {
                                    $bytes = ConvertFrom-OptimizeHexBytes -HexText $rawVal
                                    if ($null -eq $bytes) { throw "Invalid binary hex value: $rawVal" }
                                    Set-ItemProperty -LiteralPath $psPath -Name $propName -Value $bytes -Type Binary -Force -ErrorAction Stop
                                }
                                '^MultiString$' {
                                    $arr = @($rawVal -split "`r?`n")
                                    Set-ItemProperty -LiteralPath $psPath -Name $propName -Value $arr -Type MultiString -Force -ErrorAction Stop
                                }
                                '^None$' {
                                    # Key already ensured above
                                }
                                default {
                                    Set-ItemProperty -LiteralPath $psPath -Name $propName -Value $rawVal -Type String -Force -ErrorAction Stop
                                }
                            }
                            # Track service Start changes so we can also stop/start the service
                            if ($t.p -match 'SYSTEM\\CurrentControlSet\\Services\\([^\\]+)$' -and $t.n -ieq 'Start') {
                                $serviceToSync += @{ Name = $Matches[1]; StartVal = $rawVal }
                            }
                        }
                    }
                } elseif ($t.k -eq 'ScheduledTask') {
                    $taskFull = $t.p
                    $taskDir = Split-Path -Path $taskFull -Parent
                    $taskName = Split-Path -Path $taskFull -Leaf
                    if (-not $taskDir.EndsWith('\')) { $taskDir += '\' }
                    if ($cellText -imatch 'Disabled') {
                        try { Disable-ScheduledTask -TaskPath $taskDir -TaskName $taskName -ErrorAction Stop | Out-Null }
                        catch { & schtasks.exe /Change /TN $taskFull /DISABLE 2>$null | Out-Null }
                    } elseif ($cellText -imatch 'Enabled') {
                        try { Enable-ScheduledTask -TaskPath $taskDir -TaskName $taskName -ErrorAction Stop | Out-Null }
                        catch { & schtasks.exe /Change /TN $taskFull /ENABLE 2>$null | Out-Null }
                    }
                } elseif ($t.k -eq 'Power') {
                    if (-not [string]::IsNullOrWhiteSpace($cellText)) {
                        $valInt = [int64]$cellText
                        & powercfg /setacvalueindex SCHEME_CURRENT $t.sg $t.st $valInt 2>&1 | Out-Null
                        & powercfg /setdcvalueindex SCHEME_CURRENT $t.sg $t.st $valInt 2>&1 | Out-Null
                        & powercfg /setactive SCHEME_CURRENT 2>&1 | Out-Null
                    }
                }
            }
        }

        # Sync running service state if Start value was changed
        foreach ($svc in $serviceToSync) {
            try {
                if ($svc.StartVal -eq '4') {
                    Stop-Service -Name $svc.Name -Force -ErrorAction SilentlyContinue
                } elseif ($svc.StartVal -eq '2') {
                    Start-Service -Name $svc.Name -ErrorAction SilentlyContinue
                }
            } catch {}
        }

        # Execute matching codeBlocks (RegFile or PowerShell)
        $cbList = Get-OptProp $Matrix 'cb'; if ($null -ne $cbList) {
            foreach ($cb in @($cbList)) {
                $lbl = [string]$cb.l
                $shouldRun = $false
                if ($lbl -ieq 'On Apply' -or $Setting.c -in @('Action', 'TextBox')) {
                    $shouldRun = $true
                } elseif ($lbl -match '^When set to\s+(.+)$') {
                    $matchOpt = $Matches[1].Trim()
                    if ($matchOpt -ieq [string]$TargetValue -or ([string]$TargetValue).StartsWith($matchOpt, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $shouldRun = $true
                    }
                }
                if (-not $shouldRun) { continue }

                if ($cb.k -eq 'RegFile') {
                    $tmpReg = Join-Path $env:TEMP ("wintoolsui_opt_{0}.reg" -f ([Guid]::NewGuid().ToString('N')))
                    try {
                        [System.IO.File]::WriteAllText($tmpReg, [string]$cb.b, [System.Text.Encoding]::Unicode)
                        $regOut = & reg.exe import $tmpReg 2>&1
                        if ($LASTEXITCODE -ne 0) { throw "reg.exe import failed: $regOut" }
                    } finally {
                        if (Test-Path -LiteralPath $tmpReg) { Remove-Item -LiteralPath $tmpReg -Force -ErrorAction SilentlyContinue }
                    }
                } elseif ($cb.k -eq 'PowerShell') {
                    $scriptText = [string]$cb.b
                    if ($Setting.c -eq 'TextBox') {
                        $safeVal = ([string]$TargetValue) -replace "'", "''"
                        $scriptText = $scriptText.Replace('{{value}}', $safeVal)
                    }
                    $sb = [scriptblock]::Create($scriptText)
                    & $sb | Out-Null
                }
            }
        }
    } catch {
        $result.Success = $false
        $result.Error = $_.Exception.Message
    }

    return $result
}

function Get-OptimizePrivacyTemplateIds {
    param([Parameter(Mandatory = $true)][ValidateSet('Minimal', 'Standard', 'Maximal')][string]$Template)
    $minimal = [ordered]@{
        'privacy-diagnostics'              = 'Off'
        'privacy-tailored-experiences'     = 'Off'
        'privacy-advertising-id'           = 'Off'
        'privacy-ads-promotional-master'   = 'Deny'
        'privacy-content-delivery-allowed' = 'Off'
        'privacy-subscribed-content'       = 'Off'
        'privacy-soft-landing'             = 'Off'
        'privacy-silent-installed-apps'    = 'Off'
        'privacy-lock-screen-overlay'      = 'Off'
        'oo-ceip'                          = 'On'
        'oo-edge-search-ads'               = 'On'
    }
    if ($Template -eq 'Minimal') { return $minimal }

    $standard = [ordered]@{}
    foreach ($k in $minimal.Keys) { $standard[$k] = $minimal[$k] }
    $stdExtra = [ordered]@{
        'privacy-location-services'        = 'Off'
        'privacy-activity-history'         = 'Off'
        'privacy-timeline-suggestions'     = 'Off'
        'privacy-app-launch-tracking'      = 'Off'
        'privacy-language-list'            = 'Off'
        'privacy-speech-recognition'       = 'Off'
        'privacy-inking-typing-dictionary' = 'Off'
        'privacy-improve-inking-typing'    = 'Off'
        'privacy-feedback-frequency'       = 'Off'
        'privacy-search-highlights'        = 'Off'
        'privacy-search-store-suggestions' = 'Off'
        'privacy-allow-cortana'            = 'Off'
        'privacy-turn-off-copilot'         = 'Off'
        'privacy-block-recall-enablement'  = 'Off'
        'privacy-disable-recall-snapshots' = 'Off'
        'privacy-disable-click-to-do'      = 'Off'
        'security-error-reporting'         = 'Off'
        'security-wifi-sense'              = 'Off'
        'oo-handwriting'                   = 'On'
    }
    foreach ($k in $stdExtra.Keys) { $standard[$k] = $stdExtra[$k] }
    if ($Template -eq 'Standard') { return $standard }

    # Maximal: all Winhance Privacy recommended + strict O&O hardware/security denies
    $maximal = [ordered]@{}
    foreach ($k in $standard.Keys) { $maximal[$k] = $standard[$k] }
    $cat = Get-OptimizeCatalog
    foreach ($s in @($cat.ByFeature['Privacy'])) {
        $mat = Resolve-OptimizeSettingMatrix -Setting $s
        if ($null -eq $mat) { continue }
        $recOpt = @($mat.op) | Where-Object { (Get-OptProp $_ 'r') -eq 1 } | Select-Object -First 1
        if ($null -ne $recOpt -and -not $maximal.Contains($s.id)) {
            $maximal[$s.id] = [string]$recOpt.l
        }
    }
    foreach ($ooMax in @(
        'oo-app-camera','oo-app-mic','oo-app-account-info','oo-app-contacts',
        'oo-app-calendar','oo-app-email','oo-app-call-history','oo-app-tasks',
        'oo-app-messages','oo-defender-telemetry','oo-smartscreen'
    )) {
        $maximal[$ooMax] = 'On'
    }
    $maximal['security-bitlocker-auto-encryption'] = 'Off'
    $maximal['privacy-camera-access'] = 'Off'
    $maximal['privacy-microphone-access'] = 'Off'
    return $maximal
}

#endregion

function Get-JobConflictGroup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Action
    )

    switch ($Action) {
        { $_ -in @('Search', 'Installed', 'ShowDetails', 'WinBackup_Verify', 'ScanOptimizeStates', 'UtilWslStatus') } {
            return 'None'
        }
        { $_ -in @('Install', 'Uninstall', 'Update', 'PinSync', 'UtilWingetRepair', 'UtilInstallChoco') } {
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
                    <WrapPanel Grid.Row="0" Margin="0,0,0,10" VerticalAlignment="Center">
                        <TextBox Name="SearchInstalledBox" Width="230" Margin="0,0,10,5" Padding="5" VerticalContentAlignment="Center"/>
                        <ComboBox Name="InstalledFilterCombo" Width="140" Margin="0,0,10,5" SelectedIndex="0" VerticalContentAlignment="Center">
                            <ComboBoxItem Content="All Apps" Tag="All"/>
                            <ComboBoxItem Content="Updates Available" Tag="Updates"/>
                            <ComboBoxItem Content="Held Only" Tag="Held"/>
                        </ComboBox>
                        <Button Name="RefreshInstalledBtn" Content="Load Installed &amp; Check Updates" Padding="5" Width="210" Margin="0,0,12,5"/>
                        <CheckBox Name="SyncNativePinCheck" Content="Sync native pin (winget/choco)" IsChecked="False" VerticalAlignment="Center" Margin="0,0,0,5" Foreground="{StaticResource TextForeground}" ToolTip="When checked, holding or unholding an app also runs winget pin or choco pin so updates stay blocked outside WinToolsUI."/>
                    </WrapPanel>
                    
                    <TabControl Name="InstalledTabs" Grid.Row="1" Margin="0,5,0,0">
                        <TabItem Header="Desktop / External Apps">
                            <DataGrid Name="InstalledGrid" AutoGenerateColumns="False" IsReadOnly="False" SelectionMode="Extended" BorderThickness="0">
                                <DataGrid.RowStyle>
                                    <Style TargetType="DataGridRow" BasedOn="{StaticResource {x:Type DataGridRow}}">
                                        <Style.Triggers>
                                            <DataTrigger Binding="{Binding HasUpdate}" Value="True">
                                                <Setter Property="Background" Value="#2A4032"/>
                                            </DataTrigger>
                                            <DataTrigger Binding="{Binding IsHeld}" Value="True">
                                                <Setter Property="Background" Value="#4A3B1F"/>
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
                                    <DataGridTextColumn Header="Hold" Binding="{Binding HoldStatus}" Width="105" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="*" IsReadOnly="True"/>
                                </DataGrid.Columns>
                                <DataGrid.ContextMenu>
                                    <ContextMenu>
                                        <MenuItem Name="InstalledMenuDetails" Header="Show App Details..." />
                                        <MenuItem Name="InstalledMenuCopyId" Header="Copy App ID" />
                                        <Separator/>
                                        <MenuItem Name="InstalledMenuHoldToggle" Header="Hold / Unhold Updates" />
                                        <Separator/>
                                        <MenuItem Name="InstalledMenuUninstall" Header="Uninstall (Silent + Fallback)" />
                                        <MenuItem Name="InstalledMenuUninstallInteractive" Header="Uninstall (Interactive)" />
                                        <MenuItem Name="InstalledMenuForceUninstall" Header="Force Uninstall / Remove Broken Entry" Foreground="#FF6B6B" />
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
                                            <DataTrigger Binding="{Binding IsHeld}" Value="True">
                                                <Setter Property="Background" Value="#4A3B1F"/>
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
                                    <DataGridTextColumn Header="Hold" Binding="{Binding HoldStatus}" Width="105" IsReadOnly="True"/>
                                    <DataGridTextColumn Header="Source" Binding="{Binding Source}" Width="*" IsReadOnly="True"/>
                                </DataGrid.Columns>
                                <DataGrid.ContextMenu>
                                    <ContextMenu>
                                        <MenuItem Name="WindowsAppsMenuDetails" Header="Show App Details..." />
                                        <MenuItem Name="WindowsAppsMenuCopyId" Header="Copy App ID" />
                                        <Separator/>
                                        <MenuItem Name="WindowsAppsMenuHoldToggle" Header="Hold / Unhold Updates" />
                                        <Separator/>
                                        <MenuItem Name="WindowsAppsMenuUninstall" Header="Uninstall (Silent + Fallback)" />
                                        <MenuItem Name="WindowsAppsMenuUninstallInteractive" Header="Uninstall (Interactive)" />
                                        <MenuItem Name="WindowsAppsMenuForceUninstall" Header="Force Uninstall / Remove Broken Entry" Foreground="#FF6B6B" />
                                    </ContextMenu>
                                </DataGrid.ContextMenu>
                            </DataGrid>
                        </TabItem>
                    </TabControl>

                    <WrapPanel Grid.Row="2" Margin="0,10,0,0" HorizontalAlignment="Right">
                        <Button Name="SelectAllInstalledBtn" Content="Select All" Padding="8" Width="85" Margin="0,0,8,5"/>
                        <Button Name="DeselectAllInstalledBtn" Content="Deselect" Padding="8" Width="80" Margin="0,0,8,5"/>
                        <Button Name="HoldToggleBtn" Content="Hold / Unhold" Padding="8" Width="115" Foreground="#F0B429" FontWeight="Bold" Margin="0,0,10,5"/>
                        <CheckBox Name="CreateRestorePointUpdateCheck" Content="Create Restore Point" IsChecked="False" VerticalAlignment="Center" Margin="0,0,12,5" Foreground="{StaticResource TextForeground}"/>
                        <CheckBox Name="RemoveProvisionedAppxCheck" Content="Remove Provisioned (Store)" IsChecked="False" VerticalAlignment="Center" Margin="0,0,12,5" Foreground="{StaticResource TextForeground}" ToolTip="When running as Admin, also removes the Appx Provisioned Package for Windows/Store apps so they are not reinstalled for new users."/>
                        <Button Name="UninstallBtn" Content="Uninstall Selected" Padding="8" Width="135" Foreground="#FF6B6B" FontWeight="Bold" Margin="0,0,8,5"/>
                        <Button Name="UpdateBtn" Content="Update Selected" Padding="8" Width="130" Foreground="#6BA4FF" FontWeight="Bold" Margin="0,0,8,5"/>
                        <Button Name="UpdateAllBtn" Content="Update All Apps" Padding="8" Width="130" Foreground="#73D96B" FontWeight="Bold" Margin="0,0,0,5"/>
                    </WrapPanel>
                </Grid>
            </TabItem>
            
            <!-- Optimize Tab (Full Winhance Optimize & Customize + O&O Privacy) -->
            <TabItem Header="Optimize">
                <Grid Margin="10">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                        <RowDefinition Height="Auto"/>
                    </Grid.RowDefinitions>

                    <!-- Row 0: Search, Filter, Presets & Config Toolbar -->
                    <Border Grid.Row="0" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="10" Margin="0,0,0,8">
                        <Grid>
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>

                            <!-- Search + Filter + Utility Actions -->
                            <Grid Grid.Row="0" Margin="0,0,0,8">
                                <Grid.ColumnDefinitions>
                                    <ColumnDefinition Width="*"/>
                                    <ColumnDefinition Width="Auto"/>
                                    <ColumnDefinition Width="Auto"/>
                                    <ColumnDefinition Width="Auto"/>
                                </Grid.ColumnDefinitions>
                                <DockPanel Grid.Column="0" Margin="0,0,8,0">
                                    <Button Name="OptimizeSearchClearBtn" DockPanel.Dock="Right" Content="Clear" Padding="8,4" Margin="4,0,0,0" ToolTip="Clear search filter"/>
                                    <TextBox Name="OptimizeSearchBox" Padding="6,4" VerticalContentAlignment="Center" ToolTip="Search across all 500+ Optimize &amp; Customize settings by name, description, group, or registry path"/>
                                </DockPanel>
                                <ComboBox Name="OptimizeFilterCombo" Grid.Column="1" Width="175" Margin="0,0,8,0" SelectedIndex="0" VerticalContentAlignment="Center">
                                    <ComboBoxItem Content="All Settings" Tag="All"/>
                                    <ComboBoxItem Content="Pending Changes" Tag="Pending"/>
                                    <ComboBoxItem Content="Has Recommended" Tag="Recommended"/>
                                    <ComboBoxItem Content="Differs from Default" Tag="DiffDefault"/>
                                </ComboBox>
                                <StackPanel Grid.Column="2" Orientation="Horizontal" Margin="0,0,8,0">
                                    <Button Name="BtnOptExport" Content="Export JSON" Padding="10,4" Margin="0,0,5,0" ToolTip="Export current/pending Optimize &amp; Customize configuration to a JSON file"/>
                                    <Button Name="BtnOptImport" Content="Import JSON" Padding="10,4" ToolTip="Import an Optimize &amp; Customize configuration JSON file as pending changes"/>
                                </StackPanel>
                                <Button Name="BtnOptRestartExplorer" Grid.Column="3" Content="Restart Explorer" Padding="10,4" ToolTip="Restart explorer.exe to immediately apply Taskbar, Start Menu, and File Explorer changes"/>
                            </Grid>

                            <!-- Quick Presets Row -->
                            <WrapPanel Grid.Row="1" Orientation="Horizontal" VerticalAlignment="Center">
                                <TextBlock Text="Presets:" Foreground="#AAAAAA" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,8,0"/>
                                <Button Name="BtnOptWinhanceRec" Content="Winhance Recommended (Category)" Padding="10,4" Margin="0,0,6,0" Foreground="#4ADE80" ToolTip="Stage Winhance's recommended values for the currently selected category"/>
                                <Button Name="BtnOptResetCat" Content="Windows Defaults (Category)" Padding="10,4" Margin="0,0,12,0" ToolTip="Stage Windows out-of-the-box default values for the currently selected category"/>
                                <TextBlock Text="Privacy:" Foreground="#AAAAAA" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,0,6,0"/>
                                <Button Name="BtnPrivacyMinimal" Content="Minimal" Padding="10,4" Margin="0,0,5,0" ToolTip="Stage basic telemetry &amp; OS ad blockers without breaking functionality"/>
                                <Button Name="BtnPrivacyStandard" Content="Standard (Rec)" Padding="10,4" Margin="0,0,5,0" Foreground="#6BA4FF" ToolTip="Stage balanced privacy, AI telemetry, and ad/suggestion blocking"/>
                                <Button Name="BtnPrivacyMaximal" Content="Maximal" Padding="10,4" Foreground="#FF6B6B" ToolTip="Stage all privacy, AI, security telemetry, and O&amp;O hardware permission restrictions"/>
                            </WrapPanel>
                        </Grid>
                    </Border>

                    <!-- Row 1: Standard User Warning -->
                    <Border Name="OptimizeAdminWarning" Grid.Row="1" Background="#3B2323" BorderBrush="#FF6B6B" BorderThickness="1" CornerRadius="4" Padding="8,5" Margin="0,0,0,8" Visibility="Collapsed">
                        <TextBlock Text="Running as Standard User: User-level (HKCU) customizations are enabled. System-level (HKLM, Services, Tasks, Power) settings require Administrator privileges and are locked." Foreground="#FFA8A8" TextWrapping="Wrap" FontSize="12"/>
                    </Border>

                    <!-- Row 2: Sidebar + Dynamic Settings Canvas -->
                    <Grid Grid.Row="2">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="235"/>
                            <ColumnDefinition Width="10"/>
                            <ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>

                        <!-- Left Category Sidebar -->
                        <Border Grid.Column="0" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="6">
                            <ScrollViewer VerticalScrollBarVisibility="Auto">
                                <StackPanel Name="OptimizeSidebarPanel"/>
                            </ScrollViewer>
                        </Border>

                        <!-- Right Settings Host -->
                        <Border Grid.Column="2" Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="12">
                            <Grid>
                                <Grid.RowDefinitions>
                                    <RowDefinition Height="Auto"/>
                                    <RowDefinition Height="*"/>
                                </Grid.RowDefinitions>

                                <!-- Category Header -->
                                <DockPanel Grid.Row="0" Margin="0,0,0,10">
                                    <TextBlock Name="OptimizeCatCount" DockPanel.Dock="Right" Text="" Foreground="#888888" VerticalAlignment="Center" FontSize="12"/>
                                    <StackPanel>
                                        <TextBlock Name="OptimizeCatTitle" Text="Privacy &amp; Security" FontWeight="Bold" FontSize="17" Foreground="{StaticResource AccentColor}"/>
                                        <TextBlock Name="OptimizeCatDesc" Text="Loading Optimize &amp; Customize catalog..." Foreground="#AAAAAA" FontSize="12" TextWrapping="Wrap" Margin="0,2,0,0"/>
                                    </StackPanel>
                                </DockPanel>

                                <!-- Scrollable Group Expanders -->
                                <ScrollViewer Name="OptimizeSettingsScroll" Grid.Row="1" VerticalScrollBarVisibility="Auto" Padding="0,0,6,0">
                                    <StackPanel Name="OptimizeSettingsPanel"/>
                                </ScrollViewer>
                            </Grid>
                        </Border>
                    </Grid>

                    <!-- Row 3: Bottom Action Bar -->
                    <DockPanel Grid.Row="3" Margin="0,10,0,0">
                        <TextBlock Name="OptimizePendingLabel" DockPanel.Dock="Left" Text="No pending changes" Foreground="#AAAAAA" VerticalAlignment="Center" FontWeight="SemiBold"/>
                        <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                            <CheckBox Name="CreateRestorePointOptimizeCheck" Content="Create Restore Point" IsChecked="True" VerticalAlignment="Center" Margin="0,0,14,0" Foreground="{StaticResource TextForeground}"/>
                            <Button Name="DiscardOptimizeBtn" Content="Discard Pending" Padding="12,8" Margin="0,0,8,0" IsEnabled="False"/>
                            <Button Name="RefreshOptimizeBtn" Content="Refresh Status" Padding="14,8" Margin="0,0,8,0"/>
                            <Button Name="ApplyOptimizeBtn" Content="Apply Changes" Padding="16,8" Width="170" FontWeight="Bold" Foreground="#FF6B6B" IsEnabled="False"/>
                        </StackPanel>
                    </DockPanel>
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

                        <!-- Full-Width WSL2 & Linux Subsystem Card -->
                        <Border Background="{StaticResource ControlBackground}" BorderBrush="{StaticResource ControlBorder}" BorderThickness="1" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                            <StackPanel>
                                <Grid Margin="0,0,0,6">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="Auto"/>
                                    </Grid.ColumnDefinitions>
                                    <TextBlock Grid.Column="0" Text="WSL2 &amp; Linux Subsystem" FontWeight="SemiBold" FontSize="14" VerticalAlignment="Center"/>
                                    <Button Grid.Column="1" Name="UtilWslRefreshBtn" Content="Refresh Status" Padding="10,5" FontSize="12"/>
                                </Grid>
                                <TextBlock Text="Enable Windows Subsystem for Linux (WSL2), update the WSL kernel, install or unregister Linux distributions, or disable WSL2 features." TextWrapping="Wrap" Foreground="#AAAAAA" Margin="0,0,0,10"/>

                                <!-- Live Status Strip -->
                                <Border Background="#252526" BorderBrush="#3E3E42" BorderThickness="1" CornerRadius="4" Padding="10,8" Margin="0,0,0,12">
                                    <StackPanel>
                                        <DockPanel Margin="0,0,0,4">
                                            <TextBlock Text="Status: " Foreground="#AAAAAA" FontWeight="SemiBold" VerticalAlignment="Center"/>
                                            <TextBlock Name="WslStatusBadge" Text="Not checked yet (click Refresh Status)" Foreground="#FFB74D" FontWeight="Bold" VerticalAlignment="Center"/>
                                        </DockPanel>
                                        <TextBlock Name="WslFeatureStatusText" Text="Features: WSL [Unknown]  |  Virtual Machine Platform [Unknown]  |  Default Version: Unknown" Foreground="#CCCCCC" FontSize="12" TextWrapping="Wrap" Margin="0,0,0,2"/>
                                        <TextBlock Name="WslInstalledSummaryText" Text="Installed Distributions: None detected" Foreground="#AAAAAA" FontSize="12" TextWrapping="Wrap"/>
                                    </StackPanel>
                                </Border>

                                <!-- Primary WSL2 Setup & Management Buttons -->
                                <WrapPanel Margin="0,0,0,8">
                                    <Button Name="UtilWslSetupBtn" Content="Setup WSL2" Padding="12,8" Margin="0,0,10,8" ToolTip="Enables WSL &amp; VirtualMachinePlatform features via DISM, updates WSL, and sets WSL 2 as default."/>
                                    <Button Name="UtilWslUpdateBtn" Content="Update WSL" Padding="12,8" Margin="0,0,10,8" ToolTip="Runs 'wsl --update' to update the WSL kernel and subsystem."/>
                                    <Button Name="UtilWslShutdownBtn" Content="Shutdown WSL" Padding="12,8" Margin="0,0,10,8" ToolTip="Runs 'wsl --shutdown' to immediately terminate all running distributions and the WSL2 lightweight VM."/>
                                    <Button Name="UtilWslConfigBtn" Content="Configure .wslconfig..." Padding="12,8" Margin="0,0,10,8" ToolTip="Configure global WSL2 memory, CPU, swap, networking, and experimental settings (~/.wslconfig)."/>
                                    <Button Name="UtilWslDisableBtn" Content="Disable WSL2 Features" Foreground="#FF8A80" Padding="12,8" Margin="0,0,10,8" ToolTip="Disables Microsoft-Windows-Subsystem-Linux and VirtualMachinePlatform optional features via DISM."/>
                                </WrapPanel>

                                <!-- Distro Install & Unregister Controls -->
                                <Grid Margin="0,4,0,0">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*"/>
                                        <ColumnDefinition Width="20"/>
                                        <ColumnDefinition Width="*"/>
                                    </Grid.ColumnDefinitions>

                                    <!-- Left: Install Distro -->
                                    <StackPanel Grid.Column="0">
                                        <TextBlock Text="Install Linux Distribution" FontWeight="SemiBold" Foreground="#CCCCCC" FontSize="12" Margin="0,0,0,6"/>
                                        <Grid>
                                            <Grid.ColumnDefinitions>
                                                <ColumnDefinition Width="*"/>
                                                <ColumnDefinition Width="Auto"/>
                                            </Grid.ColumnDefinitions>
                                            <ComboBox Name="UtilWslDistroCombo" Grid.Column="0" DisplayMemberPath="Display" SelectedValuePath="Name" Margin="0,0,8,0" VerticalContentAlignment="Center"/>
                                            <Button Name="UtilWslInstallDistroBtn" Grid.Column="1" Content="Install Distro" Padding="12,6" ToolTip="Installs the selected Linux distribution silently (--no-launch)."/>
                                        </Grid>
                                    </StackPanel>

                                    <!-- Right: Unregister Installed Distro -->
                                    <StackPanel Grid.Column="2">
                                        <TextBlock Text="Installed Distributions" FontWeight="SemiBold" Foreground="#CCCCCC" FontSize="12" Margin="0,0,0,6"/>
                                        <Grid>
                                            <Grid.ColumnDefinitions>
                                                <ColumnDefinition Width="*"/>
                                                <ColumnDefinition Width="Auto"/>
                                            </Grid.ColumnDefinitions>
                                            <ComboBox Name="UtilWslInstalledCombo" Grid.Column="0" DisplayMemberPath="Display" SelectedValuePath="Name" Margin="0,0,8,0" VerticalContentAlignment="Center" IsEnabled="False"/>
                                            <Button Name="UtilWslUnregisterBtn" Grid.Column="1" Content="Unregister Distro" Foreground="#FF8A80" Padding="12,6" IsEnabled="False" ToolTip="Permanently deletes the selected WSL distribution and all files inside it."/>
                                        </Grid>
                                    </StackPanel>
                                </Grid>
                            </StackPanel>
                        </Border>
                        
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
$UtilWslRefreshBtn = $Window.FindName("UtilWslRefreshBtn")
$WslStatusBadge = $Window.FindName("WslStatusBadge")
$WslFeatureStatusText = $Window.FindName("WslFeatureStatusText")
$WslInstalledSummaryText = $Window.FindName("WslInstalledSummaryText")
$UtilWslSetupBtn = $Window.FindName("UtilWslSetupBtn")
$UtilWslUpdateBtn = $Window.FindName("UtilWslUpdateBtn")
$UtilWslShutdownBtn = $Window.FindName("UtilWslShutdownBtn")
$UtilWslConfigBtn = $Window.FindName("UtilWslConfigBtn")
$UtilWslDisableBtn = $Window.FindName("UtilWslDisableBtn")
$UtilWslDistroCombo = $Window.FindName("UtilWslDistroCombo")
$UtilWslInstallDistroBtn = $Window.FindName("UtilWslInstallDistroBtn")
$UtilWslInstalledCombo = $Window.FindName("UtilWslInstalledCombo")
$UtilWslUnregisterBtn = $Window.FindName("UtilWslUnregisterBtn")

# Initialize WSL2 Distro ComboBox with curated fallback list
$script:WslInstalledDistros = @()
$UtilWslDistroCombo.ItemsSource = @(Get-WslCuratedDistros)
if ($UtilWslDistroCombo.Items.Count -gt 0) { $UtilWslDistroCombo.SelectedIndex = 0 }

function Update-WslUiState {
    param($StatusInfo)
    if ($null -eq $StatusInfo) { return }

    $wslFeat = if ($StatusInfo.WslFeatureState) { $StatusInfo.WslFeatureState } else { 'Unknown' }
    $vmpFeat = if ($StatusInfo.VmpFeatureState) { $StatusInfo.VmpFeatureState } else { 'Unknown' }
    $defVer  = if ($null -ne $StatusInfo.DefaultVersion) { $StatusInfo.DefaultVersion } else { 'Unknown' }

    if ($wslFeat -match 'Pending' -or $vmpFeat -match 'Pending') {
        $WslStatusBadge.Text = "Reboot Required to Complete WSL2 Feature Changes"
        $WslStatusBadge.Foreground = "#FFB74D"
    } elseif ($wslFeat -eq 'Enabled' -and $vmpFeat -eq 'Enabled') {
        $WslStatusBadge.Text = if ($defVer -eq 2) { "WSL2 Ready" } else { "WSL Features Enabled (Default Version: $defVer)" }
        $WslStatusBadge.Foreground = "#73D96B"
    } elseif ($StatusInfo.WslExeFound -and $defVer -eq 2) {
        $WslStatusBadge.Text = "WSL2 Ready"
        $WslStatusBadge.Foreground = "#73D96B"
    } else {
        $WslStatusBadge.Text = "Not Configured"
        $WslStatusBadge.Foreground = "#FFB74D"
    }

    $WslFeatureStatusText.Text = "Features: WSL [$wslFeat]  |  Virtual Machine Platform [$vmpFeat]  |  Default Version: $defVer"

    $installed = @($StatusInfo.InstalledDistros)
    $script:WslInstalledDistros = $installed
    if ($installed.Count -gt 0) {
        $summaryParts = foreach ($d in $installed) { $d.Display }
        $WslInstalledSummaryText.Text = "Installed Distributions ($($installed.Count)): $($summaryParts -join '  |  ')"
        $prevSel = if ($UtilWslInstalledCombo.SelectedItem) { $UtilWslInstalledCombo.SelectedItem.Name } else { $null }
        $UtilWslInstalledCombo.ItemsSource = $installed
        $UtilWslInstalledCombo.IsEnabled = $true
        $selIdx = 0
        if ($prevSel) {
            for ($i = 0; $i -lt $installed.Count; $i++) {
                if ($installed[$i].Name -eq $prevSel) { $selIdx = $i; break }
            }
        }
        $UtilWslInstalledCombo.SelectedIndex = $selIdx
        $UtilWslUnregisterBtn.IsEnabled = $isActualAdmin
    } else {
        $WslInstalledSummaryText.Text = "Installed Distributions: None installed"
        $UtilWslInstalledCombo.ItemsSource = $null
        $UtilWslInstalledCombo.IsEnabled = $false
        $UtilWslUnregisterBtn.IsEnabled = $false
    }

    $onlineDistros = @($StatusInfo.OnlineDistros)
    if ($onlineDistros.Count -gt 0) {
        $prevOnline = if ($UtilWslDistroCombo.SelectedItem) { $UtilWslDistroCombo.SelectedItem.Name } else { 'Ubuntu' }
        $UtilWslDistroCombo.ItemsSource = $onlineDistros
        $selIdx = 0
        for ($i = 0; $i -lt $onlineDistros.Count; $i++) {
            if ($onlineDistros[$i].Name -eq $prevOnline) { $selIdx = $i; break }
        }
        $UtilWslDistroCombo.SelectedIndex = $selIdx
    }
}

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

# --- Optimize & Customize Dynamic UI Controller ---
$OptimizeSearchBox        = $Window.FindName("OptimizeSearchBox")
$OptimizeSearchClearBtn   = $Window.FindName("OptimizeSearchClearBtn")
$OptimizeFilterCombo      = $Window.FindName("OptimizeFilterCombo")
$BtnOptExport             = $Window.FindName("BtnOptExport")
$BtnOptImport             = $Window.FindName("BtnOptImport")
$BtnOptRestartExplorer    = $Window.FindName("BtnOptRestartExplorer")
$BtnOptWinhanceRec        = $Window.FindName("BtnOptWinhanceRec")
$BtnOptResetCat           = $Window.FindName("BtnOptResetCat")
$BtnPrivacyMinimal        = $Window.FindName("BtnPrivacyMinimal")
$BtnPrivacyStandard       = $Window.FindName("BtnPrivacyStandard")
$BtnPrivacyMaximal        = $Window.FindName("BtnPrivacyMaximal")
$OptimizeAdminWarning     = $Window.FindName("OptimizeAdminWarning")
$OptimizeSidebarPanel     = $Window.FindName("OptimizeSidebarPanel")
$OptimizeCatTitle         = $Window.FindName("OptimizeCatTitle")
$OptimizeCatDesc          = $Window.FindName("OptimizeCatDesc")
$OptimizeCatCount         = $Window.FindName("OptimizeCatCount")
$OptimizeSettingsScroll   = $Window.FindName("OptimizeSettingsScroll")
$OptimizeSettingsPanel    = $Window.FindName("OptimizeSettingsPanel")
$OptimizePendingLabel     = $Window.FindName("OptimizePendingLabel")
$CreateRestorePointOptimizeCheck = $Window.FindName("CreateRestorePointOptimizeCheck")
$DiscardOptimizeBtn       = $Window.FindName("DiscardOptimizeBtn")
$RefreshOptimizeBtn       = $Window.FindName("RefreshOptimizeBtn")
$ApplyOptimizeBtn         = $Window.FindName("ApplyOptimizeBtn")
$CreateRestorePointUpdateCheck   = $Window.FindName("CreateRestorePointUpdateCheck")

$script:OptimizeCatalog            = $null
$script:OptimizeBuildNum           = Get-WindowsBuildNumber
$script:OptimizeSelectedCat        = 'Privacy'
$script:OptimizeCurrentStates      = @{}
$script:OptimizePendingChanges     = @{}
$script:OptimizeScannedCategories  = @{}
$script:OptimizePowerCache         = $null
$script:OptimizeStatesLoaded       = $false
$script:OptimizeTabInitialized     = $false
$script:UtilitiesTabInitialized    = $false
$script:BackupTabInitialized       = $false
$script:OptimizeSidebarButtons     = @{}
$script:SuppressOptimizeEvents     = $false
$script:OptimizeDynamicLists       = @{}

function Initialize-OptimizeTab {
    if ($script:OptimizeTabInitialized) { return }
    $script:OptimizeTabInitialized = $true
    if ($null -eq $script:OptimizeCatalog) {
        $script:OptimizeCatalog = Get-OptimizeCatalog
    }
    Build-OptimizeSidebar
    Render-OptimizeSettingsPanel
    Read-OptimizeStates -Category $script:OptimizeSelectedCat
}

$script:BrushConverter = New-Object System.Windows.Media.BrushConverter
$script:OptBrushAccent    = $Window.Resources["AccentColor"]
$script:OptBrushBg        = $Window.Resources["ControlBackground"]
$script:OptBrushBorder    = $Window.Resources["ControlBorder"]
$script:OptBrushFg        = $Window.Resources["TextForeground"]
$script:OptBrushMuted     = $script:BrushConverter.ConvertFromString("#AAAAAA")
$script:OptBrushDim       = $script:BrushConverter.ConvertFromString("#777777")
$script:OptBrushPendingBg = $script:BrushConverter.ConvertFromString("#253042")
$script:OptBrushWarn      = $script:BrushConverter.ConvertFromString("#FBBF24")
$script:OptBrushAdmin     = $script:BrushConverter.ConvertFromString("#F87171")
$script:OptBrushRec       = $script:BrushConverter.ConvertFromString("#4ADE80")
$script:OptBrushRowBg     = $script:BrushConverter.ConvertFromString("#222226")
$script:OptBrushSideSel   = $script:BrushConverter.ConvertFromString("#005A9E")

function Get-OptimizeDynamicOptions {
    param([string]$SettingId)
    if ($script:OptimizeDynamicLists.ContainsKey($SettingId)) {
        return $script:OptimizeDynamicLists[$SettingId]
    }
    $list = @()
    try {
        switch ($SettingId) {
            'region-time-zone' {
                $list = [TimeZoneInfo]::GetSystemTimeZones() | ForEach-Object { [PSCustomObject]@{ Value = $_.Id; Label = $_.DisplayName } }
            }
            'region-format' {
                $list = [System.Globalization.CultureInfo]::GetCultures([System.Globalization.CultureTypes]::SpecificCultures) |
                    Sort-Object DisplayName | ForEach-Object { [PSCustomObject]@{ Value = $_.Name; Label = "$($_.DisplayName) ($($_.Name))" } }
            }
            'region-system-locale' {
                $list = [System.Globalization.CultureInfo]::GetCultures([System.Globalization.CultureTypes]::SpecificCultures) |
                    Sort-Object DisplayName | ForEach-Object { [PSCustomObject]@{ Value = $_.Name; Label = "$($_.DisplayName) ($($_.Name))" } }
            }
            'region-display-language' {
                $langs = Get-WinUserLanguageList -ErrorAction SilentlyContinue
                $list = @($langs | ForEach-Object { [PSCustomObject]@{ Value = $_.LanguageTag; Label = "$($_.EnglishName) ($($_.LanguageTag))" } })
            }
            'region-short-date' {
                $list = @(
                    'M/d/yyyy','MM/dd/yyyy','d/M/yyyy','dd/MM/yyyy','yyyy-MM-dd','dd-MMM-yy','dd.MM.yyyy'
                ) | ForEach-Object { [PSCustomObject]@{ Value = $_; Label = $_ } }
            }
            'region-home-location' {
                $curGeo = try { (Get-WinHomeLocation -ErrorAction Stop).GeoId } catch { 244 }
                $common = @(
                    @{ V='244'; L='United States (244)' }, @{ V='242'; L='United Kingdom (242)' },
                    @{ V='39';  L='Canada (39)' },         @{ V='12';  L='Australia (12)' },
                    @{ V='94';  L='Germany (94)' },        @{ V='84';  L='France (84)' },
                    @{ V='122'; L='Japan (122)' },         @{ V='227'; L='Thailand (227)' },
                    @{ V='215'; L='Singapore (215)' },     @{ V='111'; L='Indonesia (111)' },
                    @{ V='113'; L='India (113)' },         @{ V='32';  L='Brazil (32)' }
                )
                $list = @($common | ForEach-Object { [PSCustomObject]@{ Value = $_.V; Label = $_.L } })
                if (-not ($list | Where-Object { $_.Value -eq "$curGeo" })) {
                    $list = @([PSCustomObject]@{ Value = "$curGeo"; Label = "Current GeoID ($curGeo)" }) + $list
                }
            }
        }
    } catch {}
    $script:OptimizeDynamicLists[$SettingId] = $list
    return $list
}

function Format-OptimizeSettingTooltip {
    param($Setting, $Matrix)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("$($Setting.n)")
    if ($Setting.d) { [void]$sb.AppendLine($Setting.d) }
    $wList = Get-OptProp $Setting 'w'; if ($null -ne $wList -and @($wList).Count -gt 0) {
        [void]$sb.AppendLine("")
        foreach ($w in @($wList)) { [void]$sb.AppendLine("[WARNING] $w") }
    }
    if ($null -ne $Matrix) {
        $recOpt = @($Matrix.op) | Where-Object { (Get-OptProp $_ 'r') -eq 1 } | Select-Object -First 1
        $defOpt = @($Matrix.op) | Where-Object { (Get-OptProp $_ 'd') -eq 1 } | Select-Object -First 1
        if ($recOpt -or $defOpt) {
            [void]$sb.AppendLine("")
            if ($recOpt) { [void]$sb.AppendLine("Winhance Recommended: $($recOpt.l)") }
            if ($defOpt) { [void]$sb.AppendLine("Windows Default: $($defOpt.l)") }
        }
        $tgs = @($Matrix.tg)
        if ($tgs.Count -gt 0) {
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("Targets:")
            foreach ($t in ($tgs | Select-Object -First 5)) {
                if ($t.k -eq 'Registry') { [void]$sb.AppendLine("  Reg: $($t.p)\$($t.n) ($($t.t))") }
                elseif ($t.k -eq 'ScheduledTask') { [void]$sb.AppendLine("  Task: $($t.p)") }
                elseif ($t.k -eq 'Power') { [void]$sb.AppendLine("  PowerCfg: $($t.sg) / $($t.st)") }
                elseif ($t.k -eq 'PowerPlan') { [void]$sb.AppendLine("  Power Plan GUID") }
            }
            if ($tgs.Count -gt 5) { [void]$sb.AppendLine("  ... (+$($tgs.Count - 5) more)") }
        }
        $rrVal = Get-OptProp $Matrix 'rr'; if ($rrVal) {
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("Note: Requires $($Matrix.rr) restart to take full effect.")
        }
    }
    return $sb.ToString().TrimEnd()
}

function Set-OptimizePendingValue {
    param([string]$SettingId, $Value)
    $cur = if ($script:OptimizeCurrentStates.ContainsKey($SettingId)) { $script:OptimizeCurrentStates[$SettingId] } else { $null }
    if ("$Value" -eq "$cur") {
        if ($script:OptimizePendingChanges.ContainsKey($SettingId)) {
            $script:OptimizePendingChanges.Remove($SettingId)
        }
    } else {
        $script:OptimizePendingChanges[$SettingId] = $Value
    }
    Update-OptimizeSidebarBadges
    Update-OptimizeActionBar
}

function Update-OptimizeActionBar {
    $cnt = $script:OptimizePendingChanges.Count
    if ($cnt -eq 0) {
        $OptimizePendingLabel.Text = "No pending changes"
        $OptimizePendingLabel.Foreground = $script:OptBrushMuted
        $ApplyOptimizeBtn.Content = "Apply Changes"
        $ApplyOptimizeBtn.IsEnabled = $false
        $DiscardOptimizeBtn.IsEnabled = $false
    } else {
        $OptimizePendingLabel.Text = "$cnt pending change(s) ready to apply"
        $OptimizePendingLabel.Foreground = $script:OptBrushWarn
        $ApplyOptimizeBtn.Content = "Apply Changes ($cnt)"
        $ApplyOptimizeBtn.IsEnabled = $true
        $DiscardOptimizeBtn.IsEnabled = $true
    }
}

function Update-OptimizeSidebarBadges {
    $pendingByCat = @{}
    foreach ($id in $script:OptimizePendingChanges.Keys) {
        if ($script:OptimizeCatalog.ById.ContainsKey($id)) {
            $f = $script:OptimizeCatalog.ById[$id].f
            if (-not $pendingByCat.ContainsKey($f)) { $pendingByCat[$f] = 0 }
            $pendingByCat[$f]++
        }
    }
    foreach ($cat in $script:OptimizeCatalog.Categories) {
        if (-not $script:OptimizeSidebarButtons.ContainsKey($cat.Id)) { continue }
        $btn = $script:OptimizeSidebarButtons[$cat.Id]
        $availCount = (@($script:OptimizeCatalog.ByFeature[$cat.Id] | Where-Object { Test-OptimizeSettingAvailable -Setting $_ -Build $script:OptimizeBuildNum })).Count
        $pCnt = if ($pendingByCat.ContainsKey($cat.Id)) { $pendingByCat[$cat.Id] } else { 0 }
        $btn.Content = if ($pCnt -gt 0) { "$($cat.Title)  ($availCount)  [+$pCnt]" } else { "$($cat.Title)  ($availCount)" }
        if ($cat.Id -eq $script:OptimizeSelectedCat -and [string]::IsNullOrWhiteSpace($OptimizeSearchBox.Text)) {
            $btn.Background = $script:OptBrushSideSel
            $btn.FontWeight = 'Bold'
        } else {
            $btn.Background = [System.Windows.Media.Brushes]::Transparent
            $btn.FontWeight = if ($pCnt -gt 0) { 'SemiBold' } else { 'Normal' }
        }
        $btn.Foreground = if ($pCnt -gt 0) { $script:OptBrushWarn } else { $script:OptBrushFg }
    }
}

function Build-OptimizeSidebar {
    $OptimizeSidebarPanel.Children.Clear()
    $script:OptimizeSidebarButtons = @{}
    $lastSection = ''
    foreach ($cat in $script:OptimizeCatalog.Categories) {
        if ($cat.Section -ne $lastSection) {
            $lastSection = $cat.Section
            $hdr = New-Object System.Windows.Controls.TextBlock
            $hdr.Text = $lastSection
            $hdr.Foreground = $script:OptBrushAccent
            $hdr.FontWeight = 'Bold'
            $hdr.FontSize = 11
            $hdr.Margin = if ($OptimizeSidebarPanel.Children.Count -eq 0) { New-Object System.Windows.Thickness(6,4,6,4) } else { New-Object System.Windows.Thickness(6,12,6,4) }
            [void]$OptimizeSidebarPanel.Children.Add($hdr)
        }
        $btn = New-Object System.Windows.Controls.Button
        $btn.Tag = $cat.Id
        $btn.HorizontalContentAlignment = 'Left'
        $btn.Padding = New-Object System.Windows.Thickness(8,6,8,6)
        $btn.Margin = New-Object System.Windows.Thickness(0,1,0,1)
        $btn.BorderThickness = New-Object System.Windows.Thickness(0)
        $btn.Background = [System.Windows.Media.Brushes]::Transparent
        $btn.Foreground = $script:OptBrushFg
        $btn.ToolTip = $cat.Desc
        $btn.Add_Click({
            param($s, $e)
            $script:OptimizeSelectedCat = [string]$s.Tag
            if (-not [string]::IsNullOrWhiteSpace($OptimizeSearchBox.Text)) {
                $script:SuppressOptimizeEvents = $true
                $OptimizeSearchBox.Text = ''
                $script:SuppressOptimizeEvents = $false
            }
            Update-OptimizeSidebarBadges
            Render-OptimizeSettingsPanel
            $OptimizeSettingsScroll.ScrollToTop()
            if (-not $script:OptimizeScannedCategories.ContainsKey($script:OptimizeSelectedCat)) {
                Read-OptimizeStates -Category $script:OptimizeSelectedCat
            }
        })
        [void]$OptimizeSidebarPanel.Children.Add($btn)
        $script:OptimizeSidebarButtons[$cat.Id] = $btn
    }
    Update-OptimizeSidebarBadges
}

function Render-OptimizeSettingsPanel {
    $script:SuppressOptimizeEvents = $true
    try {
        $OptimizeSettingsPanel.Children.Clear()
        $searchText = if ($OptimizeSearchBox.Text) { $OptimizeSearchBox.Text.Trim() } else { '' }
        $filterTag = 'All'
        if ($OptimizeFilterCombo.SelectedItem -and $OptimizeFilterCombo.SelectedItem.Tag) {
            $filterTag = [string]$OptimizeFilterCombo.SelectedItem.Tag
        }

        $isGlobalSearch = (-not [string]::IsNullOrWhiteSpace($searchText)) -or ($filterTag -eq 'Pending')
        if ($isGlobalSearch) {
            $sourceList = $script:OptimizeCatalog.Settings
            $OptimizeCatTitle.Text = if ($searchText) { "Search Results: `"$searchText`"" } else { "Pending Changes" }
            $OptimizeCatDesc.Text = "Searching across all 12 Optimize & Customize categories."
        } else {
            $catDef = $script:OptimizeCatalog.Categories | Where-Object { $_.Id -eq $script:OptimizeSelectedCat } | Select-Object -First 1
            $sourceList = @($script:OptimizeCatalog.ByFeature[$script:OptimizeSelectedCat])
            $OptimizeCatTitle.Text = if ($catDef) { $catDef.Title } else { $script:OptimizeSelectedCat }
            $OptimizeCatDesc.Text = if ($catDef) { $catDef.Desc } else { '' }
        }

        $filtered = New-Object System.Collections.ArrayList
        foreach ($s in $sourceList) {
            if (-not (Test-OptimizeSettingAvailable -Setting $s -Build $script:OptimizeBuildNum)) { continue }
            $mat = Resolve-OptimizeSettingMatrix -Setting $s -Build $script:OptimizeBuildNum

            if ($searchText) {
                $hit = ($s.n -like "*$searchText*") -or ($s.d -like "*$searchText*") -or ($s.g -like "*$searchText*") -or ($s.id -like "*$searchText*")
                if (-not $hit -and $mat -and $mat.tg) {
                    foreach ($t in @($mat.tg)) {
                        if (($t.p -like "*$searchText*") -or ($t.n -like "*$searchText*")) { $hit = $true; break }
                    }
                }
                if (-not $hit) { continue }
            }

            if ($filterTag -eq 'Pending') {
                if (-not $script:OptimizePendingChanges.ContainsKey($s.id)) { continue }
            } elseif ($filterTag -eq 'Recommended') {
                $hasRec = $mat -and (@($mat.op) | Where-Object { (Get-OptProp $_ 'r') -eq 1 }).Count -gt 0
                if (-not $hasRec) { continue }
            } elseif ($filterTag -eq 'DiffDefault') {
                $defOpt = if ($mat) { @($mat.op) | Where-Object { (Get-OptProp $_ 'd') -eq 1 } | Select-Object -First 1 } else { $null }
                $curVal = if ($script:OptimizeCurrentStates.ContainsKey($s.id)) { $script:OptimizeCurrentStates[$s.id] } else { $null }
                if ($null -eq $defOpt -or $null -eq $curVal -or "$curVal" -eq "$($defOpt.l)") { continue }
            }

            [void]$filtered.Add($s)
        }

        $OptimizeCatCount.Text = "$($filtered.Count) setting(s)"
        if ($filtered.Count -eq 0) {
            $emptyTb = New-Object System.Windows.Controls.TextBlock
            $emptyTb.Text = "No matching settings found."
            $emptyTb.Foreground = $script:OptBrushMuted
            $emptyTb.Margin = New-Object System.Windows.Thickness(4,12,4,4)
            [void]$OptimizeSettingsPanel.Children.Add($emptyTb)
            return
        }

        # Group settings cleanly
        $grouped = [ordered]@{}
        foreach ($s in $filtered) {
            $gKey = if ($isGlobalSearch) { "$($s.f) - $($s.g)" } else { $s.g }
            if (-not $grouped.Contains($gKey)) { $grouped[$gKey] = New-Object System.Collections.ArrayList }
            [void]$grouped[$gKey].Add($s)
        }

        foreach ($gName in $grouped.Keys) {
            $items = $grouped[$gName]
            $exp = New-Object System.Windows.Controls.Expander
            $exp.Header = "$gName ($($items.Count))"
            $exp.IsExpanded = $true
            $exp.Margin = New-Object System.Windows.Thickness(0,0,0,10)
            $exp.BorderBrush = $script:OptBrushBorder
            $exp.BorderThickness = New-Object System.Windows.Thickness(1)
            $exp.Padding = New-Object System.Windows.Thickness(8,4,8,8)

            $gStack = New-Object System.Windows.Controls.StackPanel
            $gStack.Margin = New-Object System.Windows.Thickness(0,6,0,0)

            foreach ($s in $items) {
                $mat = Resolve-OptimizeSettingMatrix -Setting $s -Build $script:OptimizeBuildNum
                $isPending = $script:OptimizePendingChanges.ContainsKey($s.id)
                $curVal = if ($script:OptimizeCurrentStates.ContainsKey($s.id)) { $script:OptimizeCurrentStates[$s.id] } else { $null }
                $effVal = if ($isPending) { $script:OptimizePendingChanges[$s.id] } else { $curVal }
                $needsAdmin = ((Get-OptProp $s 'a') -eq 1)
                $isLocked = ($needsAdmin -and -not $isActualAdmin)

                $rowBorder = New-Object System.Windows.Controls.Border
                $rowBorder.Background = if ($isPending) { $script:OptBrushPendingBg } else { $script:OptBrushRowBg }
                $rowBorder.BorderBrush = if ($isPending) { $script:OptBrushAccent } else { $script:OptBrushBorder }
                $rowBorder.BorderThickness = if ($isPending) { New-Object System.Windows.Thickness(3,1,1,1) } else { New-Object System.Windows.Thickness(1) }
                $rowBorder.CornerRadius = New-Object System.Windows.CornerRadius(4)
                $rowBorder.Padding = New-Object System.Windows.Thickness(10,7,10,7)
                $rowBorder.Margin = New-Object System.Windows.Thickness(0,0,0,5)
                $rowBorder.ToolTip = Format-OptimizeSettingTooltip -Setting $s -Matrix $mat

                # Right-click context menu on each setting row
                $cm = New-Object System.Windows.Controls.ContextMenu
                $miRevert = New-Object System.Windows.Controls.MenuItem
                $miRevert.Header = "Revert Pending Change"
                $miRevert.Tag = $s.id
                $miRevert.IsEnabled = $isPending
                $miRevert.Add_Click({
                    param($sender, $ev)
                    $sid = [string]$sender.Tag
                    if ($script:OptimizePendingChanges.ContainsKey($sid)) {
                        $script:OptimizePendingChanges.Remove($sid)
                        Update-OptimizeSidebarBadges
                        Update-OptimizeActionBar
                        Render-OptimizeSettingsPanel
                    }
                })
                [void]$cm.Items.Add($miRevert)

                if ($mat -and @($mat.tg).Count -gt 0 -and $mat.tg[0].k -eq 'Registry') {
                    $miCopy = New-Object System.Windows.Controls.MenuItem
                    $miCopy.Header = "Copy Registry Path"
                    $miCopy.Tag = "$($mat.tg[0].p)"
                    $miCopy.Add_Click({
                        param($sender, $ev)
                        try { [System.Windows.Clipboard]::SetText([string]$sender.Tag) } catch {}
                    })
                    [void]$cm.Items.Add($miCopy)
                }
                $rowBorder.ContextMenu = $cm

                $grid = New-Object System.Windows.Controls.Grid
                $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
                $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = [System.Windows.GridLength]::Auto
                [void]$grid.ColumnDefinitions.Add($c0)
                [void]$grid.ColumnDefinitions.Add($c1)

                # Left info stack
                $infoStack = New-Object System.Windows.Controls.StackPanel
                $infoStack.Margin = New-Object System.Windows.Thickness(0,0,12,0)
                $titleRow = New-Object System.Windows.Controls.WrapPanel
                $tName = New-Object System.Windows.Controls.TextBlock
                $tName.Text = $s.n
                $tName.FontWeight = 'SemiBold'
                $tName.Foreground = if ($isLocked) { $script:OptBrushDim } else { $script:OptBrushFg }
                $tName.TextWrapping = 'Wrap'
                [void]$titleRow.Children.Add($tName)

                if ($isPending) {
                    $bPend = New-Object System.Windows.Controls.TextBlock
                    $bPend.Text = "  [Pending]"
                    $bPend.Foreground = $script:OptBrushWarn
                    $bPend.FontSize = 11
                    $bPend.FontWeight = 'Bold'
                    $bPend.VerticalAlignment = 'Center'
                    [void]$titleRow.Children.Add($bPend)
                }
                if ($isLocked) {
                    $bAdm = New-Object System.Windows.Controls.TextBlock
                    $bAdm.Text = "  [Admin Required]"
                    $bAdm.Foreground = $script:OptBrushAdmin
                    $bAdm.FontSize = 11
                    $bAdm.VerticalAlignment = 'Center'
                    [void]$titleRow.Children.Add($bAdm)
                }
                $sWarn = Get-OptProp $s 'w'; if ($null -ne $sWarn -and @($sWarn).Count -gt 0) {
                    $bWarn = New-Object System.Windows.Controls.TextBlock
                    $bWarn.Text = "  [!]"
                    $bWarn.Foreground = $script:OptBrushWarn
                    $bWarn.FontSize = 11
                    $bWarn.FontWeight = 'Bold'
                    $bWarn.VerticalAlignment = 'Center'
                    [void]$titleRow.Children.Add($bWarn)
                }
                [void]$infoStack.Children.Add($titleRow)

                if ($s.d) {
                    $tDesc = New-Object System.Windows.Controls.TextBlock
                    $tDesc.Text = $s.d
                    $tDesc.Foreground = $script:OptBrushMuted
                    $tDesc.FontSize = 11
                    $tDesc.TextWrapping = 'Wrap'
                    $tDesc.Margin = New-Object System.Windows.Thickness(0,2,0,0)
                    [void]$infoStack.Children.Add($tDesc)
                }
                [System.Windows.Controls.Grid]::SetColumn($infoStack, 0)
                [void]$grid.Children.Add($infoStack)

                # Right control
                $ctrlHost = New-Object System.Windows.Controls.StackPanel
                $ctrlHost.Orientation = 'Horizontal'
                $ctrlHost.VerticalAlignment = 'Center'
                [System.Windows.Controls.Grid]::SetColumn($ctrlHost, 1)

                switch ($s.c) {
                    'Toggle' {
                        $chk = New-Object System.Windows.Controls.CheckBox
                        $chk.Tag = @{ Id = $s.id; Border = $rowBorder }
                        $chk.IsEnabled = (-not $isLocked)
                        $chk.VerticalAlignment = 'Center'
                        $chk.Content = if ($effVal -eq 'On') { 'On' } elseif ($effVal -eq 'Off') { 'Off' } else { 'Custom' }
                        $chk.Foreground = if ($effVal -eq 'On') { $script:OptBrushRec } else { $script:OptBrushMuted }
                        if ($effVal -eq 'On') { $chk.IsChecked = $true }
                        elseif ($effVal -eq 'Off') { $chk.IsChecked = $false }
                        else { $chk.IsThreeState = $true; $chk.IsChecked = $null }
                        $chk.Add_Click({
                            param($sender, $ev)
                            if ($script:SuppressOptimizeEvents) { return }
                            $sender.IsThreeState = $false
                            $newLabel = if ($sender.IsChecked -eq $true) { 'On' } else { 'Off' }
                            $sender.Content = $newLabel
                            $sender.Foreground = if ($newLabel -eq 'On') { $script:OptBrushRec } else { $script:OptBrushMuted }
                            $sid = $sender.Tag.Id
                            Set-OptimizePendingValue -SettingId $sid -Value $newLabel
                            $isP = $script:OptimizePendingChanges.ContainsKey($sid)
                            $sender.Tag.Border.Background = if ($isP) { $script:OptBrushPendingBg } else { $script:OptBrushRowBg }
                            $sender.Tag.Border.BorderBrush = if ($isP) { $script:OptBrushAccent } else { $script:OptBrushBorder }
                            $sender.Tag.Border.BorderThickness = if ($isP) { New-Object System.Windows.Thickness(3,1,1,1) } else { New-Object System.Windows.Thickness(1) }
                        })
                        [void]$ctrlHost.Children.Add($chk)
                    }
                    { $_ -in @('Selection', 'KeyedSelection') } {
                        if ($s.id -in @('theme-wallpaper-picture', 'theme-wallpaper-color')) {
                            $tb = New-Object System.Windows.Controls.TextBox
                            $tb.Width = 175
                            $tb.Padding = New-Object System.Windows.Thickness(4,3,4,3)
                            $tb.Text = if ($null -ne $effVal) { "$effVal" } else { '' }
                            $tb.IsEnabled = (-not $isLocked)
                            $tb.Tag = @{ Id = $s.id; Border = $rowBorder }
                            $tb.Add_TextChanged({
                                param($sender, $ev)
                                if ($script:SuppressOptimizeEvents) { return }
                                $sid = $sender.Tag.Id
                                Set-OptimizePendingValue -SettingId $sid -Value $sender.Text
                            })
                            [void]$ctrlHost.Children.Add($tb)
                            if ($s.id -eq 'theme-wallpaper-picture') {
                                $bBtn = New-Object System.Windows.Controls.Button
                                $bBtn.Content = '...'
                                $bBtn.Padding = New-Object System.Windows.Thickness(8,3,8,3)
                                $bBtn.Margin = New-Object System.Windows.Thickness(4,0,0,0)
                                $bBtn.Tag = $tb
                                $bBtn.Add_Click({
                                    param($sender, $ev)
                                    $dlg = New-Object Microsoft.Win32.OpenFileDialog
                                    $dlg.Filter = "Images|*.jpg;*.jpeg;*.png;*.bmp;*.webp|All Files|*.*"
                                    if ($dlg.ShowDialog() -eq $true) { $sender.Tag.Text = $dlg.FileName }
                                })
                                [void]$ctrlHost.Children.Add($bBtn)
                            }
                        } else {
                            $cb = New-Object System.Windows.Controls.ComboBox
                            $cb.Width = 225
                            $cb.IsEnabled = (-not $isLocked)
                            $cb.Tag = @{ Id = $s.id; Border = $rowBorder }

                            $opts = if ($mat) { @($mat.op) } else { @() }
                            if ($opts.Count -gt 0) {
                                foreach ($o in $opts) {
                                    $cbi = New-Object System.Windows.Controls.ComboBoxItem
                                    $disp = [string]$o.l
                                    if ((Get-OptProp $o 'r') -eq 1) { $disp += "  [Rec]" }
                                    elseif ((Get-OptProp $o 'd') -eq 1) { $disp += "  [Default]" }
                                    $cbi.Content = $disp
                                    $cbi.Tag = [string]$o.l
                                    [void]$cb.Items.Add($cbi)
                                    if ("$effVal" -eq "$($o.l)") { $cb.SelectedItem = $cbi }
                                }
                            } else {
                                $dynOpts = Get-OptimizeDynamicOptions -SettingId $s.id
                                foreach ($do in $dynOpts) {
                                    $cbi = New-Object System.Windows.Controls.ComboBoxItem
                                    $cbi.Content = $do.Label
                                    $cbi.Tag = $do.Value
                                    [void]$cb.Items.Add($cbi)
                                    if ("$effVal" -eq "$($do.Value)") { $cb.SelectedItem = $cbi }
                                }
                            }

                            $cb.Add_SelectionChanged({
                                param($sender, $ev)
                                if ($script:SuppressOptimizeEvents) { return }
                                if ($null -eq $sender.SelectedItem) { return }
                                $sid = $sender.Tag.Id
                                $val = [string]$sender.SelectedItem.Tag
                                Set-OptimizePendingValue -SettingId $sid -Value $val
                                $isP = $script:OptimizePendingChanges.ContainsKey($sid)
                                $sender.Tag.Border.Background = if ($isP) { $script:OptBrushPendingBg } else { $script:OptBrushRowBg }
                                $sender.Tag.Border.BorderBrush = if ($isP) { $script:OptBrushAccent } else { $script:OptBrushBorder }
                                $sender.Tag.Border.BorderThickness = if ($isP) { New-Object System.Windows.Thickness(3,1,1,1) } else { New-Object System.Windows.Thickness(1) }
                            })
                            [void]$ctrlHost.Children.Add($cb)
                        }
                    }
                    'Slider' {
                        $unit = if ($mat -and @($mat.tg).Count -gt 0) { [string](Get-OptProp $mat.tg[0] 'u') } else { '' }
                        $maxVal = if ($unit -eq '%') { 100 } elseif ($unit -eq 'Minutes') { 180 } elseif ($unit -eq 'Milliseconds') { 5000 } else { 100 }
                        $curNum = 0
                        if ($null -ne $effVal) { try { $curNum = [int]$effVal } catch {} }
                        if ($curNum -gt $maxVal) { $maxVal = $curNum }

                        $valTb = New-Object System.Windows.Controls.TextBlock
                        $valTb.Width = 65
                        $valTb.TextAlignment = 'Right'
                        $valTb.VerticalAlignment = 'Center'
                        $valTb.Foreground = $script:OptBrushFg
                        $valTb.Margin = New-Object System.Windows.Thickness(0,0,8,0)
                        $valTb.Text = if ($null -ne $effVal) { "$curNum $unit".Trim() } else { "N/A" }

                        $sl = New-Object System.Windows.Controls.Slider
                        $sl.Width = 140
                        $sl.Minimum = 0
                        $sl.Maximum = $maxVal
                        $sl.IsSnapToTickEnabled = $true
                        $sl.TickFrequency = if ($unit -eq 'Milliseconds') { 10 } else { 1 }
                        $sl.Value = $curNum
                        $sl.IsEnabled = (-not $isLocked)
                        $sl.VerticalAlignment = 'Center'
                        $sl.Tag = @{ Id = $s.id; Border = $rowBorder; Label = $valTb; Unit = $unit }
                        $sl.Add_ValueChanged({
                            param($sender, $ev)
                            if ($script:SuppressOptimizeEvents) { return }
                            $vInt = [int][Math]::Round($sender.Value)
                            $sender.Tag.Label.Text = "$vInt $($sender.Tag.Unit)".Trim()
                            $sid = $sender.Tag.Id
                            Set-OptimizePendingValue -SettingId $sid -Value $vInt
                            $isP = $script:OptimizePendingChanges.ContainsKey($sid)
                            $sender.Tag.Border.Background = if ($isP) { $script:OptBrushPendingBg } else { $script:OptBrushRowBg }
                            $sender.Tag.Border.BorderBrush = if ($isP) { $script:OptBrushAccent } else { $script:OptBrushBorder }
                        })
                        [void]$ctrlHost.Children.Add($valTb)
                        [void]$ctrlHost.Children.Add($sl)
                    }
                    'TextBox' {
                        $tb = New-Object System.Windows.Controls.TextBox
                        $tb.Width = 175
                        $tb.Padding = New-Object System.Windows.Thickness(4,3,4,3)
                        $tb.Text = if ($null -ne $effVal) { "$effVal" } else { '' }
                        $tb.IsEnabled = (-not $isLocked)
                        $tb.Tag = @{ Id = $s.id; Border = $rowBorder }
                        $tb.Add_TextChanged({
                            param($sender, $ev)
                            if ($script:SuppressOptimizeEvents) { return }
                            Set-OptimizePendingValue -SettingId $sender.Tag.Id -Value $sender.Text
                        })
                        $bBtn = New-Object System.Windows.Controls.Button
                        $bBtn.Content = '...'
                        $bBtn.Padding = New-Object System.Windows.Thickness(8,3,8,3)
                        $bBtn.Margin = New-Object System.Windows.Thickness(4,0,0,0)
                        $bBtn.Tag = $tb
                        $bBtn.Add_Click({
                            param($sender, $ev)
                            Add-Type -AssemblyName System.Windows.Forms
                            $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
                            if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $sender.Tag.Text = $fbd.SelectedPath }
                        })
                        [void]$ctrlHost.Children.Add($tb)
                        [void]$ctrlHost.Children.Add($bBtn)
                    }
                    'Action' {
                        $actBtn = New-Object System.Windows.Controls.Button
                        $actBtn.Content = if ($isPending) { "Queued" } else { "Stage Action" }
                        $actBtn.Padding = New-Object System.Windows.Thickness(12,4,12,4)
                        $actBtn.IsEnabled = (-not $isLocked)
                        $actBtn.Tag = @{ Id = $s.id; Border = $rowBorder }
                        $actBtn.Add_Click({
                            param($sender, $ev)
                            $sid = $sender.Tag.Id
                            if ($script:OptimizePendingChanges.ContainsKey($sid)) {
                                $script:OptimizePendingChanges.Remove($sid)
                                $sender.Content = "Stage Action"
                            } else {
                                $script:OptimizePendingChanges[$sid] = 'Run'
                                $sender.Content = "Queued"
                            }
                            Update-OptimizeSidebarBadges
                            Update-OptimizeActionBar
                            $isP = $script:OptimizePendingChanges.ContainsKey($sid)
                            $sender.Tag.Border.Background = if ($isP) { $script:OptBrushPendingBg } else { $script:OptBrushRowBg }
                            $sender.Tag.Border.BorderBrush = if ($isP) { $script:OptBrushAccent } else { $script:OptBrushBorder }
                        })
                        [void]$ctrlHost.Children.Add($actBtn)
                    }
                }

                [void]$grid.Children.Add($ctrlHost)
                $rowBorder.Child = $grid
                [void]$gStack.Children.Add($rowBorder)
            }

            $exp.Content = $gStack
            [void]$OptimizeSettingsPanel.Children.Add($exp)
        }
    } finally {
        $script:SuppressOptimizeEvents = $false
    }
}

# Search & Filter Events
$OptimizeSearchBox.Add_TextChanged({
    if ($script:SuppressOptimizeEvents) { return }
    Update-OptimizeSidebarBadges
    Render-OptimizeSettingsPanel
})
$OptimizeSearchClearBtn.Add_Click({
    $OptimizeSearchBox.Text = ''
})
$OptimizeFilterCombo.Add_SelectionChanged({
    if ($script:SuppressOptimizeEvents) { return }
    Render-OptimizeSettingsPanel
})

# Presets: Winhance Recommended (Category) & Windows Defaults (Category)
$BtnOptWinhanceRec.Add_Click({
    $catItems = @($script:OptimizeCatalog.ByFeature[$script:OptimizeSelectedCat])
    $staged = 0
    foreach ($s in $catItems) {
        if (-not (Test-OptimizeSettingAvailable -Setting $s -Build $script:OptimizeBuildNum)) { continue }
        if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
        $mat = Resolve-OptimizeSettingMatrix -Setting $s -Build $script:OptimizeBuildNum
        if ($null -eq $mat) { continue }
        $recOpt = @($mat.op) | Where-Object { (Get-OptProp $_ 'r') -eq 1 } | Select-Object -First 1
        if ($null -ne $recOpt) {
            Set-OptimizePendingValue -SettingId $s.id -Value ([string]$recOpt.l)
            $staged++
        }
    }
    Render-OptimizeSettingsPanel
    $StatusText.Text = "Staged Winhance Recommended values for $($script:OptimizeSelectedCat) ($staged setting(s) evaluated). Click 'Apply Changes' to save."
})

$BtnOptResetCat.Add_Click({
    $catItems = @($script:OptimizeCatalog.ByFeature[$script:OptimizeSelectedCat])
    $staged = 0
    foreach ($s in $catItems) {
        if (-not (Test-OptimizeSettingAvailable -Setting $s -Build $script:OptimizeBuildNum)) { continue }
        if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
        $mat = Resolve-OptimizeSettingMatrix -Setting $s -Build $script:OptimizeBuildNum
        if ($null -eq $mat) { continue }
        $defOpt = @($mat.op) | Where-Object { (Get-OptProp $_ 'd') -eq 1 } | Select-Object -First 1
        if ($null -ne $defOpt) {
            Set-OptimizePendingValue -SettingId $s.id -Value ([string]$defOpt.l)
            $staged++
        }
    }
    Render-OptimizeSettingsPanel
    $StatusText.Text = "Staged Windows Default values for $($script:OptimizeSelectedCat) ($staged setting(s) evaluated). Click 'Apply Changes' to save."
})

# Presets: Privacy Templates (Minimal / Standard / Maximal)
$BtnPrivacyMinimal.Add_Click({
    $tpl = Get-OptimizePrivacyTemplateIds -Template 'Minimal'
    foreach ($k in $tpl.Keys) {
        if ($script:OptimizeCatalog.ById.ContainsKey($k)) {
            $s = $script:OptimizeCatalog.ById[$k]
            if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
            Set-OptimizePendingValue -SettingId $k -Value $tpl[$k]
        }
    }
    $script:OptimizeSelectedCat = 'Privacy'
    Update-OptimizeSidebarBadges
    Render-OptimizeSettingsPanel
    $StatusText.Text = "Minimal privacy template staged. Click 'Apply Changes' to save."
})

$BtnPrivacyStandard.Add_Click({
    $tpl = Get-OptimizePrivacyTemplateIds -Template 'Standard'
    foreach ($k in $tpl.Keys) {
        if ($script:OptimizeCatalog.ById.ContainsKey($k)) {
            $s = $script:OptimizeCatalog.ById[$k]
            if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
            Set-OptimizePendingValue -SettingId $k -Value $tpl[$k]
        }
    }
    $script:OptimizeSelectedCat = 'Privacy'
    Update-OptimizeSidebarBadges
    Render-OptimizeSettingsPanel
    $StatusText.Text = "Standard privacy template staged. Click 'Apply Changes' to save."
})

$BtnPrivacyMaximal.Add_Click({
    $warnMsg = "The Maximal privacy template will also stage security and hardware-impacting options:`n`n" +
               "- Disable SmartScreen Filter (reduces phishing/malware protection)`n" +
               "- Disable Windows Defender Telemetry (MAPS/Spynet)`n" +
               "- Prevent BitLocker Auto-Encryption`n" +
               "- Deny apps access to Camera and Microphone`n`n" +
               "Stage all Maximal privacy options?"
    $res = [System.Windows.MessageBox]::Show($warnMsg, "Confirm Maximal Privacy Template", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($res -eq 'Yes') {
        $tpl = Get-OptimizePrivacyTemplateIds -Template 'Maximal'
        foreach ($k in $tpl.Keys) {
            if ($script:OptimizeCatalog.ById.ContainsKey($k)) {
                $s = $script:OptimizeCatalog.ById[$k]
                if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
                Set-OptimizePendingValue -SettingId $k -Value $tpl[$k]
            }
        }
        $script:OptimizeSelectedCat = 'Privacy'
        Update-OptimizeSidebarBadges
        Render-OptimizeSettingsPanel
        $StatusText.Text = "Maximal privacy template staged. Click 'Apply Changes' to save."
    }
})

# Export / Import Config JSON
$BtnOptExport.Add_Click({
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = "JSON Config (*.json)|*.json"
    $dlg.FileName = "WinToolsUI-Optimize-Config.json"
    if ($dlg.ShowDialog() -eq $true) {
        $exportMap = [ordered]@{}
        foreach ($s in $script:OptimizeCatalog.Settings) {
            if ($script:OptimizePendingChanges.ContainsKey($s.id)) {
                $exportMap[$s.id] = $script:OptimizePendingChanges[$s.id]
            } elseif ($script:OptimizeCurrentStates.ContainsKey($s.id) -and $null -ne $script:OptimizeCurrentStates[$s.id]) {
                $exportMap[$s.id] = $script:OptimizeCurrentStates[$s.id]
            }
        }
        $doc = [ordered]@{
            app = 'WinToolsUI'
            catalogVersion = $script:OptimizeCatalog.Version
            exportedAt = (Get-Date).ToString('o')
            settings = $exportMap
        }
        [System.IO.File]::WriteAllText($dlg.FileName, ($doc | ConvertTo-Json -Depth 5), [System.Text.UTF8Encoding]::new($false))
        $StatusText.Text = "Exported $($exportMap.Count) Optimize & Customize setting(s) to $($dlg.FileName)."
    }
})

$BtnOptImport.Add_Click({
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = "JSON Config (*.json)|*.json"
    if ($dlg.ShowDialog() -eq $true) {
        try {
            $doc = Get-Content -LiteralPath $dlg.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
            $settingsObj = if ($doc.PSObject.Properties['settings']) { $doc.settings } else { $doc }
            $imported = 0
            foreach ($prop in $settingsObj.PSObject.Properties) {
                if ($script:OptimizeCatalog.ById.ContainsKey($prop.Name)) {
                    $s = $script:OptimizeCatalog.ById[$prop.Name]
                    if ((Get-OptProp $s 'a') -eq 1 -and -not $isActualAdmin) { continue }
                    Set-OptimizePendingValue -SettingId $prop.Name -Value $prop.Value
                    $imported++
                }
            }
            Render-OptimizeSettingsPanel
            $StatusText.Text = "Imported $imported setting(s) from $($dlg.FileName). Review pending changes and click 'Apply Changes'."
        } catch {
            [System.Windows.MessageBox]::Show("Failed to import config JSON:`n$($_.Exception.Message)", "Import Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
        }
    }
})

# Restart Explorer
$BtnOptRestartExplorer.Add_Click({
    try {
        Stop-Process -Name explorer -Force -ErrorAction SilentlyContinue
        Start-Sleep -Milliseconds 400
        if (-not (Get-Process -Name explorer -ErrorAction SilentlyContinue)) {
            Start-Process explorer.exe
        }
        $StatusText.Text = "Windows Explorer restarted."
    } catch {
        $StatusText.Text = "Failed to restart Explorer: $($_.Exception.Message)"
    }
})

# Optimize sidebar & settings are lazily initialized on first visit to the Optimize tab (Initialize-OptimizeTab)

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
    $UtilWslSetupBtn.IsEnabled = $false
    $UtilWslUpdateBtn.IsEnabled = $false
    $UtilWslShutdownBtn.IsEnabled = $false
    $UtilWslDisableBtn.IsEnabled = $false
    $UtilWslInstallDistroBtn.IsEnabled = $false
    $UtilWslUnregisterBtn.IsEnabled = $false
    
    # Standard user: HKCU customizations remain enabled; HKLM/System settings are locked individually
    $OptimizeAdminWarning.Visibility = 'Visible'
}

# Hibernate / Fast Startup toggles are lazily updated on first visit to the Utilities tab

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
$HoldToggleBtn = $Window.FindName("HoldToggleBtn")
$UninstallBtn = $Window.FindName("UninstallBtn")
$UpdateBtn = $Window.FindName("UpdateBtn")
$UpdateAllBtn = $Window.FindName("UpdateAllBtn")
$SearchInstalledBox = $Window.FindName("SearchInstalledBox")
$InstalledFilterCombo = $Window.FindName("InstalledFilterCombo")
$SyncNativePinCheck = $Window.FindName("SyncNativePinCheck")
$InstalledTabs = $Window.FindName("InstalledTabs")
$InstalledGrid = $Window.FindName("InstalledGrid")
$InstalledMenuDetails = $Window.FindName("InstalledMenuDetails")
$InstalledMenuCopyId = $Window.FindName("InstalledMenuCopyId")
$InstalledMenuHoldToggle = $Window.FindName("InstalledMenuHoldToggle")
$InstalledMenuUninstall = $Window.FindName("InstalledMenuUninstall")
$InstalledMenuUninstallInteractive = $Window.FindName("InstalledMenuUninstallInteractive")
$InstalledMenuForceUninstall = $Window.FindName("InstalledMenuForceUninstall")

$WindowsAppsGrid = $Window.FindName("WindowsAppsGrid")
$WindowsAppsMenuDetails = $Window.FindName("WindowsAppsMenuDetails")
$WindowsAppsMenuCopyId = $Window.FindName("WindowsAppsMenuCopyId")
$WindowsAppsMenuHoldToggle = $Window.FindName("WindowsAppsMenuHoldToggle")
$WindowsAppsMenuUninstall = $Window.FindName("WindowsAppsMenuUninstall")
$WindowsAppsMenuUninstallInteractive = $Window.FindName("WindowsAppsMenuUninstallInteractive")
$WindowsAppsMenuForceUninstall = $Window.FindName("WindowsAppsMenuForceUninstall")
$RemoveProvisionedAppxCheck = $Window.FindName("RemoveProvisionedAppxCheck")

$script:HeldAppsConfig = Get-HeldAppsConfig
if ($SyncNativePinCheck) {
    $SyncNativePinCheck.IsChecked = [bool]$script:HeldAppsConfig.SyncNativePin
}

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
    param([int]$MaxRunspaces = 4)
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $sharedFunctions = @(
        'Format-WingetLogLine',
        'ConvertFrom-WingetOutput',
        'ConvertFrom-ChocoOutput',
        'ConvertFrom-ChocoOutdated',
        'ConvertFrom-WingetPinOutput',
        'ConvertFrom-ChocoPinOutput',
        'Format-WslText',
        'Get-WslCuratedDistros',
        'ConvertFrom-WslListVerbose',
        'ConvertFrom-WslListOnline',
        'ConvertFrom-WslStatusOutput',
        'ConvertFrom-DismFeatureState',
        'Test-DismRebootRequired',
        'ConvertFrom-WmiFeatureInstallState',
        'ConvertFrom-CbsPackageState',
        'Get-WslFeatureStatesFast',
        'Invoke-WslCommandWithTimeout',
        'Split-CommandLine',
        'Test-SafeInstallLocation',
        'Get-RegistryUninstallEntries',
        'Merge-InstalledAppsWithRegistry',
        'Get-UninstallExitCodeInfo',
        'Get-MsiUninstallArguments',
        'Build-UninstallPlan',
        'Get-UninstallBackupDir',
        'Export-RegistryKeyBackup',
        'Get-OptProp',
        'Get-OptimizeCategoryDefinitions',
        'Get-WindowsBuildNumber',
        'Test-OptimizeSettingAvailable',
        'Resolve-OptimizeSettingMatrix',
        'ConvertTo-PSRegistryPath',
        'Parse-OptimizeCellSpec',
        'ConvertFrom-OptimizeHexBytes',
        'Compare-OptimizeRegistryValue',
        'Get-OptimizeRegistryValueFast',
        'Get-ActivePowerSettingsCache',
        'Get-ScheduledTasksStateCache',
        'Get-OptimizeSettingState',
        'Get-OptimizeDiffPlan',
        'Send-ShellSettingChange',
        'Invoke-OptimizeSettingApply',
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

$script:runspacePool = New-WorkerRunspacePool -MaxRunspaces 4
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
                $hasWinget = [bool](Get-Command winget -ErrorAction SilentlyContinue)
                $hasChoco  = [bool](Get-Command choco -ErrorAction SilentlyContinue)

                # Launch Winget pins and Chocolatey list/outdated/pins in parallel while Winget list (or native scan) runs
                $wingetPinPs = $null; $wingetPinAsync = $null
                $chocoListPs = $null; $chocoListAsync = $null
                $chocoOutPs  = $null; $chocoOutAsync  = $null
                $chocoPinPs  = $null; $chocoPinAsync  = $null

                if ($hasWinget -and $Hash.RunspacePool) {
                    $wingetPinPs = [PowerShell]::Create().AddScript({
                        $raw = [System.Collections.Generic.List[string]]::new()
                        try {
                            & winget pin list --disable-interactivity 2>&1 | ForEach-Object { $raw.Add($_.ToString()) }
                        } catch {}
                        return (ConvertFrom-WingetPinOutput $raw)
                    })
                    $wingetPinPs.RunspacePool = $Hash.RunspacePool
                    $wingetPinAsync = $wingetPinPs.BeginInvoke()
                }

                if ($hasChoco -and $Hash.RunspacePool) {
                    $chocoListArgs = Get-ChocoListArgs
                    $Hash.LogQueue.Enqueue(">>> Executing (parallel): choco $($chocoListArgs -join ' ') & choco outdated & choco pin list")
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

                    $chocoPinPs = [PowerShell]::Create().AddScript({
                        $raw = [System.Collections.Generic.List[string]]::new()
                        try {
                            & choco pin list -r 2>&1 | ForEach-Object { $raw.Add($_.ToString()) }
                        } catch {}
                        return (ConvertFrom-ChocoPinOutput $raw)
                    })
                    $chocoPinPs.RunspacePool = $Hash.RunspacePool
                    $chocoPinAsync = $chocoPinPs.BeginInvoke()
                }

                try {
                    # 1. Fetch Winget Packages (or Fallback to Native)
                    if ($hasWinget) {
                        $rawWinget = [System.Collections.Generic.List[string]]::new()
                        $Hash.LogQueue.Enqueue(">>> Executing: winget list")
                        $wingetArgs = @("list", "--accept-source-agreements", "--disable-interactivity")
                        & winget @wingetArgs 2>&1 | ForEach-Object {
                            $line = $_.ToString()
                            Write-FilteredLog $line
                            $rawWinget.Add($line)
                        }
                        $parsedWinget = ConvertFrom-WingetOutput $rawWinget

                        $wingetPins = @{}
                        if ($wingetPinPs -and $wingetPinAsync) {
                            try {
                                $wpRes = $wingetPinPs.EndInvoke($wingetPinAsync)
                                if ($wpRes -and $wpRes.Count -gt 0 -and $wpRes[0] -is [hashtable]) {
                                    $wingetPins = $wpRes[0]
                                }
                            } catch {}
                        }

                        foreach ($p in $parsedWinget) {
                            if ($p.Source -ne 'chocolatey') {
                                if ($wingetPins.ContainsKey(([string]$p.Id).ToLowerInvariant())) {
                                    $p.IsPinnedNative = $true
                                }
                                $combinedResults += $p
                            }
                        }
                    } else {
                        $Hash.LogQueue.Enqueue(">>> Winget not found. Loading installed apps natively via Registry & Appx...")

                        if ($IsAdmin) {
                            $appxPackages = Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue
                        } else {
                            $appxPackages = Get-AppxPackage -ErrorAction SilentlyContinue
                        }

                        $appxPackages | Where-Object { $_.IsFramework -eq $false -and $_.NonRemovable -eq $false } | ForEach-Object {
                            $combinedResults += [PSCustomObject]@{
                                Name                 = $_.Name
                                Id                   = $_.PackageFullName
                                Version              = $_.Version
                                Extra                = ""
                                Source               = "Appx (Native)"
                                HasUpdate            = $false
                                Manager              = "NativeAppx"
                                UninstallCommand     = $null
                                QuietUninstallString = ""
                                Publisher            = $_.Publisher
                                InstallLocation      = $_.InstallLocation
                                RegistryKeyPath      = ""
                                ProductCode          = $null
                                WindowsInstaller     = $false
                                IsSelected           = $false
                                IsHeldLocal          = $false
                                IsPinnedNative       = $false
                                IsHeld               = $false
                                HoldStatus           = ""
                            }
                        }
                    }

                    # 2. Collect parallel Chocolatey results (if started)
                    if ($chocoListPs -and $chocoListAsync -and $chocoOutPs -and $chocoOutAsync) {
                        $parsedChoco = @($chocoListPs.EndInvoke($chocoListAsync))
                        $updatesRes  = $chocoOutPs.EndInvoke($chocoOutAsync)
                        $updates = if ($updatesRes -and $updatesRes.Count -gt 0) { $updatesRes[0] } else { @{} }

                        $chocoPins = @{}
                        if ($chocoPinPs -and $chocoPinAsync) {
                            try {
                                $cpRes = $chocoPinPs.EndInvoke($chocoPinAsync)
                                if ($cpRes -and $cpRes.Count -gt 0 -and $cpRes[0] -is [hashtable]) {
                                    $chocoPins = $cpRes[0]
                                }
                            } catch {}
                        }

                        foreach ($p in $parsedChoco) {
                            if ($updates -is [hashtable] -and $updates.ContainsKey($p.Id)) {
                                $p.HasUpdate = $true
                                $p.Extra = $updates[$p.Id]
                            }
                            if ($chocoPins.ContainsKey(([string]$p.Id).ToLowerInvariant())) {
                                $p.IsPinnedNative = $true
                            }
                        }
                        $combinedResults += $parsedChoco
                    }

                    # 3. Always enrich with Windows Registry Uninstall metadata and append Registry-only apps
                    $Hash.LogQueue.Enqueue(">>> Cross-referencing Windows Registry uninstall metadata...")
                    $regEntries = Get-RegistryUninstallEntries
                    $combinedResults = @(Merge-InstalledAppsWithRegistry -Apps $combinedResults -RegistryEntries $regEntries)
                }
                finally {
                    if ($wingetPinPs) { try { $wingetPinPs.Dispose() } catch {} }
                    if ($chocoListPs) { try { $chocoListPs.Dispose() } catch {} }
                    if ($chocoOutPs)  { try { $chocoOutPs.Dispose() } catch {} }
                    if ($chocoPinPs)  { try { $chocoPinPs.Dispose() } catch {} }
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
                $uninstallMode = 'Silent'
                $removeProvisioned = $false
                if ($Query -is [hashtable] -or ($Query -is [psobject] -and $Query -isnot [string])) {
                    if ($Query['Mode']) { $uninstallMode = [string]$Query['Mode'] }
                    elseif ($Query.PSObject.Properties['Mode'] -and $Query.Mode) { $uninstallMode = [string]$Query.Mode }
                    if ($Query -is [hashtable] -and $Query.ContainsKey('RemoveProvisioned')) { $removeProvisioned = [bool]$Query['RemoveProvisioned'] }
                    elseif ($Query.PSObject.Properties['RemoveProvisioned']) { $removeProvisioned = [bool]$Query.RemoveProvisioned }
                }

                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before uninstallation...")
                    New-BypassRestorePoint -Desc "WinToolsUI Uninstall" | Out-Null
                }

                $sessionBackupDir = $null
                $uninstallResults = [System.Collections.Generic.List[psobject]]::new()

                $invokeNativeCommand = {
                    param([string]$CmdLine, [bool]$Hidden = $false)
                    $parsedCmd = Split-CommandLine -CommandLine $CmdLine
                    if ($parsedCmd -and (Test-Path -LiteralPath $parsedCmd.FilePath -ErrorAction SilentlyContinue)) {
                        $spParams = @{ FilePath = $parsedCmd.FilePath; Wait = $true; PassThru = $true; ErrorAction = 'Stop' }
                        if (-not [string]::IsNullOrWhiteSpace($parsedCmd.Arguments)) { $spParams['ArgumentList'] = $parsedCmd.Arguments }
                        if ($Hidden) { $spParams['WindowStyle'] = 'Hidden' }
                        $proc = Start-Process @spParams
                        return [int]$proc.ExitCode
                    } else {
                        $spParams = @{ FilePath = 'cmd.exe'; ArgumentList = @('/c', "`"$CmdLine`""); Wait = $true; PassThru = $true; ErrorAction = 'Stop' }
                        if ($Hidden) { $spParams['WindowStyle'] = 'Hidden' }
                        $proc = Start-Process @spParams
                        return [int]$proc.ExitCode
                    }
                }

                $removeProvisionedHelper = {
                    param([string]$AppIdVal, [string]$AppNameVal)
                    if (-not $removeProvisioned -or -not $IsAdmin) { return }
                    try {
                        $baseName = ($AppIdVal -replace '^MSIX\\', '' -replace '_[0-9a-zA-Z\.~]+$', '')
                        $prov = @(Get-AppxProvisionedPackage -Online -ErrorAction Stop | Where-Object {
                            ($_.DisplayName -eq $baseName) -or ($_.PackageName -like "*$baseName*") -or (-not [string]::IsNullOrWhiteSpace($AppNameVal) -and $_.DisplayName -eq $AppNameVal)
                        })
                        foreach ($pp in $prov) {
                            $Hash.LogQueue.Enqueue(">>> Removing Provisioned Appx Package: $($pp.PackageName)")
                            Remove-AppxProvisionedPackage -Online -PackageName $pp.PackageName -ErrorAction Stop | Out-Null
                            $Hash.LogQueue.Enqueue("[+] Provisioned package removed: $($pp.PackageName)")
                        }
                    } catch {
                        $Hash.LogQueue.Enqueue("[!] Could not remove provisioned package: $($_.Exception.Message)")
                    }
                }

                foreach ($item in @($Id)) {
                    if ($Hash.CancelRequested) {
                        $Hash.LogQueue.Enqueue("[!] Uninstallation cancelled by user.")
                        break
                    }

                    if ($item -is [string]) {
                        $appObj = [PSCustomObject]@{
                            Id = $item; Name = $item; Manager = $Manager; Source = ''
                            UninstallCommand = $item; QuietUninstallString = ''; ProductCode = $null
                            RegistryKeyPath = ''; InstallLocation = ''; Publisher = ''
                        }
                    } else {
                        $appObj = $item
                    }

                    $targetId   = [string]$appObj.Id
                    $targetName = if ($appObj.PSObject.Properties['Name'] -and $appObj.Name) { [string]$appObj.Name } else { $targetId }
                    $mgr        = if ($appObj.PSObject.Properties['Manager'] -and $appObj.Manager) { [string]$appObj.Manager } else { $Manager }
                    $regPath    = if ($appObj.PSObject.Properties['RegistryKeyPath']) { [string]$appObj.RegistryKeyPath } else { '' }
                    $src        = if ($appObj.PSObject.Properties['Source']) { [string]$appObj.Source } else { '' }
                    $isStoreApp = ($src -eq 'msstore') -or ($mgr -eq 'NativeAppx') -or ($targetId -match '_[a-zA-Z0-9]{13}$') -or ($targetId -match '^MSIX\\')

                    $Hash.LogQueue.Enqueue("`r`n=== Uninstalling: $targetName ($mgr) [Mode: $uninstallMode] ===")

                    $plan = @(Build-UninstallPlan -App $appObj -Mode $uninstallMode)
                    if ($plan.Count -eq 0) {
                        $Hash.LogQueue.Enqueue("[-] No uninstall method available for '$targetName'.")
                        $uninstallResults.Add([PSCustomObject]@{
                            App = $appObj; Name = $targetName; Id = $targetId; Manager = $mgr
                            Status = 'Failed'; Success = $false; RebootRequired = $false; ExitCode = -1
                            MethodUsed = 'None'; Message = 'No uninstall command or package ID available.'; BackupFile = $null
                        })
                        continue
                    }

                    $finalSuccess   = $false
                    $finalReboot    = $false
                    $finalStatus    = 'Failed'
                    $finalExitCode  = -1
                    $finalMethod    = 'None'
                    $finalMessage   = 'Uninstall did not complete.'
                    $finalBackup    = $null

                    for ($stepIdx = 0; $stepIdx -lt $plan.Count; $stepIdx++) {
                        if ($Hash.CancelRequested) {
                            $finalStatus = 'Cancelled'; $finalMessage = 'Cancelled by user.'; break
                        }
                        $step = $plan[$stepIdx]
                        $finalMethod = $step.Method
                        $Hash.LogQueue.Enqueue(">>> Step $($stepIdx + 1)/$($plan.Count): $($step.Description)")

                        try {
                            switch ($step.Method) {
                                'ForceRemove' {
                                    $removedAnything = $false
                                    if (-not [string]::IsNullOrWhiteSpace($regPath) -and (Test-Path -LiteralPath $regPath -ErrorAction SilentlyContinue)) {
                                        if (-not $sessionBackupDir) { $sessionBackupDir = Get-UninstallBackupDir }
                                        $bk = Export-RegistryKeyBackup -RegistryPath $regPath -BackupDir $sessionBackupDir
                                        if ($bk.Success) {
                                            $finalBackup = $bk.BackupFile
                                            $Hash.LogQueue.Enqueue("[+] Backed up Uninstall key to: $($bk.BackupFile)")
                                        }
                                        Remove-Item -LiteralPath $regPath -Recurse -Force -ErrorAction Stop
                                        $Hash.LogQueue.Enqueue("[+] Removed Uninstall registry key: $regPath")
                                        $removedAnything = $true
                                    }
                                    if ($isStoreApp) {
                                        $baseId = ($targetId -replace '^MSIX\\', '' -replace '_[0-9a-zA-Z\.~]+$', '')
                                        $pkgs = if ($IsAdmin) { @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue) } else { @(Get-AppxPackage -ErrorAction SilentlyContinue) }
                                        $matchedPkgs = @($pkgs | Where-Object { $_.PackageFullName -eq $targetId -or $_.PackageFamilyName -eq $targetId -or $_.Name -eq $baseId })
                                        foreach ($pk in $matchedPkgs) {
                                            if ($IsAdmin) { Remove-AppxPackage -Package $pk.PackageFullName -AllUsers -ErrorAction SilentlyContinue }
                                            else { Remove-AppxPackage -Package $pk.PackageFullName -ErrorAction SilentlyContinue }
                                            $removedAnything = $true
                                        }
                                        & $removeProvisionedHelper $targetId $targetName
                                    }
                                    $finalSuccess  = $true
                                    $finalStatus   = 'Force Removed'
                                    $finalExitCode = 0
                                    $finalMessage  = if ($removedAnything) { 'Broken registry/package entry removed. Ready for leftover cleanup.' } else { 'No registry key remained. Ready for leftover cleanup.' }
                                }
                                'Choco' {
                                    $global:LASTEXITCODE = 0
                                    & choco uninstall $targetId -y 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                                    $ec = if ($null -ne $LASTEXITCODE) { [int]$LASTEXITCODE } else { 0 }
                                    $info = Get-UninstallExitCodeInfo -ExitCode $ec
                                    $finalExitCode = $ec; $finalSuccess = $info.Success; $finalReboot = $info.RebootRequired
                                    $finalStatus = $info.Status; $finalMessage = $info.Message
                                }
                                { $_ -in @('WingetSilent', 'WingetInteractive') } {
                                    $global:LASTEXITCODE = 0
                                    $wArgs = @($step.Arguments)
                                    & winget @wArgs 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                                    $ec = if ($null -ne $LASTEXITCODE) { [int]$LASTEXITCODE } else { 0 }
                                    $info = Get-UninstallExitCodeInfo -ExitCode $ec
                                    $finalExitCode = $ec; $finalSuccess = $info.Success; $finalReboot = $info.RebootRequired
                                    $finalStatus = $info.Status; $finalMessage = $info.Message
                                    if ($finalSuccess -and $isStoreApp) {
                                        & $removeProvisionedHelper $targetId $targetName
                                    }
                                }
                                { $_ -in @('MsiSilent', 'MsiInteractive') } {
                                    $Hash.LogQueue.Enqueue("Command: msiexec.exe $($step.Arguments)")
                                    $proc = Start-Process -FilePath 'msiexec.exe' -ArgumentList $step.Arguments -Wait -PassThru -ErrorAction Stop
                                    $ec = [int]$proc.ExitCode
                                    $info = Get-UninstallExitCodeInfo -ExitCode $ec
                                    $finalExitCode = $ec; $finalSuccess = $info.Success; $finalReboot = $info.RebootRequired
                                    $finalStatus = $info.Status; $finalMessage = $info.Message
                                }
                                'NativeQuiet' {
                                    $Hash.LogQueue.Enqueue("Command: $($step.Command)")
                                    $ec = & $invokeNativeCommand $step.Command $true
                                    $info = Get-UninstallExitCodeInfo -ExitCode $ec
                                    $finalExitCode = $ec; $finalSuccess = $info.Success; $finalReboot = $info.RebootRequired
                                    $finalStatus = $info.Status; $finalMessage = $info.Message
                                }
                                'NativeInteractive' {
                                    $Hash.LogQueue.Enqueue("Command: $($step.Command)")
                                    $ec = & $invokeNativeCommand $step.Command $false
                                    $info = Get-UninstallExitCodeInfo -ExitCode $ec
                                    $finalExitCode = $ec; $finalSuccess = $info.Success; $finalReboot = $info.RebootRequired
                                    $finalStatus = $info.Status; $finalMessage = $info.Message
                                }
                                'NativeAppx' {
                                    $pkgs = if ($IsAdmin) { @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue) } else { @(Get-AppxPackage -ErrorAction SilentlyContinue) }
                                    $baseId = ($targetId -replace '^MSIX\\', '' -replace '_[0-9a-zA-Z\.~]+$', '')
                                    $matchedPkgs = @($pkgs | Where-Object {
                                        $_.PackageFullName -eq $targetId -or $_.PackageFamilyName -eq $targetId -or $_.Name -eq $baseId -or $_.Name -eq $targetName
                                    })
                                    if ($matchedPkgs.Count -eq 0 -and $mgr -eq 'NativeAppx') {
                                        if ($IsAdmin) { Remove-AppxPackage -Package $targetId -AllUsers -ErrorAction Stop }
                                        else { Remove-AppxPackage -Package $targetId -ErrorAction Stop }
                                    } elseif ($matchedPkgs.Count -gt 0) {
                                        foreach ($pk in $matchedPkgs) {
                                            $Hash.LogQueue.Enqueue(">>> Removing Appx Package: $($pk.PackageFullName)")
                                            if ($IsAdmin) { Remove-AppxPackage -Package $pk.PackageFullName -AllUsers -ErrorAction Stop }
                                            else { Remove-AppxPackage -Package $pk.PackageFullName -ErrorAction Stop }
                                        }
                                    } else {
                                        throw "Matching Appx package not found for '$targetId'."
                                    }
                                    & $removeProvisionedHelper $targetId $targetName
                                    $finalExitCode = 0; $finalSuccess = $true; $finalReboot = $false
                                    $finalStatus = 'Succeeded'; $finalMessage = 'Appx package removed successfully.'
                                }
                            }
                        } catch {
                            $finalSuccess = $false; $finalStatus = 'Failed'; $finalExitCode = -1
                            $finalMessage = $_.Exception.Message
                            $Hash.LogQueue.Enqueue("[-] Step error: $finalMessage")
                        }

                        # Post-uninstall verification: if registry key disappeared even with non-zero code (except user cancel), treat as removed
                        if (-not $finalSuccess -and $finalStatus -ne 'Cancelled' -and -not [string]::IsNullOrWhiteSpace($regPath)) {
                            if (-not (Test-Path -LiteralPath $regPath -ErrorAction SilentlyContinue)) {
                                $finalSuccess = $true
                                $finalStatus  = 'Succeeded'
                                $finalMessage = "Uninstall registry entry removed (verified after exit code $finalExitCode)."
                                $Hash.LogQueue.Enqueue("[+] Verified: Uninstall registry key is gone.")
                            }
                        }

                        if ($finalSuccess) {
                            $Hash.LogQueue.Enqueue("[+] $targetName -> $finalStatus ($finalMethod)")
                            break
                        }
                        if ($finalStatus -eq 'Cancelled') {
                            $Hash.LogQueue.Enqueue("[!] $targetName -> Cancelled by user; skipping fallbacks.")
                            break
                        }
                        if (($stepIdx + 1) -lt $plan.Count) {
                            $Hash.LogQueue.Enqueue("[!] $($step.Method) failed ($finalMessage). Trying fallback: $($plan[$stepIdx + 1].Description)...")
                        }
                    }

                    $uninstallResults.Add([PSCustomObject]@{
                        App            = $appObj
                        Name           = $targetName
                        Id             = $targetId
                        Manager        = $mgr
                        Status         = $finalStatus
                        Success        = $finalSuccess
                        RebootRequired = $finalReboot
                        ExitCode       = $finalExitCode
                        MethodUsed     = $finalMethod
                        Message        = $finalMessage
                        BackupFile     = $finalBackup
                    })
                }
                $Hash.Result = @($uninstallResults)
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
            'PinSync' {
                $syncResults = [System.Collections.Generic.List[psobject]]::new()
                $hasWinget = [bool](Get-Command winget -ErrorAction SilentlyContinue)
                $hasChoco  = [bool](Get-Command choco -ErrorAction SilentlyContinue)

                foreach ($item in @($Id)) {
                    if ($null -eq $item) { continue }
                    $targetId = [string]$item.Id
                    $mgr      = if ($item.PSObject.Properties['Manager'] -and $item.Manager) { [string]$item.Manager } else { "Winget" }
                    $op       = if ($item.PSObject.Properties['Operation'] -and $item.Operation) { [string]$item.Operation } else { "Add" }
                    $ok       = $false

                    if ($mgr -eq 'Chocolatey') {
                        if ($hasChoco) {
                            $chocoSub = if ($op -eq 'Remove') { 'remove' } else { 'add' }
                            $Hash.LogQueue.Enqueue("`r`n>>> Executing: choco pin $chocoSub --name $targetId")
                            & choco pin $chocoSub --name $targetId 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                            $ok = ($LASTEXITCODE -eq 0)
                        } else {
                            $Hash.LogQueue.Enqueue("[-] Chocolatey not found; skipped native pin $op for $targetId.")
                        }
                    } elseif ($mgr -eq 'Winget') {
                        if ($hasWinget) {
                            if ($op -eq 'Remove') {
                                $Hash.LogQueue.Enqueue("`r`n>>> Executing: winget pin remove --id $targetId --exact")
                                & winget pin remove --id $targetId --exact --disable-interactivity 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                            } else {
                                $Hash.LogQueue.Enqueue("`r`n>>> Executing: winget pin add --id $targetId --exact")
                                & winget pin add --id $targetId --exact --accept-source-agreements --disable-interactivity 2>&1 | ForEach-Object { Write-FilteredLog $_ }
                            }
                            $ok = ($LASTEXITCODE -eq 0)
                        } else {
                            $Hash.LogQueue.Enqueue("[-] Winget not found; skipped native pin $op for $targetId.")
                        }
                    } else {
                        $Hash.LogQueue.Enqueue("[i] Native pin sync is not supported for $mgr package '$targetId' (local hold applied).")
                    }

                    $syncResults.Add([PSCustomObject]@{
                        Id        = $targetId
                        Manager   = $mgr
                        Operation = $op
                        Success   = $ok
                    })
                }
                $Hash.Result = @($syncResults)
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
            'UtilWslStatus' {
                $isOnlineFlag = [bool]$Query
                $wslCmd = Get-Command wsl.exe -ErrorAction SilentlyContinue
                $wslFound = ($null -ne $wslCmd)

                $featStates = Get-WslFeatureStatesFast -IsAdmin ([bool]$IsAdmin)
                $wslFeat = $featStates.WslFeatureState
                $vmpFeat = $featStates.VmpFeatureState

                $statusParsed = [PSCustomObject]@{ DefaultVersion = $null; DefaultDistribution = $null; KernelVersion = $null; RawLines = @() }
                $installedDistros = @()
                $onlineDistros = @()

                if ($wslFound) {
                    $stRes = Invoke-WslCommandWithTimeout -Arguments '--status' -TimeoutMs 4000
                    $wslReadyForCli = (-not $stRes.TimedOut -and $stRes.ExitCode -eq 0)
                    if ($stRes.Output.Count -gt 0) {
                        $statusParsed = ConvertFrom-WslStatusOutput -RawLines $stRes.Output
                    }
                    if ($wslReadyForCli -or $wslFeat -eq 'Enabled') {
                        $lvRes = Invoke-WslCommandWithTimeout -Arguments '--list --verbose' -TimeoutMs 4000
                        if (-not $lvRes.TimedOut -and $lvRes.Output.Count -gt 0) {
                            $installedDistros = @(ConvertFrom-WslListVerbose -RawLines $lvRes.Output)
                        }
                        if ($isOnlineFlag) {
                            $onRes = Invoke-WslCommandWithTimeout -Arguments '--list --online' -TimeoutMs 5000
                            if (-not $onRes.TimedOut -and $onRes.Output.Count -gt 0) {
                                $onlineDistros = @(ConvertFrom-WslListOnline -RawLines $onRes.Output)
                            }
                        }
                    }
                }

                $Hash.Result = [PSCustomObject]@{
                    WslExeFound         = $wslFound
                    WslFeatureState     = $wslFeat
                    VmpFeatureState     = $vmpFeat
                    DefaultVersion      = $statusParsed.DefaultVersion
                    DefaultDistribution = $statusParsed.DefaultDistribution
                    KernelVersion       = $statusParsed.KernelVersion
                    InstalledDistros    = $installedDistros
                    OnlineDistros       = $onlineDistros
                }
            }
            'UtilWslSetup' {
                $isOnlineFlag = [bool]$Query
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                $rebootRequired = $false
                $hasError = $false
                try {
                    $Hash.LogQueue.Enqueue(">>> [1/4] Enabling 'Microsoft-Windows-Subsystem-Linux' feature...")
                    & DISM.exe /Online /Enable-Feature /FeatureName:Microsoft-Windows-Subsystem-Linux /All /NoRestart /English 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc1 = $LASTEXITCODE
                    if (Test-DismRebootRequired -ExitCode $rc1) {
                        $rebootRequired = $true
                        $Hash.LogQueue.Enqueue("    [OK] WSL feature enabled (reboot required).")
                    } elseif ($rc1 -eq 0) {
                        $Hash.LogQueue.Enqueue("    [OK] WSL feature enabled.")
                    } else {
                        $hasError = $true
                        $Hash.LogQueue.Enqueue("    [ERROR] DISM exited with code $rc1 while enabling WSL.")
                    }

                    $Hash.LogQueue.Enqueue("`r`n>>> [2/4] Enabling 'VirtualMachinePlatform' feature...")
                    & DISM.exe /Online /Enable-Feature /FeatureName:VirtualMachinePlatform /All /NoRestart /English 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc2 = $LASTEXITCODE
                    if (Test-DismRebootRequired -ExitCode $rc2) {
                        $rebootRequired = $true
                        $Hash.LogQueue.Enqueue("    [OK] Virtual Machine Platform enabled (reboot required).")
                    } elseif ($rc2 -eq 0) {
                        $Hash.LogQueue.Enqueue("    [OK] Virtual Machine Platform enabled.")
                    } else {
                        $hasError = $true
                        $Hash.LogQueue.Enqueue("    [ERROR] DISM exited with code $rc2 while enabling VirtualMachinePlatform.")
                    }

                    $wslCmd = Get-Command wsl.exe -ErrorAction SilentlyContinue
                    if ($null -ne $wslCmd -and -not $rebootRequired) {
                        if ($isOnlineFlag) {
                            $Hash.LogQueue.Enqueue("`r`n>>> [3/4] Updating WSL kernel and subsystem (wsl --update)...")
                            & wsl.exe --update 2>&1 | ForEach-Object {
                                foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                            }
                            if (Test-DismRebootRequired -ExitCode $LASTEXITCODE) { $rebootRequired = $true }
                        } else {
                            $Hash.LogQueue.Enqueue("`r`n>>> [3/4] Skipping 'wsl --update' (Offline Mode).")
                        }

                        $Hash.LogQueue.Enqueue("`r`n>>> [4/4] Setting WSL default version to 2...")
                        & wsl.exe --set-default-version 2 2>&1 | ForEach-Object {
                            foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                        }
                        if ($LASTEXITCODE -eq 0) {
                            $Hash.LogQueue.Enqueue("    [OK] Default WSL version set to 2.")
                        } else {
                            $Hash.LogQueue.Enqueue("    [WARN] 'wsl --set-default-version 2' returned code $LASTEXITCODE (may require reboot first).")
                        }
                    } elseif ($rebootRequired) {
                        $Hash.LogQueue.Enqueue("`r`n>>> [INFO] A system restart is required to finish enabling WSL2 features.")
                        $Hash.LogQueue.Enqueue("    After rebooting, run 'Update WSL' or install a Linux distribution from this panel.")
                    } else {
                        $Hash.LogQueue.Enqueue("`r`n>>> [WARN] wsl.exe was not found on PATH yet. Reboot to complete feature installation.")
                    }

                    $Hash.Result = [PSCustomObject]@{
                        Success        = (-not $hasError)
                        RebootRequired = $rebootRequired
                    }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'UtilWslUpdate' {
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                try {
                    $Hash.LogQueue.Enqueue(">>> Updating WSL (wsl --update)...")
                    & wsl.exe --update 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc = $LASTEXITCODE
                    $Hash.LogQueue.Enqueue("$(if ($rc -eq 0) { '[+] WSL update completed.' } else { "[-] wsl --update exited with code $rc." })")
                    $Hash.Result = [PSCustomObject]@{ Success = ($rc -eq 0); ExitCode = $rc }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'UtilWslShutdown' {
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                try {
                    $Hash.LogQueue.Enqueue(">>> Shutting down all WSL distributions and VM (wsl --shutdown)...")
                    & wsl.exe --shutdown 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc = $LASTEXITCODE
                    $Hash.LogQueue.Enqueue("$(if ($rc -eq 0) { '[+] WSL shut down successfully.' } else { "[-] wsl --shutdown exited with code $rc." })")
                    $Hash.Result = [PSCustomObject]@{ Success = ($rc -eq 0); ExitCode = $rc }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'UtilWslInstallDistro' {
                $distroName = [string]$Query
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                try {
                    if ([string]::IsNullOrWhiteSpace($distroName) -or $distroName -notmatch '^[a-zA-Z0-9._-]+$') {
                        $Hash.LogQueue.Enqueue("[-] Invalid distribution name: '$distroName'")
                        $Hash.Result = [PSCustomObject]@{ Success = $false; Distro = $distroName; RebootRequired = $false; ExitCode = -1 }
                    } else {
                        $Hash.LogQueue.Enqueue(">>> Installing Linux distribution '$distroName' (wsl --install -d $distroName --no-launch)...")
                        & wsl.exe --install -d $distroName --no-launch 2>&1 | ForEach-Object {
                            foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                        }
                        $rc = $LASTEXITCODE
                        $rebootReq = Test-DismRebootRequired -ExitCode $rc
                        if ($rc -eq 0) {
                            $Hash.LogQueue.Enqueue("[+] Distribution '$distroName' installed. Launch it from Start Menu or run 'wsl -d $distroName' to create your Linux user.")
                        } elseif ($rebootReq) {
                            $Hash.LogQueue.Enqueue("[+] Distribution '$distroName' staged. A system restart is required to complete setup.")
                        } else {
                            $Hash.LogQueue.Enqueue("[-] Installation of '$distroName' exited with code $rc.")
                        }
                        $Hash.Result = [PSCustomObject]@{
                            Success        = ($rc -eq 0 -or $rebootReq)
                            Distro         = $distroName
                            RebootRequired = $rebootReq
                            ExitCode       = $rc
                        }
                    }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'UtilWslUnregisterDistro' {
                $distroName = [string]$Query
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                try {
                    if ([string]::IsNullOrWhiteSpace($distroName)) {
                        $Hash.LogQueue.Enqueue("[-] No distribution specified.")
                        $Hash.Result = [PSCustomObject]@{ Success = $false; Distro = $distroName; ExitCode = -1 }
                    } else {
                        $Hash.LogQueue.Enqueue(">>> Unregistering WSL distribution '$distroName' (wsl --unregister $distroName)...")
                        & wsl.exe --unregister $distroName 2>&1 | ForEach-Object {
                            foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                        }
                        $rc = $LASTEXITCODE
                        $Hash.LogQueue.Enqueue("$(if ($rc -eq 0) { "[+] Distribution '$distroName' unregistered and removed." } else { "[-] Unregister exited with code $rc." })")
                        $Hash.Result = [PSCustomObject]@{ Success = ($rc -eq 0); Distro = $distroName; ExitCode = $rc }
                    }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'UtilWslDisable' {
                $prevUtf8 = $env:WSL_UTF8
                $env:WSL_UTF8 = '1'
                $rebootRequired = $false
                $hasError = $false
                try {
                    if (Get-Command wsl.exe -ErrorAction SilentlyContinue) {
                        $Hash.LogQueue.Enqueue(">>> [1/3] Shutting down running WSL instances...")
                        & wsl.exe --shutdown 2>&1 | Out-Null
                    }

                    $Hash.LogQueue.Enqueue(">>> [2/3] Disabling 'Microsoft-Windows-Subsystem-Linux' feature...")
                    & DISM.exe /Online /Disable-Feature /FeatureName:Microsoft-Windows-Subsystem-Linux /NoRestart /English 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc1 = $LASTEXITCODE
                    if (Test-DismRebootRequired -ExitCode $rc1) {
                        $rebootRequired = $true
                        $Hash.LogQueue.Enqueue("    [OK] WSL feature disabled (reboot required).")
                    } elseif ($rc1 -eq 0) {
                        $Hash.LogQueue.Enqueue("    [OK] WSL feature disabled.")
                    } else {
                        $hasError = $true
                        $Hash.LogQueue.Enqueue("    [ERROR] DISM exited with code $rc1 while disabling WSL.")
                    }

                    $Hash.LogQueue.Enqueue("`r`n>>> [3/3] Disabling 'VirtualMachinePlatform' feature...")
                    & DISM.exe /Online /Disable-Feature /FeatureName:VirtualMachinePlatform /NoRestart /English 2>&1 | ForEach-Object {
                        foreach ($l in (Format-WslText $_)) { if (-not [string]::IsNullOrWhiteSpace($l)) { $Hash.LogQueue.Enqueue($l) } }
                    }
                    $rc2 = $LASTEXITCODE
                    if (Test-DismRebootRequired -ExitCode $rc2) {
                        $rebootRequired = $true
                        $Hash.LogQueue.Enqueue("    [OK] Virtual Machine Platform disabled (reboot required).")
                    } elseif ($rc2 -eq 0) {
                        $Hash.LogQueue.Enqueue("    [OK] Virtual Machine Platform disabled.")
                    } else {
                        $hasError = $true
                        $Hash.LogQueue.Enqueue("    [ERROR] DISM exited with code $rc2 while disabling VirtualMachinePlatform.")
                    }

                    $Hash.Result = [PSCustomObject]@{
                        Success        = (-not $hasError)
                        RebootRequired = $rebootRequired
                    }
                } finally {
                    $env:WSL_UTF8 = $prevUtf8
                }
            }
            'ScanOptimizeStates' {
                $payload = $Query
                $cat = $payload.Catalog
                $targetCat = if ($payload.Category) { [string]$payload.Category } else { 'All' }
                $build = Get-WindowsBuildNumber
                $powerCache = if ($targetCat -in @('All', 'Power')) { Get-ActivePowerSettingsCache } else { $null }
                $taskCache  = if ($targetCat -in @('All', 'GamingPerformance')) { Get-ScheduledTasksStateCache -TaskPaths $cat.TaskPaths } else { $null }
                $itemsToScan = if ($targetCat -eq 'All') { $cat.Settings } elseif ($cat.ByFeature.ContainsKey($targetCat)) { @($cat.ByFeature[$targetCat]) } else { @() }
                $states = @{}
                foreach ($s in $itemsToScan) {
                    if (-not (Test-OptimizeSettingAvailable -Setting $s -Build $build)) { continue }
                    $states[$s.id] = Get-OptimizeSettingState -Setting $s -Build $build -PowerCache $powerCache -TaskCache $taskCache
                }
                $Hash.Result = [PSCustomObject]@{
                    Category   = $targetCat
                    States     = $states
                    PowerCache = $powerCache
                    Build      = $build
                }
            }

            'ApplyOptimizations' {
                if ($CreateRestore) {
                    $Hash.LogQueue.Enqueue(">>> Creating System Restore Point before applying optimizations...")
                    New-BypassRestorePoint -Desc "WinToolsUI Optimizations" | Out-Null
                }

                $payload = $Query
                $pending = $payload.Pending
                $current = $payload.Current
                $isAdminWorker = [bool]$payload.IsAdmin
                $build = Get-WindowsBuildNumber

                $plan = Get-OptimizeDiffPlan -CurrentStates $current -PendingChanges $pending -Build $build -Catalog $payload.Catalog
                if ($plan.Count -eq 0) {
                    $Hash.LogQueue.Enqueue("[i] No modified optimization settings to apply.")
                    $Hash.Result = [PSCustomObject]@{ Applied = 0; Skipped = 0; Failed = 0; NeedsExplorerRestart = $false }
                    break
                }

                $Hash.LogQueue.Enqueue(">>> Applying $($plan.Count) modified Optimize & Customize setting(s)...")
                $appliedCount = 0
                $skippedCount = 0
                $failedCount = 0
                $needsExplorer = $false
                $needsBroadcast = $false

                foreach ($step in $plan) {
                    $Hash.LogQueue.Enqueue("    -> [$($step.Setting.f)] $($step.Setting.n) => '$($step.NewValue)'")
                    $r = Invoke-OptimizeSettingApply -Setting $step.Setting -Matrix $step.Matrix -TargetValue $step.NewValue -IsAdmin $isAdminWorker
                    if ($r.Success) {
                        $appliedCount++
                        if ($r.NeedsExplorerRestart) { $needsExplorer = $true }
                        if ($r.NeedsShellBroadcast)  { $needsBroadcast = $true }
                    } elseif ($r.Skipped) {
                        $skippedCount++
                        $Hash.LogQueue.Enqueue("       [SKIP] $($r.Error)")
                    } else {
                        $failedCount++
                        $Hash.LogQueue.Enqueue("       [FAIL] $($r.Error)")
                    }
                }

                if ($needsBroadcast) {
                    Send-ShellSettingChange
                }

                if ($needsExplorer) {
                    $Hash.LogQueue.Enqueue("    -> Note: One or more changes require restarting Windows Explorer (use the 'Restart Explorer' button) or signing out to take full effect.")
                }

                $summary = "Applied: $appliedCount | Skipped: $skippedCount | Failed: $failedCount"
                if ($failedCount -gt 0) {
                    $Hash.LogQueue.Enqueue("[!] Optimization apply finished with errors ($summary).")
                } else {
                    $Hash.LogQueue.Enqueue("[+] Optimization & Customization settings applied successfully ($summary).")
                }

                $Hash.Result = [PSCustomObject]@{
                    Applied              = $appliedCount
                    Skipped              = $skippedCount
                    Failed               = $failedCount
                    NeedsExplorerRestart = $needsExplorer
                }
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
        $script:runspacePool = New-WorkerRunspacePool -MaxRunspaces 4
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
    if ($Action -in @('Install', 'Uninstall', 'Update', 'UtilSystemScan', 'UtilResetWU', 'UtilRestorePoint', 'UtilLongPath', 'UtilDisableLongPath', 'UtilResetNet', 'UtilSMB', 'UtilDisableSMB', 'UtilFileSharing', 'UtilDisableFileSharing', 'UtilHibernateOn', 'UtilHibernateOff', 'UtilFastStartupOn', 'UtilFastStartupOff', 'UtilDriverUpdate', 'UtilSDIO', 'UtilWingetRepair', 'UtilStoreRepair', 'UtilDiskCleanup', 'UtilIconCache', 'UtilClearLogs', 'ApplyOptimizations', 'UtilExportODBC', 'UtilImportODBC', 'UtilWslSetup', 'UtilWslUpdate', 'UtilWslShutdown', 'UtilWslInstallDistro', 'UtilWslUnregisterDistro', 'UtilWslDisable', 'WinBackup_Run', 'WinBackup_Restore', 'WinBackup_Verify')) {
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

function Show-RunningProcessesDialog {
    param([object[]]$Processes)
    if ($null -eq $Processes -or $Processes.Count -eq 0) { return 'Continue' }

    $procXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Running Applications Detected" Width="700" Height="380" Background="#1E1E1E" Foreground="#D4D4D4" WindowStartupLocation="CenterOwner">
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
        <TextBlock Text="The following processes appear to belong to the app(s) being uninstalled. Closing them first prevents locked files and failed uninstalls:" FontSize="13" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,10"/>
        <DataGrid Name="ProcGrid" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" Background="#2D2D30" Foreground="#D4D4D4" BorderBrush="#3F3F46" HeadersVisibility="Column" RowBackground="#2D2D30" AlternatingRowBackground="#252526" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#3F3F46">
            <DataGrid.Columns>
                <DataGridCheckBoxColumn Header="Close" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="60">
                    <DataGridCheckBoxColumn.ElementStyle>
                        <Style TargetType="CheckBox"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
                    </DataGridCheckBoxColumn.ElementStyle>
                </DataGridCheckBoxColumn>
                <DataGridTextColumn Header="Process" Binding="{Binding ProcessName}" IsReadOnly="True" Width="130"/>
                <DataGridTextColumn Header="PID" Binding="{Binding Id}" IsReadOnly="True" Width="65"/>
                <DataGridTextColumn Header="App" Binding="{Binding AppName}" IsReadOnly="True" Width="150"/>
                <DataGridTextColumn Header="Path" Binding="{Binding Path}" IsReadOnly="True" Width="*"/>
            </DataGrid.Columns>
        </DataGrid>
        <DockPanel Grid.Row="2" Margin="0,15,0,0">
            <Button Name="ProcCancelBtn" Content="Cancel Uninstall" Width="125" Padding="8" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand" DockPanel.Dock="Left"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button Name="ProcSkipBtn" Content="Continue Without Closing" Width="175" Padding="8" Margin="0,0,10,0" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
                <Button Name="ProcCloseBtn" Content="Close Selected &amp; Continue" Width="185" Padding="8" Background="#D97706" Foreground="White" BorderThickness="0" FontWeight="Bold" Cursor="Hand"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@
    $pReader = (New-Object System.Xml.XmlNodeReader ([xml]$procXaml))
    $pWindow = [Windows.Markup.XamlReader]::Load($pReader)
    $pWindow.Owner = $Window

    $ProcGrid      = $pWindow.FindName("ProcGrid")
    $ProcCancelBtn = $pWindow.FindName("ProcCancelBtn")
    $ProcSkipBtn   = $pWindow.FindName("ProcSkipBtn")
    $ProcCloseBtn  = $pWindow.FindName("ProcCloseBtn")

    $obsProcs = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    foreach ($pr in $Processes) { $obsProcs.Add($pr) }
    $ProcGrid.ItemsSource = $obsProcs

    $script:ProcDialogResult = 'Cancel'
    $ProcCancelBtn.Add_Click({ $script:ProcDialogResult = 'Cancel'; $pWindow.Close() })
    $ProcSkipBtn.Add_Click({ $script:ProcDialogResult = 'Continue'; $pWindow.Close() })
    $ProcCloseBtn.Add_Click({
        $toClose = @($obsProcs | Where-Object { $_.Selected })
        foreach ($item in $toClose) {
            try {
                $procObj = Get-Process -Id $item.Id -ErrorAction Stop
                $closedGracefully = $false
                if ($procObj.MainWindowHandle -ne [IntPtr]::Zero) {
                    $null = $procObj.CloseMainWindow()
                    $closedGracefully = $procObj.WaitForExit(2500)
                }
                if (-not $closedGracefully -and -not $procObj.HasExited) {
                    Stop-Process -Id $item.Id -Force -ErrorAction Stop
                    $syncHash.LogQueue.Enqueue("[+] Force-closed process $($item.ProcessName) (PID $($item.Id)).")
                } else {
                    $syncHash.LogQueue.Enqueue("[+] Closed process $($item.ProcessName) (PID $($item.Id)) gracefully.")
                }
            } catch {
                $syncHash.LogQueue.Enqueue("[!] Could not close $($item.ProcessName) (PID $($item.Id)): $($_.Exception.Message)")
            }
        }
        $script:ProcDialogResult = 'Continue'
        $pWindow.Close()
    })

    $script:InModalDialog = $true
    try { $pWindow.ShowDialog() | Out-Null } finally { $script:InModalDialog = $false }
    return $script:ProcDialogResult
}

function Invoke-StartUninstallWorkflow {
    param(
        [object[]]$Targets,
        [ValidateSet('Silent', 'Interactive', 'Force')]
        [string]$Mode = 'Silent',
        [switch]$SkipConfirmation
    )

    $validTargets = @($Targets | Where-Object { $null -ne $_ })
    if ($validTargets.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Please select at least one installed package to uninstall.") | Out-Null
        return $false
    }

    # Deduplicate by Manager + Id while keeping full enriched objects
    $seenKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $uniqueTargets = [System.Collections.Generic.List[psobject]]::new()
    foreach ($t in $validTargets) {
        $k = "$([string]$t.Manager)|$([string]$t.Id)"
        if ($seenKeys.Add($k)) { $uniqueTargets.Add($t) }
    }
    $targetList = @($uniqueTargets)

    $removeProvisioned = ($null -ne $RemoveProvisionedAppxCheck -and $RemoveProvisionedAppxCheck.IsChecked -eq $true)
    $hasStoreApps = @($targetList | Where-Object {
        ($_.Source -eq 'msstore') -or ($_.Manager -eq 'NativeAppx') -or ($_.Id -match '_[a-zA-Z0-9]{13}$') -or ($_.Id -match '^MSIX\\')
    }).Count -gt 0

    if (-not $SkipConfirmation) {
        if ($Mode -eq 'Force') {
            $promptMsg = if ($targetList.Count -eq 1) {
                "FORCE UNINSTALL '$($targetList[0].Name)'?`n`nThis bypasses the app's uninstaller, backs up & removes its Windows Uninstall registry entry, and opens the leftover cleaner. Use this only for broken or orphaned entries."
            } else {
                "FORCE UNINSTALL $($targetList.Count) selected packages?`n`nThis bypasses their uninstallers, backs up & removes their Windows Uninstall registry entries, and opens the leftover cleaner."
            }
            $title = "Confirm Force Uninstall"
        } elseif ($Mode -eq 'Interactive') {
            $promptMsg = if ($targetList.Count -eq 1) {
                "Run the interactive uninstaller for '$($targetList[0].Name)'?"
            } else {
                "Run interactive uninstallers for $($targetList.Count) packages?"
            }
            $title = "Confirm Interactive Uninstall"
        } else {
            $promptMsg = if ($targetList.Count -eq 1) {
                "Are you sure you want to uninstall '$($targetList[0].Name)'?`n`nWinToolsUI will run silently and automatically fall back to native/MSI/interactive uninstallers if needed."
            } else {
                "Are you sure you want to uninstall $($targetList.Count) packages?`n`nWinToolsUI will run silently and automatically fall back to native/MSI/interactive uninstallers if needed."
            }
            $title = "Confirm Uninstall"
        }

        if ($hasStoreApps -and $removeProvisioned -and $isActualAdmin) {
            $promptMsg += "`n`nNote: Provisioned Appx packages will also be removed so Store apps do not return for new users."
        }

        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, $title, [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
        if ($msgResult -ne 'Yes') { return $false }
    }

    # Pre-uninstall check: detect running processes belonging to the target apps
    $runningProcs = @(Find-RunningAppProcesses -Apps $targetList)
    if ($runningProcs.Count -gt 0) {
        $procAction = Show-RunningProcessesDialog -Processes $runningProcs
        if ($procAction -eq 'Cancel') { return $false }
    }

    $statusMsg = if ($targetList.Count -eq 1) {
        if ($Mode -eq 'Force') { "Force-removing $($targetList[0].Name)..." } else { "Uninstalling $($targetList[0].Name)..." }
    } else {
        if ($Mode -eq 'Force') { "Force-removing $($targetList.Count) packages..." } else { "Uninstalling $($targetList.Count) packages... Please wait." }
    }

    $syncHash.TargetApps = $targetList
    $createRestore = ($null -ne $CreateRestorePointUpdateCheck -and $CreateRestorePointUpdateCheck.IsChecked -eq $true)
    $uninstallOpts = @{ Mode = $Mode; RemoveProvisioned = $removeProvisioned }
    Start-WingetJob -Action "Uninstall" -Query $uninstallOpts -Id $targetList -StatusMsg $statusMsg -CreateRestore $createRestore -IsAdmin $isActualAdmin
    return $true
}

function Show-LeftoverCleanupDialog {
    param([object[]]$TargetApps)
    if ($null -eq $TargetApps -or $TargetApps.Count -eq 0) { return }

    $StatusText.Text = "Scanning for leftover files, shortcuts, registry keys, and scheduled tasks..."
    $allLeftovers = [System.Collections.Generic.List[psobject]]::new()
    $seenKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($app in @($TargetApps)) {
        if ($null -eq $app) { continue }
        $mgr     = if ($app.PSObject.Properties['Manager'] -and $app.Manager) { [string]$app.Manager } else { 'Winget' }
        $pub     = if ($app.PSObject.Properties['Publisher']) { [string]$app.Publisher } else { '' }
        $instLoc = if ($app.PSObject.Properties['InstallLocation']) { [string]$app.InstallLocation } else { '' }
        $regKey  = if ($app.PSObject.Properties['RegistryKeyPath']) { [string]$app.RegistryKeyPath } else { '' }
        $found = @(Get-SafeLeftoverPaths -AppId ([string]$app.Id) -AppName ([string]$app.Name) -Manager $mgr -Publisher $pub -InstallLocation $instLoc -RegistryKeyPath $regKey)
        foreach ($l in $found) {
            $k = "$($l.Type)|$($l.Path)|$($l.ValueName)"
            if ($seenKeys.Add($k)) { $allLeftovers.Add($l) }
        }
    }

    if ($allLeftovers.Count -eq 0) {
        [System.Windows.MessageBox]::Show("No leftover files, shortcuts, registry keys, or scheduled tasks were found.", "Leftover Scan Complete", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }

    $leftoverXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Cleanup Leftovers" Width="820" Height="490" Background="#1E1E1E" Foreground="#D4D4D4" WindowStartupLocation="CenterOwner">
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
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <StackPanel Grid.Row="0" Margin="0,0,0,10">
            <TextBlock Text="Potential leftover items were found (unchecked by default for safety). Review carefully before cleaning:" FontSize="13" FontWeight="SemiBold" TextWrapping="Wrap"/>
            <TextBlock Text="Registry keys are automatically exported to .reg backups in %APPDATA%\WinToolsUI\UninstallBackups before deletion." FontSize="11" Foreground="#9CA3AF" Margin="0,3,0,0"/>
        </StackPanel>
        <DataGrid Name="LeftoversGrid" Grid.Row="1" AutoGenerateColumns="False" CanUserAddRows="False" SelectionMode="Single" Background="#2D2D30" Foreground="#D4D4D4" BorderBrush="#3F3F46" HeadersVisibility="Column" RowBackground="#2D2D30" AlternatingRowBackground="#252526" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#3F3F46">
            <DataGrid.Columns>
                <DataGridCheckBoxColumn Header="Remove" Binding="{Binding Selected, UpdateSourceTrigger=PropertyChanged}" Width="62">
                    <DataGridCheckBoxColumn.ElementStyle>
                        <Style TargetType="CheckBox"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
                    </DataGridCheckBoxColumn.ElementStyle>
                </DataGridCheckBoxColumn>
                <DataGridTextColumn Header="Confidence" Binding="{Binding Confidence}" IsReadOnly="True" Width="82"/>
                <DataGridTextColumn Header="Type" Binding="{Binding Type}" IsReadOnly="True" Width="95"/>
                <DataGridTextColumn Header="Size" Binding="{Binding SizeDisplay}" IsReadOnly="True" Width="75"/>
                <DataGridTextColumn Header="Path" Binding="{Binding Path}" IsReadOnly="True" Width="*"/>
                <DataGridTextColumn Header="Value" Binding="{Binding ValueName}" IsReadOnly="True" Width="110"/>
            </DataGrid.Columns>
        </DataGrid>
        <CheckBox Name="UseRecycleBinCheck" Grid.Row="2" Content="Move files &amp; folders to Recycle Bin instead of permanently deleting (recommended)" IsChecked="True" Foreground="#D4D4D4" Margin="0,10,0,0"/>
        <DockPanel Grid.Row="3" Margin="0,12,0,0">
            <StackPanel Orientation="Horizontal" DockPanel.Dock="Left">
                <Button Name="SelectHighConfBtn" Content="Select High Confidence" Width="155" Padding="8" Margin="0,0,8,0" Background="#2563EB" Foreground="White" BorderThickness="0" Cursor="Hand"/>
                <Button Name="SelectAllLeftoversBtn" Content="Select All" Width="85" Padding="8" Margin="0,0,8,0" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
                <Button Name="OpenLeftoverLocBtn" Content="Open Location" Width="105" Padding="8" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
            </StackPanel>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button Name="SkipBtn" Content="Skip" Width="75" Padding="8" Margin="0,0,10,0" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
                <Button Name="DeleteBtn" Content="Clean Selected" Width="130" Padding="8" Background="#DC2626" Foreground="White" BorderThickness="0" FontWeight="Bold" Cursor="Hand"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@
    $lReader = (New-Object System.Xml.XmlNodeReader ([xml]$leftoverXaml))
    $lWindow = [Windows.Markup.XamlReader]::Load($lReader)
    $lWindow.Owner = $Window

    $LeftoversGrid         = $lWindow.FindName("LeftoversGrid")
    $UseRecycleBinCheck    = $lWindow.FindName("UseRecycleBinCheck")
    $SelectHighConfBtn     = $lWindow.FindName("SelectHighConfBtn")
    $SelectAllLeftoversBtn = $lWindow.FindName("SelectAllLeftoversBtn")
    $OpenLeftoverLocBtn    = $lWindow.FindName("OpenLeftoverLocBtn")
    $SkipBtn               = $lWindow.FindName("SkipBtn")
    $DeleteBtn             = $lWindow.FindName("DeleteBtn")

    $obsLeftovers = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    foreach ($l in $allLeftovers) { $obsLeftovers.Add($l) }
    $LeftoversGrid.ItemsSource = $obsLeftovers

    $SelectHighConfBtn.Add_Click({
        foreach ($item in $obsLeftovers) { $item.Selected = ($item.Confidence -eq 'High') }
        $LeftoversGrid.Items.Refresh()
    })
    $SelectAllLeftoversBtn.Add_Click({
        foreach ($item in $obsLeftovers) { $item.Selected = $true }
        $LeftoversGrid.Items.Refresh()
    })
    $OpenLeftoverLocBtn.Add_Click({
        $sel = $LeftoversGrid.SelectedItem
        if ($null -eq $sel) { return }
        if ($sel.Type -eq 'Folder' -and (Test-Path -LiteralPath $sel.Path)) {
            Start-Process explorer.exe -ArgumentList "`"$($sel.Path)`""
        } elseif ($sel.Type -eq 'Shortcut' -and (Test-Path -LiteralPath $sel.Path)) {
            Start-Process explorer.exe -ArgumentList "/select,`"$($sel.Path)`""
        } else {
            Set-Clipboard -Value $sel.Path
            [System.Windows.MessageBox]::Show("Copied path to clipboard:`n$($sel.Path)", "Path Copied", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        }
    })
    $SkipBtn.Add_Click({ $lWindow.Close() })
    $DeleteBtn.Add_Click({
        $selectedItems = @($obsLeftovers | Where-Object { $_.Selected })
        if ($selectedItems.Count -eq 0) {
            $lWindow.Close()
            return
        }
        $useRecycle = ($UseRecycleBinCheck.IsChecked -eq $true)
        $actionDesc = if ($useRecycle) { "clean $($selectedItems.Count) selected leftover item(s) (files to Recycle Bin, registry keys backed up to .reg)?" } else { "PERMANENTLY DELETE $($selectedItems.Count) selected leftover item(s)? Files cannot be recovered from the Recycle Bin." }
        $confirm = [System.Windows.MessageBox]::Show("Proceed to $actionDesc", "Confirm Leftover Cleanup", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
        if ($confirm -ne 'Yes') { return }

        $backupDir = Get-UninstallBackupDir
        $cleaned = 0; $failed = 0
        foreach ($item in $selectedItems) {
            $resClean = Remove-LeftoverItemSafe -Item $item -UseRecycleBin $useRecycle -BackupDir $backupDir
            if ($resClean.Success) {
                $cleaned++
                $syncHash.LogQueue.Enqueue("[+] Cleaned ($($item.Type)): $($item.Path) -> $($resClean.Message)")
            } else {
                $failed++
                $syncHash.LogQueue.Enqueue("[-] Failed to clean ($($item.Type)) $($item.Path): $($resClean.Message)")
            }
        }
        $StatusText.Text = "Leftover cleanup finished: $cleaned cleaned, $failed failed."
        $lWindow.Close()
    })

    $script:InModalDialog = $true
    try { $lWindow.ShowDialog() | Out-Null } finally { $script:InModalDialog = $false }
}

function Show-UninstallSummaryDialog {
    param([object[]]$Results)
    $list = @($Results | Where-Object { $null -ne $_ })
    if ($list.Count -eq 0) { return 'Closed' }

    $succeededApps = @($list | Where-Object { $_.Success } | ForEach-Object { $_.App })
    $failedApps    = @($list | Where-Object { -not $_.Success -and $_.Status -ne 'Cancelled' } | ForEach-Object { $_.App })
    $rebootNeeded  = @($list | Where-Object { $_.RebootRequired }).Count -gt 0

    $summaryXaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Title="Uninstall Summary" Width="780" Height="440" Background="#1E1E1E" Foreground="#D4D4D4" WindowStartupLocation="CenterOwner">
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
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock Name="SummaryHeaderText" Grid.Row="0" FontSize="14" FontWeight="SemiBold" Margin="0,0,0,8"/>
        <Border Name="RebootBanner" Grid.Row="1" Background="#4A3B1F" BorderBrush="#F0B429" BorderThickness="1" CornerRadius="4" Padding="8,6" Margin="0,0,0,10" Visibility="Collapsed">
            <TextBlock Text="One or more apps require a system restart (exit code 3010/1641) to finish removing locked files." Foreground="#FCD34D" FontWeight="SemiBold" TextWrapping="Wrap"/>
        </Border>
        <DataGrid Name="SummaryGrid" Grid.Row="2" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" Background="#2D2D30" Foreground="#D4D4D4" BorderBrush="#3F3F46" HeadersVisibility="Column" RowBackground="#2D2D30" AlternatingRowBackground="#252526" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#3F3F46">
            <DataGrid.Columns>
                <DataGridTextColumn Header="Application" Binding="{Binding Name}" Width="180"/>
                <DataGridTextColumn Header="Status" Binding="{Binding Status}" Width="115"/>
                <DataGridTextColumn Header="Method" Binding="{Binding MethodUsed}" Width="125"/>
                <DataGridTextColumn Header="Exit" Binding="{Binding ExitCode}" Width="55"/>
                <DataGridTextColumn Header="Details" Binding="{Binding Message}" Width="*"/>
            </DataGrid.Columns>
        </DataGrid>
        <DockPanel Grid.Row="3" Margin="0,14,0,0">
            <Button Name="ForceRemoveFailedBtn" Content="Force Remove Failed" Padding="10,8" Background="#DC2626" Foreground="White" BorderThickness="0" FontWeight="Bold" Cursor="Hand" DockPanel.Dock="Left" Visibility="Collapsed"/>
            <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                <Button Name="CleanLeftoversBtn" Content="Scan &amp; Clean Leftovers" Padding="12,8" Margin="0,0,10,0" Background="#2563EB" Foreground="White" BorderThickness="0" FontWeight="Bold" Cursor="Hand"/>
                <Button Name="CloseSummaryBtn" Content="Close" Width="90" Padding="8" Background="#3F3F46" Foreground="White" BorderThickness="0" Cursor="Hand"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@
    $sReader = (New-Object System.Xml.XmlNodeReader ([xml]$summaryXaml))
    $sWindow = [Windows.Markup.XamlReader]::Load($sReader)
    $sWindow.Owner = $Window

    $SummaryHeaderText    = $sWindow.FindName("SummaryHeaderText")
    $RebootBanner         = $sWindow.FindName("RebootBanner")
    $SummaryGrid          = $sWindow.FindName("SummaryGrid")
    $ForceRemoveFailedBtn = $sWindow.FindName("ForceRemoveFailedBtn")
    $CleanLeftoversBtn    = $sWindow.FindName("CleanLeftoversBtn")
    $CloseSummaryBtn      = $sWindow.FindName("CloseSummaryBtn")

    $SummaryHeaderText.Text = "Uninstall Results: $($succeededApps.Count) succeeded, $($failedApps.Count) failed (out of $($list.Count) total)."
    if ($rebootNeeded) { $RebootBanner.Visibility = 'Visible' }

    $obsRes = New-Object System.Collections.ObjectModel.ObservableCollection[object]
    foreach ($r in $list) { $obsRes.Add($r) }
    $SummaryGrid.ItemsSource = $obsRes

    if ($succeededApps.Count -gt 0) {
        $CleanLeftoversBtn.Content = "Scan & Clean Leftovers ($($succeededApps.Count))"
        $CleanLeftoversBtn.IsEnabled = $true
    } else {
        $CleanLeftoversBtn.Content = "No Succeeded Apps to Scan"
        $CleanLeftoversBtn.IsEnabled = $false
    }

    if ($failedApps.Count -gt 0) {
        $ForceRemoveFailedBtn.Content = "Force Remove Failed ($($failedApps.Count))"
        $ForceRemoveFailedBtn.Visibility = 'Visible'
    }

    $script:SummaryNextAction = 'Closed'
    $CleanLeftoversBtn.Add_Click({
        $script:SummaryNextAction = 'CleanLeftovers'
        $sWindow.Close()
    })
    $ForceRemoveFailedBtn.Add_Click({
        $script:SummaryNextAction = 'ForceRemoveFailed'
        $sWindow.Close()
    })
    $CloseSummaryBtn.Add_Click({
        $script:SummaryNextAction = 'Closed'
        $sWindow.Close()
    })

    $script:InModalDialog = $true
    try { $sWindow.ShowDialog() | Out-Null } finally { $script:InModalDialog = $false }

    if ($script:SummaryNextAction -eq 'CleanLeftovers') {
        Show-LeftoverCleanupDialog -TargetApps $succeededApps
        return 'Cleaned'
    }
    if ($script:SummaryNextAction -eq 'ForceRemoveFailed') {
        $started = Invoke-StartUninstallWorkflow -Targets $failedApps -Mode 'Force'
        if ($started) { return 'StartedForceUninstall' }
    }
    return 'Closed'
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
                        $script:HeldAppsConfig = Get-HeldAppsConfig
                        $annotated = Apply-HeldStateToApps -Apps $res -HeldConfig $script:HeldAppsConfig
                        $script:AllInstalledApps = @($annotated | Sort-Object -Property @{Expression={ $_.HasUpdate -and -not $_.IsHeld }; Descending=$true}, @{Expression="HasUpdate"; Descending=$true}, @{Expression="IsHeld"; Descending=$true}, Name)
                        Update-InstalledGridsView

                        $splitAll = Split-InstalledApps -Apps $script:AllInstalledApps
                        $updateCount = @($script:AllInstalledApps | Where-Object { $_.HasUpdate -eq $true }).Count
                        $heldCount   = @($script:AllInstalledApps | Where-Object { $_.IsHeld -eq $true }).Count
                        $heldSuffix  = if ($heldCount -gt 0) { " ($heldCount held)" } else { "" }
                        $StatusText.Text = "Loaded $($splitAll.DesktopApps.Count) Desktop Apps and $($splitAll.WindowsApps.Count) Windows Apps. Found $updateCount available updates$heldSuffix."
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
                    $uninstallResList = @($res | Where-Object { $null -ne $_ -and $_.PSObject.Properties['Status'] })
                    $okCount = @($uninstallResList | Where-Object { $_.Success }).Count
                    $failCount = @($uninstallResList | Where-Object { -not $_.Success }).Count
                    $StatusText.Text = "Uninstallation finished: $okCount succeeded, $failCount failed."

                    $summaryAction = 'Closed'
                    if ($uninstallResList.Count -gt 0) {
                        $summaryAction = Show-UninstallSummaryDialog -Results $uninstallResList
                    }

                    $syncHash.TargetApps = $null
                    if ($summaryAction -ne 'StartedForceUninstall') {
                        Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg "Refreshing installed packages..."
                    }
                }
                'Update' {
                    $StatusText.Text = "Update finished."
                    Start-WingetJob -Action "Installed" -Query "" -Id "" -StatusMsg "Refreshing installed packages..."
                }
                'PinSync' {
                    $okCount = 0
                    $failCount = 0
                    if ($res -ne $null -and $script:AllInstalledApps -ne $null) {
                        $appByKey = @{}
                        foreach ($a in $script:AllInstalledApps) {
                            $k = Get-HeldAppKey -Id ([string]$a.Id) -Manager ([string]$a.Manager)
                            $appByKey[$k] = $a
                        }
                        foreach ($r in @($res)) {
                            if ($null -eq $r) { continue }
                            if ($r.Success) {
                                $okCount++
                                $k = Get-HeldAppKey -Id ([string]$r.Id) -Manager ([string]$r.Manager)
                                if ($appByKey.ContainsKey($k)) {
                                    $appByKey[$k].IsPinnedNative = ($r.Operation -eq 'Add')
                                }
                            } else {
                                $failCount++
                            }
                        }
                        Apply-HeldStateToApps -Apps $script:AllInstalledApps -HeldConfig $script:HeldAppsConfig | Out-Null
                        Update-InstalledGridsView
                    }
                    if ($failCount -gt 0) {
                        $StatusText.Text = "Native pin sync finished ($okCount succeeded, $failCount skipped/failed; see logs)."
                    } else {
                        $StatusText.Text = "Native pin sync finished ($okCount package(s) updated)."
                    }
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
                'UtilWslStatus'    {
                    Update-WslUiState -StatusInfo $res
                    $StatusText.Text = "WSL2 status refreshed."
                }
                'UtilWslSetup'     {
                    Update-PowerToggles
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                    if ($res -and $res.RebootRequired) {
                        $StatusText.Text = "WSL2 features enabled! System restart required."
                        $script:InModalDialog = $true
                        try {
                            $rb = [System.Windows.MessageBox]::Show("WSL2 features have been enabled, and a system restart is required before installing Linux distributions.`n`nWould you like to restart your computer now?", "Restart Required", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Information)
                            if ($rb -eq 'Yes') {
                                Start-Process "shutdown.exe" -ArgumentList "/r /t 5" -WindowStyle Hidden
                            }
                        } finally { $script:InModalDialog = $false }
                    } elseif ($res -and $res.Success) {
                        $StatusText.Text = "WSL2 setup completed successfully."
                    } else {
                        $StatusText.Text = "WSL2 setup finished with errors (see logs)."
                    }
                }
                'UtilWslUpdate'    {
                    $StatusText.Text = if ($res -and $res.Success) { "WSL updated successfully." } else { "WSL update failed (see logs)." }
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                }
                'UtilWslShutdown'  {
                    $StatusText.Text = if ($res -and $res.Success) { "All WSL distributions shut down." } else { "WSL shutdown finished with errors (see logs)." }
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                }
                'UtilWslInstallDistro' {
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                    if ($res -and $res.RebootRequired) {
                        $StatusText.Text = "Distro '$($res.Distro)' staged! System restart required."
                        $script:InModalDialog = $true
                        try {
                            $rb = [System.Windows.MessageBox]::Show("Distribution '$($res.Distro)' was staged, and a system restart is required to finish setup.`n`nWould you like to restart your computer now?", "Restart Required", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Information)
                            if ($rb -eq 'Yes') {
                                Start-Process "shutdown.exe" -ArgumentList "/r /t 5" -WindowStyle Hidden
                            }
                        } finally { $script:InModalDialog = $false }
                    } elseif ($res -and $res.Success) {
                        $StatusText.Text = "Linux distribution '$($res.Distro)' installed."
                        $script:InModalDialog = $true
                        try {
                            [System.Windows.MessageBox]::Show("'$($res.Distro)' has been installed in the background (--no-launch).`n`nLaunch it from the Start Menu or run:`n  wsl -d $($res.Distro)`nin Terminal to create your Linux username and password.", "Distribution Installed", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
                        } finally { $script:InModalDialog = $false }
                    } else {
                        $StatusText.Text = "Failed to install '$($res.Distro)' (see logs)."
                    }
                }
                'UtilWslUnregisterDistro' {
                    $StatusText.Text = if ($res -and $res.Success) { "Distribution '$($res.Distro)' unregistered." } else { "Failed to unregister '$($res.Distro)' (see logs)." }
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                }
                'UtilWslDisable'   {
                    Update-PowerToggles
                    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Refreshing WSL2 status..." -IsAdmin $isActualAdmin
                    if ($res -and $res.RebootRequired) {
                        $StatusText.Text = "WSL2 features disabled! System restart required."
                        $script:InModalDialog = $true
                        try {
                            $rb = [System.Windows.MessageBox]::Show("WSL2 and Virtual Machine Platform features have been disabled. A system restart is required to complete removal.`n`nWould you like to restart your computer now?", "Restart Required", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Information)
                            if ($rb -eq 'Yes') {
                                Start-Process "shutdown.exe" -ArgumentList "/r /t 5" -WindowStyle Hidden
                            }
                        } finally { $script:InModalDialog = $false }
                    } elseif ($res -and $res.Success) {
                        $StatusText.Text = "WSL2 features disabled."
                    } else {
                        $StatusText.Text = "Disabling WSL2 features finished with errors (see logs)."
                    }
                }
                'ScanOptimizeStates' {
                    if ($res -and $res.States) {
                        foreach ($k in $res.States.Keys) {
                            $script:OptimizeCurrentStates[$k] = $res.States[$k]
                        }
                        if ($res.Category -eq 'All') {
                            foreach ($c in $script:OptimizeCatalog.Categories) { $script:OptimizeScannedCategories[$c.Id] = $true }
                        } elseif ($res.Category) {
                            $script:OptimizeScannedCategories[$res.Category] = $true
                        }
                        if ($null -ne $res.PowerCache) { $script:OptimizePowerCache = $res.PowerCache }
                        $script:OptimizeStatesLoaded = $true
                        Render-OptimizeSettingsPanel
                        Update-OptimizeSidebarBadges
                        Update-OptimizeActionBar
                        $StatusText.Text = "Optimize & Customize states scanned ($($res.States.Count) setting(s) in $($res.Category))."
                        [GC]::Collect(1, [System.GCCollectionMode]::Optimized)
                    }
                }
                'ApplyOptimizations' {
                    $script:OptimizePendingChanges.Clear()
                    if ($res -and $res.PSObject.Properties['Applied']) {
                        $msg = "Applied $($res.Applied) setting(s)"
                        if ($res.Skipped -gt 0) { $msg += ", skipped $($res.Skipped)" }
                        if ($res.Failed -gt 0)  { $msg += ", failed $($res.Failed)" }
                        $StatusText.Text = "$msg. Refreshing states..."
                    } else {
                        $StatusText.Text = "Optimization & Customization settings applied. Refreshing states..."
                    }
                    Read-OptimizeStates -Category $script:OptimizeSelectedCat
                }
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

# --- Optimize & Customize Async State Scan & Diff Apply ---
function Read-OptimizeStates {
    param([string]$Category = 'All')
    if ($null -eq $script:OptimizeCatalog) {
        $script:OptimizeCatalog = Get-OptimizeCatalog
    }
    $scanPayload = [PSCustomObject]@{
        Category = $Category
        Catalog  = $script:OptimizeCatalog
    }
    $label = if ($Category -eq 'All') { "all Optimize & Customize settings" } else { "$Category settings" }
    Start-WingetJob -Action "ScanOptimizeStates" -Query $scanPayload -Id "" -StatusMsg "Scanning $label..."
}

$DiscardOptimizeBtn.Add_Click({
    $script:OptimizePendingChanges.Clear()
    Update-OptimizeSidebarBadges
    Update-OptimizeActionBar
    Render-OptimizeSettingsPanel
    $StatusText.Text = "Discarded all pending Optimize & Customize changes."
})

$RefreshOptimizeBtn.Add_Click({
    if (-not $script:OptimizeTabInitialized) { Initialize-OptimizeTab; return }
    $catToScan = if (-not [string]::IsNullOrWhiteSpace($OptimizeSearchBox.Text)) { 'All' } else { $script:OptimizeSelectedCat }
    Read-OptimizeStates -Category $catToScan
})

$ApplyOptimizeBtn.Add_Click({
    if ($script:OptimizePendingChanges.Count -eq 0) {
        $StatusText.Text = "No pending Optimize & Customize changes to apply."
        return
    }
    if ($null -eq $script:OptimizeCatalog) { $script:OptimizeCatalog = Get-OptimizeCatalog }
    $pendingCopy = @{}
    foreach ($k in $script:OptimizePendingChanges.Keys) { $pendingCopy[$k] = $script:OptimizePendingChanges[$k] }
    $currentCopy = @{}
    foreach ($k in $script:OptimizeCurrentStates.Keys) { $currentCopy[$k] = $script:OptimizeCurrentStates[$k] }
    $payload = [PSCustomObject]@{
        Pending = $pendingCopy
        Current = $currentCopy
        IsAdmin = [bool]$isActualAdmin
        Catalog = $script:OptimizeCatalog
    }
    $createRestore = ($isActualAdmin -and $CreateRestorePointOptimizeCheck.IsChecked -eq $true)
    Start-WingetJob -Action "ApplyOptimizations" -Query $payload -Id "" -StatusMsg "Applying $($pendingCopy.Count) Optimize & Customize change(s)..." -CreateRestore $createRestore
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

function Update-InstalledGridsView {
    if ($null -eq $script:AllInstalledApps) { return }
    $filterText = if ($SearchInstalledBox) { $SearchInstalledBox.Text } else { "" }
    $filterMode = "All"
    if ($InstalledFilterCombo -and $InstalledFilterCombo.SelectedItem -and $InstalledFilterCombo.SelectedItem.Tag) {
        $filterMode = [string]$InstalledFilterCombo.SelectedItem.Tag
    }
    $filtered = Get-FilteredInstalledApps -Apps $script:AllInstalledApps -SearchText $filterText -FilterMode $filterMode
    $split = Split-InstalledApps -Apps $filtered
    $InstalledGrid.ItemsSource = $split.DesktopApps
    $WindowsAppsGrid.ItemsSource = $split.WindowsApps
    $InstalledGrid.Items.Refresh()
    $WindowsAppsGrid.Items.Refresh()
}

function Invoke-ToggleHoldApps {
    param([object[]]$Targets)
    $validTargets = @($Targets | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.Id) })
    if ($validTargets.Count -eq 0) {
        [System.Windows.MessageBox]::Show("Please select at least one installed package to hold or unhold.")
        return
    }

    if ($null -eq $script:HeldAppsConfig) { $script:HeldAppsConfig = Get-HeldAppsConfig }
    $allCurrentlyHeld = $true
    foreach ($t in $validTargets) {
        if (-not ($t.PSObject.Properties['IsHeld'] -and [bool]$t.IsHeld)) {
            $allCurrentlyHeld = $false
            break
        }
    }

    $syncNative = ($SyncNativePinCheck -and $SyncNativePinCheck.IsChecked -eq $true)
    $existingByKey = [ordered]@{}
    foreach ($entry in @($script:HeldAppsConfig.HeldApps)) {
        if ($null -eq $entry -or [string]::IsNullOrWhiteSpace([string]$entry.Id)) { continue }
        $existingByKey[(Get-HeldAppKey -Id $entry.Id -Manager $entry.Manager)] = $entry
    }

    $pinOps = [System.Collections.Generic.List[psobject]]::new()
    $changedCount = 0

    if ($allCurrentlyHeld) {
        # Unhold all selected targets
        foreach ($t in $validTargets) {
            $mgr = if ($t.PSObject.Properties['Manager'] -and $t.Manager) { [string]$t.Manager } else { "Winget" }
            $key = Get-HeldAppKey -Id ([string]$t.Id) -Manager $mgr
            if ($existingByKey.Contains($key)) {
                $existingByKey.Remove($key)
            }
            $wasPinnedNative = ($t.PSObject.Properties['IsPinnedNative'] -and [bool]$t.IsPinnedNative)
            if (($wasPinnedNative -or $syncNative) -and $mgr -in @('Winget', 'Chocolatey')) {
                $pinOps.Add([PSCustomObject]@{ Id = [string]$t.Id; Manager = $mgr; Name = [string]$t.Name; Operation = 'Remove' })
            }
            $changedCount++
        }
        $actionVerb = "Unheld"
    } else {
        # Hold all non-held (or locally unheld) targets
        foreach ($t in $validTargets) {
            $mgr = if ($t.PSObject.Properties['Manager'] -and $t.Manager) { [string]$t.Manager } else { "Winget" }
            $key = Get-HeldAppKey -Id ([string]$t.Id) -Manager $mgr
            if (-not $existingByKey.Contains($key)) {
                $existingByKey[$key] = [PSCustomObject]@{
                    Id      = [string]$t.Id
                    Manager = $mgr
                    Name    = [string]$t.Name
                    HeldAt  = [DateTime]::UtcNow.ToString("o")
                }
            }
            $alreadyPinnedNative = ($t.PSObject.Properties['IsPinnedNative'] -and [bool]$t.IsPinnedNative)
            if ($syncNative -and -not $alreadyPinnedNative -and $mgr -in @('Winget', 'Chocolatey')) {
                $pinOps.Add([PSCustomObject]@{ Id = [string]$t.Id; Manager = $mgr; Name = [string]$t.Name; Operation = 'Add' })
            }
            $changedCount++
        }
        $actionVerb = "Held"
    }

    $script:HeldAppsConfig.HeldApps = @($existingByKey.Values)
    $script:HeldAppsConfig.SyncNativePin = $syncNative
    try {
        Save-HeldAppsConfig -Config $script:HeldAppsConfig | Out-Null
    } catch {
        [System.Windows.MessageBox]::Show("Failed to save held apps list: $($_.Exception.Message)", "Save Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error)
        return
    }

    if ($null -ne $script:AllInstalledApps) {
        Apply-HeldStateToApps -Apps $script:AllInstalledApps -HeldConfig $script:HeldAppsConfig | Out-Null
        Update-InstalledGridsView
    }

    $StatusText.Text = "$actionVerb $changedCount package(s)."

    if ($pinOps.Count -gt 0) {
        $pinVerb = if ($allCurrentlyHeld) { "Removing native pin(s)" } else { "Adding native pin(s)" }
        Start-WingetJob -Action "PinSync" -Query "" -Id @($pinOps) -StatusMsg "$pinVerb for $($pinOps.Count) package(s)..."
    }
}

$SearchInstalledBox.Add_TextChanged({
    Update-InstalledGridsView
})

$InstalledFilterCombo.Add_SelectionChanged({
    Update-InstalledGridsView
})

$SyncNativePinCheck.Add_Click({
    if ($null -eq $script:HeldAppsConfig) { $script:HeldAppsConfig = Get-HeldAppsConfig }
    $script:HeldAppsConfig.SyncNativePin = ($SyncNativePinCheck.IsChecked -eq $true)
    try { Save-HeldAppsConfig -Config $script:HeldAppsConfig | Out-Null } catch {}
})

$HoldToggleBtn.Add_Click({
    $finalSelection = @(Get-SelectedInstalledApps)
    Invoke-ToggleHoldApps -Targets $finalSelection
})

$UninstallBtn.Add_Click({
    $finalSelection = @(Get-SelectedInstalledApps)
    Invoke-StartUninstallWorkflow -Targets $finalSelection -Mode 'Silent' | Out-Null
})

$UpdateBtn.Add_Click({
    $finalSelection = @(Get-SelectedInstalledApps)

    if ($finalSelection.Count -gt 0) {
        $resolved = Resolve-UpdateTargets -Candidates $finalSelection
        if ($resolved.Updatable.Count -eq 0) {
            [System.Windows.MessageBox]::Show("All $($resolved.SkippedHeld.Count) selected package(s) are currently on hold.`n`nUnhold them first if you want to update them.", "Updates Held", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning)
            return
        }

        $targets = @($resolved.Updatable | Select-Object Id, Manager, Name)
        if ($targets.Count -eq 1) {
            $msg = "Updating $($targets[0].Name)..."
            $promptMsg = "Are you sure you want to update $($targets[0].Name)?"
        } else {
            $msg = "Updating $($targets.Count) packages... Please wait."
            $promptMsg = "Are you sure you want to update $($targets.Count) packages?"
        }
        if ($resolved.SkippedHeld.Count -gt 0) {
            $promptMsg += "`n`nNote: $($resolved.SkippedHeld.Count) held app(s) in your selection will be skipped."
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
    # Filter the overall items source for packages that have an available update and are not held
    $resolved = Resolve-UpdateTargets -Candidates $script:AllInstalledApps -RequireHasUpdate
    $targets = @($resolved.Updatable | Select-Object Id, Manager, Name)

    if ($targets.Count -gt 0) {
        $msg = if ($targets.Count -eq 1) { "Updating 1 package..." } else { "Updating all $($targets.Count) available updates... Please wait." }
        $promptMsg = if ($targets.Count -eq 1) { "Are you sure you want to update 1 package?" } else { "Are you sure you want to update all $($targets.Count) available packages?" }
        if ($resolved.SkippedHeld.Count -gt 0) {
            $promptMsg += "`n`n($($resolved.SkippedHeld.Count) held app(s) will be skipped.)"
        }

        $msgResult = [System.Windows.MessageBox]::Show($promptMsg, "Confirm Update All", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)

        if ($msgResult -eq 'Yes') {
            $createRestore = $CreateRestorePointUpdateCheck.IsChecked -eq $true
            Start-WingetJob -Action "Update" -Query "" -Id $targets -StatusMsg $msg -CreateRestore $createRestore
        }
    } elseif ($resolved.SkippedHeld.Count -gt 0) {
        [System.Windows.MessageBox]::Show("No updatable packages found. $($resolved.SkippedHeld.Count) available update(s) are currently on hold.", "Updates Held", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information)
    } else {
        [System.Windows.MessageBox]::Show("No available updates found.")
    }
})

# --- Context Menu Event Handlers ---
$holdContextAction = {
    param($GridControl)
    $items = @()
    if ($GridControl.SelectedItems -and $GridControl.SelectedItems.Count -gt 0) {
        $items = @($GridControl.SelectedItems)
    } elseif ($null -ne $GridControl.SelectedItem) {
        $items = @($GridControl.SelectedItem)
    }
    if ($items.Count -gt 0) {
        Invoke-ToggleHoldApps -Targets $items
    }
}
$InstalledMenuHoldToggle.Add_Click({ &$holdContextAction $InstalledGrid })
$WindowsAppsMenuHoldToggle.Add_Click({ &$holdContextAction $WindowsAppsGrid })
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
    param($GridControl, [string]$Mode = 'Silent')
    $items = @()
    if ($GridControl.SelectedItems -and $GridControl.SelectedItems.Count -gt 0) {
        $items = @($GridControl.SelectedItems)
    } elseif ($null -ne $GridControl.SelectedItem) {
        $items = @($GridControl.SelectedItem)
    }
    if ($items.Count -gt 0) {
        Invoke-StartUninstallWorkflow -Targets $items -Mode $Mode | Out-Null
    }
}
$InstalledMenuUninstall.Add_Click({ &$uninstallContextAction $InstalledGrid 'Silent' })
$InstalledMenuUninstallInteractive.Add_Click({ &$uninstallContextAction $InstalledGrid 'Interactive' })
$InstalledMenuForceUninstall.Add_Click({ &$uninstallContextAction $InstalledGrid 'Force' })
$WindowsAppsMenuUninstall.Add_Click({ &$uninstallContextAction $WindowsAppsGrid 'Silent' })
$WindowsAppsMenuUninstallInteractive.Add_Click({ &$uninstallContextAction $WindowsAppsGrid 'Interactive' })
$WindowsAppsMenuForceUninstall.Add_Click({ &$uninstallContextAction $WindowsAppsGrid 'Force' })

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

# --- WSL2 Utility Event Handlers ---
$UtilWslRefreshBtn.Add_Click({
    $WslStatusBadge.Text = "Checking WSL2 status..."
    $WslStatusBadge.Foreground = "#CCCCCC"
    Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Checking WSL2 status..." -IsAdmin $isActualAdmin
})

$UtilWslSetupBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will enable 'Microsoft-Windows-Subsystem-Linux' and 'VirtualMachinePlatform' via DISM, update the WSL kernel (if online), and set WSL 2 as the default version.`n`nA system restart may be required if these features are being enabled for the first time. Continue?", "Setup WSL2", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslSetup" -Query $script:IsOnline -Id "" -StatusMsg "Setting up WSL2... Please wait." -IsAdmin $isActualAdmin
    }
})

$UtilWslUpdateBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will run 'wsl --update' to download and install the latest WSL2 kernel and subsystem updates.`n`nContinue?", "Update WSL", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslUpdate" -Query "" -Id "" -StatusMsg "Updating WSL..." -IsAdmin $isActualAdmin
    }
})

$UtilWslShutdownBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("This will immediately terminate all running WSL distributions and the WSL2 lightweight virtual machine ('wsl --shutdown').`n`nUnsaved work inside Linux terminals will be lost. Continue?", "Shutdown WSL", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslShutdown" -Query "" -Id "" -StatusMsg "Shutting down WSL..." -IsAdmin $isActualAdmin
    }
})

$UtilWslInstallDistroBtn.Add_Click({
    $sel = $UtilWslDistroCombo.SelectedItem
    if ($null -eq $sel -or [string]::IsNullOrWhiteSpace([string]$sel.Name)) {
        [System.Windows.MessageBox]::Show("Please select a Linux distribution to install.", "No Distribution Selected", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    $distro = [string]$sel.Name
    $msgResult = [System.Windows.MessageBox]::Show("Install '$($sel.Display)' in the background (--no-launch)?`n`nOnce installed, launch it from the Start Menu or terminal ('wsl -d $distro') to set up your Linux username and password.", "Install Linux Distribution", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Question)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslInstallDistro" -Query $distro -Id "" -StatusMsg "Installing WSL distribution '$distro'... Please wait." -IsAdmin $isActualAdmin
    }
})

$UtilWslUnregisterBtn.Add_Click({
    $sel = $UtilWslInstalledCombo.SelectedItem
    if ($null -eq $sel -or [string]::IsNullOrWhiteSpace([string]$sel.Name)) {
        [System.Windows.MessageBox]::Show("No installed Linux distribution is selected.", "No Distribution Selected", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
        return
    }
    $distro = [string]$sel.Name
    $msgResult = [System.Windows.MessageBox]::Show("WARNING: This will permanently unregister '$distro' ('wsl --unregister $distro').`n`nALL Linux files, home directories, packages, and data stored inside '$distro' will be PERMANENTLY DELETED and cannot be recovered.`n`nAre you sure you want to continue?", "Unregister Distribution (Destructive)", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslUnregisterDistro" -Query $distro -Id "" -StatusMsg "Unregistering WSL distribution '$distro'..." -IsAdmin $isActualAdmin
    }
})

$UtilWslDisableBtn.Add_Click({
    $msgResult = [System.Windows.MessageBox]::Show("WARNING: This will shut down WSL and disable both 'Microsoft-Windows-Subsystem-Linux' and 'VirtualMachinePlatform' Windows optional features via DISM.`n`nNote: Other tools that rely on Virtual Machine Platform (such as Docker Desktop WSL2 backend or Windows Subsystem for Android) will stop working until re-enabled. Existing distro files remain unregistered/inaccessible until WSL is re-enabled.`n`nA system restart will be required. Continue?", "Disable WSL2 Features", [System.Windows.MessageBoxButton]::YesNo, [System.Windows.MessageBoxImage]::Warning)
    if ($msgResult -eq 'Yes') {
        Start-WingetJob -Action "UtilWslDisable" -Query "" -Id "" -StatusMsg "Disabling WSL2 features... Please wait." -IsAdmin $isActualAdmin
    }
})

function Show-WslConfigDialog {
    $cfgPath = Get-WslConfigPath
    $hw = Get-WslHostHardwareInfo
    $state = [PSCustomObject]@{
        Config      = Read-WslConfigFile -Path $cfgPath
        Saved       = $false
        RestartWsl  = $false
        BackupPath  = $null
        SyncingUi   = $false
    }

    [xml]$dlgXml = Get-WslConfigDialogXaml
    $dlgReader = New-Object System.Xml.XmlNodeReader $dlgXml
    $dlg = [Windows.Markup.XamlReader]::Load($dlgReader)
    $dlg.Owner = $Window

    $pathText      = $dlg.FindName('WslCfgPathText')
    $hostText      = $dlg.FindName('WslCfgHostText')
    $btnLight      = $dlg.FindName('WslCfgPresetLightBtn')
    $btnBalanced   = $dlg.FindName('WslCfgPresetBalancedBtn')
    $btnHeavy      = $dlg.FindName('WslCfgPresetHeavyBtn')
    $btnDefaults   = $dlg.FindName('WslCfgPresetDefaultsBtn')
    $memBox        = $dlg.FindName('WslCfgMemoryBox')
    $procBox       = $dlg.FindName('WslCfgProcessorsBox')
    $swapBox       = $dlg.FindName('WslCfgSwapBox')
    $localhostCmb  = $dlg.FindName('WslCfgLocalhostCombo')
    $nestedCmb     = $dlg.FindName('WslCfgNestedVirtCombo')
    $guiCmb        = $dlg.FindName('WslCfgGuiAppsCombo')
    $netModeCmb    = $dlg.FindName('WslCfgNetModeCombo')
    $dnsCmb        = $dlg.FindName('WslCfgDnsTunnelCombo')
    $fwCmb         = $dlg.FindName('WslCfgFirewallCombo')
    $proxyCmb      = $dlg.FindName('WslCfgAutoProxyCombo')
    $reclaimCmb    = $dlg.FindName('WslCfgReclaimCombo')
    $sparseCmb     = $dlg.FindName('WslCfgSparseVhdCombo')
    $loopbackCmb   = $dlg.FindName('WslCfgHostLoopbackCombo')
    $previewBox    = $dlg.FindName('WslCfgPreviewBox')
    $valText       = $dlg.FindName('WslCfgValidationText')
    $btnCancel     = $dlg.FindName('WslCfgCancelBtn')
    $btnSave       = $dlg.FindName('WslCfgSaveBtn')
    $btnSaveRest   = $dlg.FindName('WslCfgSaveRestartBtn')

    $pathText.Text = "File: $cfgPath$(if (-not $state.Config.Exists) { ' (new file)' })"
    $hostText.Text = "Host: $($hw.TotalRamGB) GB RAM  |  $($hw.LogicalCpus) Logical CPUs"

    $setComboByTag = {
        param($Combo, [string]$TagValue)
        $target = if ($null -ne $TagValue) { $TagValue.Trim().ToLowerInvariant() } else { '' }
        for ($i = 0; $i -lt $Combo.Items.Count; $i++) {
            $itemTag = [string]$Combo.Items[$i].Tag
            if ($itemTag.ToLowerInvariant() -eq $target) {
                $Combo.SelectedIndex = $i
                return
            }
        }
        $Combo.SelectedIndex = 0
    }

    $getComboTag = {
        param($Combo)
        if ($null -eq $Combo.SelectedItem) { return '' }
        return [string]$Combo.SelectedItem.Tag
    }

    $readFormToConfig = {
        $c = $state.Config
        $c.Memory               = $memBox.Text.Trim()
        $c.Processors           = $procBox.Text.Trim()
        $c.Swap                 = $swapBox.Text.Trim()
        $c.LocalhostForwarding  = & $getComboTag $localhostCmb
        $c.NestedVirtualization = & $getComboTag $nestedCmb
        $c.GuiApplications      = & $getComboTag $guiCmb
        $c.NetworkingMode       = & $getComboTag $netModeCmb
        $c.DnsTunneling         = & $getComboTag $dnsCmb
        $c.Firewall             = & $getComboTag $fwCmb
        $c.AutoProxy            = & $getComboTag $proxyCmb
        $c.AutoMemoryReclaim    = & $getComboTag $reclaimCmb
        $c.SparseVhd            = & $getComboTag $sparseCmb
        $c.HostAddressLoopback  = & $getComboTag $loopbackCmb
        return $c
    }

    $refreshPreview = {
        if ($state.SyncingUi) { return }
        $c = & $readFormToConfig
        $v = Test-WslConfigValues -Config $c
        if ($v.IsValid) {
            $valText.Visibility = 'Collapsed'
            $valText.Text = ''
        } else {
            $valText.Text = $v.Errors -join "`n"
            $valText.Visibility = 'Visible'
        }
        $ini = ConvertTo-WslConfigIni -Config $c
        $previewBox.Text = if ([string]::IsNullOrWhiteSpace($ini)) { "# (Empty - WSL2 will use all built-in Windows defaults)" } else { $ini }
    }

    $loadConfigToForm = {
        param($Cfg)
        $state.SyncingUi = $true
        try {
            $state.Config = $Cfg
            $memBox.Text  = [string]$Cfg.Memory
            $procBox.Text = [string]$Cfg.Processors
            $swapBox.Text = [string]$Cfg.Swap
            & $setComboByTag $localhostCmb $Cfg.LocalhostForwarding
            & $setComboByTag $nestedCmb    $Cfg.NestedVirtualization
            & $setComboByTag $guiCmb       $Cfg.GuiApplications
            & $setComboByTag $netModeCmb   $Cfg.NetworkingMode
            & $setComboByTag $dnsCmb       $Cfg.DnsTunneling
            & $setComboByTag $fwCmb        $Cfg.Firewall
            & $setComboByTag $proxyCmb     $Cfg.AutoProxy
            & $setComboByTag $reclaimCmb   $Cfg.AutoMemoryReclaim
            & $setComboByTag $sparseCmb    $Cfg.SparseVhd
            & $setComboByTag $loopbackCmb  $Cfg.HostAddressLoopback
        } finally {
            $state.SyncingUi = $false
        }
        & $refreshPreview
    }

    foreach ($tb in @($memBox, $procBox, $swapBox)) { $tb.Add_TextChanged($refreshPreview) }
    foreach ($cb in @($localhostCmb, $nestedCmb, $guiCmb, $netModeCmb, $dnsCmb, $fwCmb, $proxyCmb, $reclaimCmb, $sparseCmb, $loopbackCmb)) {
        $cb.Add_SelectionChanged($refreshPreview)
    }

    $btnLight.Add_Click({
        $p = Get-WslConfigPreset -Preset 'Light' -TotalRamGB $hw.TotalRamGB -LogicalCpus $hw.LogicalCpus -BaseConfig $state.Config
        & $loadConfigToForm $p
    })
    $btnBalanced.Add_Click({
        $p = Get-WslConfigPreset -Preset 'Balanced' -TotalRamGB $hw.TotalRamGB -LogicalCpus $hw.LogicalCpus -BaseConfig $state.Config
        & $loadConfigToForm $p
    })
    $btnHeavy.Add_Click({
        $p = Get-WslConfigPreset -Preset 'Heavy' -TotalRamGB $hw.TotalRamGB -LogicalCpus $hw.LogicalCpus -BaseConfig $state.Config
        & $loadConfigToForm $p
    })
    $btnDefaults.Add_Click({
        $p = Get-WslConfigPreset -Preset 'Defaults' -TotalRamGB $hw.TotalRamGB -LogicalCpus $hw.LogicalCpus -BaseConfig $state.Config
        & $loadConfigToForm $p
    })

    $doSave = {
        param([bool]$ShouldRestart)
        $c = & $readFormToConfig
        $v = Test-WslConfigValues -Config $c
        if (-not $v.IsValid) {
            $valText.Text = $v.Errors -join "`n"
            $valText.Visibility = 'Visible'
            return
        }
        try {
            $res = Save-WslConfigFile -Config $c -Path $cfgPath -CreateBackup
            $state.Saved = $true
            $state.RestartWsl = $ShouldRestart
            $state.BackupPath = $res.BackupPath
            $dlg.DialogResult = $true
            $dlg.Close()
        } catch {
            [System.Windows.MessageBox]::Show("Failed to save .wslconfig:`n`n$($_.Exception.Message)", "Save Error", [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
        }
    }

    $btnCancel.Add_Click({ $dlg.DialogResult = $false; $dlg.Close() })
    $btnSave.Add_Click({ & $doSave $false })
    $btnSaveRest.Add_Click({ & $doSave $true })

    & $loadConfigToForm $state.Config

    $script:InModalDialog = $true
    try {
        $dlg.ShowDialog() | Out-Null
    } finally {
        $script:InModalDialog = $false
    }

    if ($state.Saved) {
        $bakNote = if ($state.BackupPath) { " (backup saved to .wslconfig.bak)" } else { "" }
        if ($state.RestartWsl) {
            $StatusText.Text = "Saved .wslconfig$bakNote. Restarting WSL..."
            Start-WingetJob -Action "UtilWslShutdown" -Query "" -Id "" -StatusMsg "Restarting WSL (wsl --shutdown) to apply .wslconfig..." -IsAdmin $isActualAdmin
        } else {
            $StatusText.Text = "Saved .wslconfig$bakNote. Run 'Shutdown WSL' to apply changes."
        }
    }
}

$UtilWslConfigBtn.Add_Click({
    Show-WslConfigDialog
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

        $UtilWslUpdateBtn.Content = "Update WSL"
        $UtilWslUpdateBtn.IsEnabled = $true -and $isActualAdmin

        $UtilWslInstallDistroBtn.Content = "Install Distro"
        $UtilWslInstallDistroBtn.IsEnabled = $true -and $isActualAdmin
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

        $UtilWslUpdateBtn.Content = "Update WSL (Offline)"
        $UtilWslUpdateBtn.IsEnabled = $false

        $UtilWslInstallDistroBtn.Content = "Install Distro (Offline)"
        $UtilWslInstallDistroBtn.IsEnabled = $false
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

# --- Lazy Tab Initialization (keeps startup fast and low-RAM) ---
$MainTabs.Add_SelectionChanged({
    param($sender, $e)
    if ($e.OriginalSource -ne $MainTabs) { return }
    $sel = $MainTabs.SelectedItem
    if ($null -eq $sel) { return }
    $hdr = [string]$sel.Header
    if ($hdr -eq 'Optimize' -and -not $script:OptimizeTabInitialized) {
        Initialize-OptimizeTab
    } elseif ($hdr -eq 'Utilities' -and -not $script:UtilitiesTabInitialized) {
        $script:UtilitiesTabInitialized = $true
        Update-PowerToggles
        $WslStatusBadge.Text = "Checking WSL2 status..."
        $WslStatusBadge.Foreground = "#CCCCCC"
        Start-WingetJob -Action "UtilWslStatus" -Query $script:IsOnline -Id "" -StatusMsg "Checking WSL2 status..." -IsAdmin $isActualAdmin
    } elseif ($sel.Name -eq 'BackupRestoreTab' -and -not $script:BackupTabInitialized) {
        $script:BackupTabInitialized = $true
        Populate-BackupItemsUi
    }
})

# --- Auto-Load Installed Apps on Startup (Non-Blocking) ---
$Window.Add_Loaded({
    $timer.Start()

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