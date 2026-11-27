#Requires -Version 5.1
# Non-destructive automated verification suite for WinToolsUI.ps1
# Run via: powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\WinToolsUI.Tests.ps1

$ErrorActionPreference = 'Stop'
$scriptPath = Join-Path $PSScriptRoot "WinToolsUI.ps1"

# Load pure helper functions & Optimize registry table without launching WPF or elevating
. $scriptPath -LoadFunctionsOnly

$script:Passed = 0
$script:Failed = 0
$script:Failures = New-Object 'System.Collections.Generic.List[string]'

function Test-Case {
    param([string]$Group, [string]$Name, [scriptblock]$Body)
    try {
        & $Body
        $script:Passed++
        Write-Output "[PASS] $Group :: $Name"
    } catch {
        $script:Failed++
        $msg = "[FAIL] $Group :: $Name -> $($_.Exception.Message)"
        $script:Failures.Add($msg)
        Write-Output $msg
    }
}

function Assert-Equal {
    param($Actual, $Expected, [string]$Message = "")
    if ($Actual -ne $Expected) {
        throw "Expected '$Expected' but got '$Actual'. $Message"
    }
}

function Assert-True {
    param([bool]$Condition, [string]$Message = "Condition was false")
    if (-not $Condition) { throw $Message }
}

# --- 1. Static Integrity ---
Test-Case "Static" "Parses with zero PowerShell AST syntax errors" {
    $tokens = $null; $errors = $null
    [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errors) | Out-Null
    Assert-Equal $errors.Count 0 ($errors -join "; ")
}

Test-Case "Static" "Has valid #Requires -Version 5.1 directive" {
    $firstLine = (Get-Content -LiteralPath $scriptPath -TotalCount 1).Trim()
    Assert-Equal $firstLine "#Requires -Version 5.1"
}

Test-Case "Static" "Main WPF XAML is valid XML and every FindName maps to a XAML Name" {
    $content = Get-Content -LiteralPath $scriptPath -Raw
    $xamlMatch = [regex]::Match($content, '(?s)\[xml\]\$xaml\s*=\s*@"\r?\n(.*?)\r?\n"@')
    Assert-True $xamlMatch.Success "Could not locate XAML block"

    $xamlText = $xamlMatch.Groups[1].Value
    [xml]$xamlText | Out-Null

    $xamlNames = @([regex]::Matches($xamlText, 'Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
    $findNames = @([regex]::Matches($content, '\$Window\.FindName\("([^"]+)"\)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)

    $missing = @($findNames | Where-Object { $_ -notin $xamlNames })
    Assert-Equal ($missing -join ", ") "" "Unmatched FindName references"
}

Test-Case "Static" "Does not reference dead AddTemplatesToQueueBtn handler" {
    $content = Get-Content -LiteralPath $scriptPath -Raw
    Assert-Equal ($content -match '\$AddTemplatesToQueueBtn') $false
}

Test-Case "Static" "Binds InstalledTabs so Select All / Deselect works on Store Apps tab" {
    $content = Get-Content -LiteralPath $scriptPath -Raw
    Assert-True ($content -match '\$InstalledTabs\s*=\s*\$Window\.FindName\("InstalledTabs"\)')
}

# --- 2. Optimize Registry Table Integrity ---
$optMap = Get-OptimizeRegistryMap
$scriptContent = Get-Content -LiteralPath $scriptPath -Raw
$xamlBlock = [regex]::Match($scriptContent, '(?s)\[xml\]\$xaml\s*=\s*@"\r?\n(.*?)\r?\n"@').Groups[1].Value
$allXamlNames = @([regex]::Matches($xamlBlock, 'Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })

Test-Case "Optimize" "Contains all 72 settings mapped to existing XAML CheckBox Names" {
    Assert-Equal $optMap.Count 72
    $missing = @($optMap | Where-Object { $_.Control -notin $allXamlNames } | ForEach-Object { $_.Control })
    Assert-Equal ($missing -join ", ") "" "Unmatched Optimize controls"
}

Test-Case "Optimize" "Has no duplicate \Software\Software\ registry path typos" {
    $bad = @()
    foreach ($item in $optMap) {
        foreach ($e in $item.Entries) {
            if ($e.Path -match '\\Software\\Software\\') { $bad += $e.Path }
        }
    }
    Assert-Equal $bad.Count 0 ($bad -join ", ")
}

Test-Case "Optimize" "Configures NetworkThrottlingIndex disabled as 0xFFFFFFFF (-1) and default as 10" {
    $net = $optMap | Where-Object { $_.Key -eq 'NetworkThrottling' } | Select-Object -First 1
    Assert-True ($null -ne $net)
    Assert-Equal $net.Entries[0].On -1
    Assert-Equal $net.Entries[0].Off 10
}

Test-Case "Optimize" "Configures ShowOrHideMostUsedApps Hide value as 2 (Force Hide)" {
    $mostUsed = $optMap | Where-Object { $_.Key -eq 'StartHideMostUsed' } | Select-Object -First 1
    Assert-True ($null -ne $mostUsed)
    Assert-Equal $mostUsed.Entries[0].On 2
}

# --- 3. Format-WingetLogLine ---
Test-Case "LogFormat" "Converts mixed KB/MB download progress accurately (512 KB / 10 MB ~= 5%)" {
    $res = Format-WingetLogLine -RawLine "  512 KB / 10.0 MB"
    Assert-Equal $res.Skip $false
    Assert-Equal $res.IsProgress $true
    Assert-Equal $res.Progress 5
}

Test-Case "LogFormat" "Converts MB/GB download progress accurately (512 MB / 1.0 GB = 50%)" {
    $res = Format-WingetLogLine -RawLine "  512 MB / 1.0 GB"
    Assert-Equal $res.IsProgress $true
    Assert-Equal $res.Progress 50
}

Test-Case "LogFormat" "Strips ANSI codes and filters spinner characters" {
    $esc = [char]27
    Assert-Equal (Format-WingetLogLine -RawLine "$esc[32m/$esc[0m").Skip $true
    Assert-Equal (Format-WingetLogLine -RawLine "   -   ").Skip $true
}

Test-Case "LogFormat" "Does not misparse normal log lines with out-of-range percentages" {
    $res = Format-WingetLogLine -RawLine "Performance gain: 250% faster"
    Assert-Equal $res.IsProgress $false
    Assert-Equal $res.Text "Performance gain: 250% faster"
}

# --- 4. ConvertFrom-WingetOutput ---
Test-Case "WingetParser" "Parses 5-column winget list with updates, CR prefixes, and strips ellipsis" {
    $ell = [char]0x2026
    $raw = @(
        "`r- `r\ `rName                     Id                       Version   Available Source",
        "--------------------------------------------------------------------------------",
        "Google Chrome            Google.Chrome            120.0.1   121.0.2   winget",
        "7-Zip 24.08$ell             7zip.7zip                24.08               winget",
        "1 upgrades available."
    )
    $parsed = ConvertFrom-WingetOutput -RawLines $raw
    Assert-Equal $parsed.Count 2
    Assert-Equal $parsed[0].Id "Google.Chrome"
    Assert-Equal $parsed[0].HasUpdate $true
    Assert-Equal $parsed[0].Extra "121.0.2"
    Assert-Equal $parsed[0].Source "winget"
    Assert-Equal $parsed[1].Name "7-Zip 24.08"
    Assert-Equal $parsed[1].HasUpdate $false
}

Test-Case "WingetParser" "Handles multi-word headers without shifting columns" {
    $raw = @(
        "Name               Id                 Version  Available Version  Source",
        "-------------------------------------------------------------------------",
        "Git                Git.Git            2.43.0   2.44.0             winget"
    )
    $parsed = @(ConvertFrom-WingetOutput -RawLines $raw)
    Assert-Equal $parsed.Count 1
    Assert-Equal $parsed[0].Id "Git.Git"
    Assert-Equal $parsed[0].Extra "2.44.0"
    Assert-Equal $parsed[0].Source "winget"
    Assert-Equal $parsed[0].HasUpdate $true
}

# --- 5. Chocolatey Parsers ---
Test-Case "ChocoParser" "Parses pipe-delimited Chocolatey output and ignores banners" {
    $parsed = ConvertFrom-ChocoOutput -RawLines @("Chocolatey v2.2.2", "filezilla|3.66.5", "git|2.43.0")
    Assert-Equal $parsed.Count 2
    Assert-Equal $parsed[0].Id "filezilla"
    Assert-Equal $parsed[0].Manager "Chocolatey"
}

Test-Case "ChocoParser" "Parses Chocolatey outdated output into lookup hashtable" {
    $updates = ConvertFrom-ChocoOutdated -RawLines @("filezilla|3.66.5|3.67.0|false", "Some warning without pipes")
    Assert-Equal $updates["filezilla"] "3.67.0"
}

# --- 6. Leftover Scanner Safety ---
$tempRoot = Join-Path $env:TEMP ("WinToolsUI-Test-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path (Join-Path $tempRoot "TestVendor\TestApp") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempRoot "Microsoft") -Force | Out-Null

try {
    Test-Case "Leftovers" "Defaults matches to Selected=false and enforces blacklist" {
        $res = @(Get-SafeLeftoverPaths -AppId "TestVendor.TestApp" -AppName "TestApp" -BaseDirs @($tempRoot) -RegBases @())
        Assert-Equal $res.Count 1
        Assert-Equal $res[0].Selected $false
        Assert-Equal $res[0].Path (Join-Path $tempRoot "TestVendor\TestApp")

        $msRes = @(Get-SafeLeftoverPaths -AppId "Microsoft.Edge" -AppName "Microsoft" -BaseDirs @($tempRoot) -RegBases @())
        Assert-Equal $msRes.Count 0
    }

    Test-Case "Leftovers" "Rejects path traversal and Native uninstall command strings" {
        $trav = @(Get-SafeLeftoverPaths -AppId "..\Windows" -AppName "..\Windows" -BaseDirs @($tempRoot) -RegBases @())
        Assert-Equal $trav.Count 0

        $native = @(Get-SafeLeftoverPaths -AppId 'C:\Program Files\TestVendor\unins000.exe' -AppName "Microsoft" -Manager "Native" -BaseDirs @($tempRoot) -RegBases @())
        Assert-Equal $native.Count 0
    }
} finally {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}

# --- 7. ODBC .reg Validator ---
$validReg = Join-Path $env:TEMP ("odbc-valid-" + [guid]::NewGuid().ToString("N") + ".reg")
$mixedReg = Join-Path $env:TEMP ("odbc-mixed-" + [guid]::NewGuid().ToString("N") + ".reg")

try {
    @"
Windows Registry Editor Version 5.00

[HKEY_LOCAL_MACHINE\SOFTWARE\ODBC\ODBC.INI\MyDSN]
"Server"="localhost"
"@ | Set-Content -LiteralPath $validReg -Encoding UTF8

    @"
Windows Registry Editor Version 5.00

[HKEY_LOCAL_MACHINE\SOFTWARE\ODBC\ODBC.INI\MyDSN]
"Server"="localhost"

[HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Run]
"Evil"="calc.exe"
"@ | Set-Content -LiteralPath $mixedReg -Encoding UTF8

    Test-Case "ODBC" "Accepts valid ODBC-only .reg files" {
        $r = Test-OdbcRegFile -FilePath $validReg
        Assert-Equal $r.IsValid $true
        Assert-Equal $r.IsOdbcOnly $true
    }

    Test-Case "ODBC" "Flags .reg files containing keys outside ODBC.INI" {
        $r = Test-OdbcRegFile -FilePath $mixedReg
        Assert-Equal $r.IsValid $true
        Assert-Equal $r.IsOdbcOnly $false
        Assert-Equal $r.NonOdbcKeys.Count 1
    }
} finally {
    Remove-Item -LiteralPath $validReg, $mixedReg -Force -ErrorAction SilentlyContinue
}

# --- 8. Split-CommandLine ---
Test-Case "CommandLine" "Splits quoted executable paths with spaces and arguments" {
    $res = Split-CommandLine -CommandLine '"C:\Program Files\My App\unins000.exe" /SILENT /NORESTART'
    Assert-Equal $res.FilePath "C:\Program Files\My App\unins000.exe"
    Assert-Equal $res.Arguments "/SILENT /NORESTART"
}

Write-Output ""
Write-Output "Summary: Passed=$($script:Passed), Failed=$($script:Failed)"
if ($script:Failed -gt 0) { exit 1 } else { exit 0 }
