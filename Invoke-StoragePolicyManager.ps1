<#
.SYNOPSIS
    Export or import vCenter VM Storage Policies (SPBM).

.DESCRIPTION
    Connects to a vCenter Server and either exports storage policies to JSON
    files, or imports policies from previously exported JSON files.

    Supports capability-based rules (vSAN, vVols, etc.) and tag-based rules.
    On import, capabilities and tags are resolved against the target vCenter;
    any that cannot be found are reported and skipped. A rule set with no
    rule left is dropped with a warning; a policy with no rule left at all is
    not created and is reported as such (counted as a skip, not a failure).

    Credentials are encrypted and saved as <hostname>.cred next to the script
    using Export-Clixml (DPAPI-protected, tied to the current Windows user).

.PARAMETER vCenterServer
    FQDN or IP of the vCenter Server. If omitted, the script asks for it and
    lists the vCenters with a saved credential (<host>.cred next to the
    script) as numbers.

.PARAMETER Mode
    'Export' to save policies to JSON files, or 'Import' to create policies
    from previously exported JSON files. If omitted, a menu is shown.

.PARAMETER PolicyName
    Export mode: one or more policy names or wildcards (e.g. 'vSAN*') to
    export instead of the interactive picker. No match stops the script with
    the list of policies and exit code 1.

.PARAMETER FilePath
    Path to a JSON file, a wildcard, or a directory.
    - Export: output directory (an existing folder, or a path without an
      extension, which is created). Defaults to the script directory. A path
      ending in .json writes that one file, for a single policy only; with
      several policies selected, or another extension, the script stops with
      exit code 1.
    - Import: a JSON file, a wildcard (every matching file is imported), or a
      directory to pick files from.
    Without -FilePath an interactive run asks for the folder after the mode:
    Enter keeps the script directory, B opens the Windows folder browser, or
    type a path. No prompt for an export with -PolicyName.

.PARAMETER LogDirectory
    Directory to write log files to. Defaults to a "Logs" subfolder next to
    the script.

.PARAMETER NewPolicyName
    Rename the policy on import. Only applies when importing a single file.

.PARAMETER CredentialPath
    Path to the encrypted credential file. Defaults to <vCenterServer>.cred
    next to the script.

.PARAMETER SkipCertificateValidation
    Skip TLS certificate validation. For lab use with self-signed certificates.
    Without it, a vCenter whose certificate this machine doesn't trust is not
    connected silently any more: the script asks whether to go on without
    the check for this run (an unattended run stops with exit code 2).

.PARAMETER ResetCredentials
    Force a new credential prompt even if a saved credential file exists.

.PARAMETER DryRun
    Import mode: show what would be created ([DryRun] Would ... lines, with
    the rule parts that would be left out, "would be" in the summary) without
    changing anything on the vCenter. Ignored with a warning in Export mode.

.EXAMPLE
    # Preview an import: what would be created, nothing changed
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc02.vcf.lab -Mode Import -FilePath 'C:\PolicyBackups\*.json' -DryRun

.EXAMPLE
    # Interactive export — lists all policies, prompts for selection
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc01.vcf.lab -Mode Export

.EXAMPLE
    # Non-interactive export — export a specific policy directly
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc01.vcf.lab -Mode Export -PolicyName "vSAN Gold"

.EXAMPLE
    # Interactive import — scans script directory for JSON files
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc02.vcf.lab -Mode Import

.EXAMPLE
    # Import a specific file
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc02.vcf.lab -Mode Import -FilePath .\vSAN_Gold.json

.EXAMPLE
    # Unattended export of every policy whose name starts with vSAN, into a folder
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc01.vcf.lab -Mode Export -PolicyName 'vSAN*' -FilePath D:\migration\policies

.EXAMPLE
    # Import every policy export in a folder without the picker
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc02.vcf.lab -Mode Import -FilePath 'D:\migration\policies\*.json'

.EXAMPLE
    # Lab environment with self-signed certificate
    .\Invoke-StoragePolicyManager.ps1 -vCenterServer vc01.vcf.lab -Mode Export -SkipCertificateValidation

.NOTES
    Author   : Paul van Dieen
    Blog     : https://www.hollebollevsan.nl
    Version  : 1.5.1
    Requires : PowerShell 7.4+, VCF.PowerCLI 9.0+ (or VMware.PowerCLI 13+)
    Tested   : vSphere 9
#>

<# CHANGELOG
    v1.5.1  2026-12-04  Paul van Dieen
        - Import (#6): a policy with no rule left on the target (every tag or
          capability missing) is no longer sent to vCenter, which refused it
          with SPBM's bare "cannot have both CommonRule and AnyOfRuleSets
          null or empty". The script now says "'<name>' not created: no rule
          is left ..." and counts it in the summary as not created (a skip,
          yellow), not as a failure. Also in -DryRun ("would not be created")
        - Import (#6): a rule set whose rules were all left out is dropped
          with a warning naming the rule set ("Rule set 2 of 3: no rule left,
          rule set dropped"); the policy counts as created with parts left out
        - Export (#6): -FilePath ending in .json writes that file when one
          policy is exported (it was ignored without a word and the file
          landed next to the script). With several policies, or another
          extension, the script stops with a clear message and exit code 1
        - Duplicate Get-BackupCount function removed

    v1.5.0  2026-11-27  Paul van Dieen
        - -DryRun for Import (#16, W30): the rules are built as in a real
          import (so the rule parts that would be left out show), then a
          [DryRun] Would create line per policy instead of creating it; the
          summary says 'would be' and ends with 'Dry run: nothing was
          changed.'. Ignored with a warning in Export mode

    v1.4.0  2026-11-27  Paul van Dieen
        - Start without -vCenterServer (W38, as nsx-segment-migration and
          VITagManager 1.5.0): the script asks for the vCenter and lists the
          ones with a saved credential (<host>.cred next to the script) as
          numbers; 'q' quits
        - Untrusted vCenter certificate (#9, W20): no longer accepted
          silently (PowerCLI's Warn). Without -SkipCertificateValidation the
          connection fails on it and the script asks whether to go on without
          the check for this run; an unattended run stops with exit code 2
        - An unexpected error ends the run with one red [ERROR] line (also in
          the log) and exit code 1, instead of PowerShell's error record

    v1.3.1  2026-11-19  Paul van Dieen
        - The log file is written through one open writer, flushed per
          line, instead of Add-Content per line (2.5 ms each; as in
          VIFolderManager 1.5.1)
        - Scale run (#14) on VCF 9.1.1 with tests/New-SPMScaleSet.ps1:
          150 policies exported in 4 s and imported in about 80 s; a
          re-export after the import is identical (tests/TESTPLAN.md)

    v1.3.0  2026-11-18  Paul van Dieen
        - Progress bar during long steps (#12): "n of N: item", the
          percentage and the time left, in the export and import per policy.
          Updated at most every 250 ms; the bar disappears when the step
          ends. The log file is unchanged

    v1.2.0  2026-11-18  Paul van Dieen
        - On par with VDSPortGroupManager 1.6.1 and VIFolderManager 1.3.0 (#10)
        - Log file: everything the console shows also goes to
          Logs\StoragePolicyManager_<timestamp>.log next to the script (new
          -LogDirectory); the per-rule warnings (capability or tag not found,
          range fallback) included
        - -Mode is optional: without it a menu asks for Export or Import
        - Without -FilePath an interactive run asks for the folder after the
          mode: Enter keeps the script directory (the default, as before), B
          opens the Windows folder browser, or type a path; Import shows how
          many JSON files the folder holds. -FilePath works as before, and
          also takes a wildcard on Import (every match is imported)
        - -PolicyName takes several names or wildcards (unattended export of
          a set of policies); no match stops with the list of policies
        - Pickers: numbers, ranges (2-6), combinations, 'all', a name filter
          (*text* or /text, renumbered), 'list'/'reset', long lists
          shortened; cancel with cancel, exit, quit or q
        - Failures stand out: a policy that fails to export or import is a
          red FAILED line with the vCenter message; the summary is red with
          failures, yellow with only skips (policy already exists, rule parts
          left out), green otherwise, and lists every failure. A run with
          failures ends with exit code 1 (was always 0). Without console
          input every prompt stops with a clear message and exit code 2

    v1.1.1  2026-11-18  Paul van Dieen
        - Get-Help shows the full help again: the changelog moved out of the
          help block into its own comment block (the unknown .CHANGELOG
          keyword made Get-Help ignore the whole help block)

    v1.1.0  2026-11-16  Paul van Dieen
        - Minimum PowerShell is now 7.4: VCF.PowerCLI 9.x needs PowerShell 7
          (KB 409981); #Requires, .NOTES and README updated (#1)
        - PowerCLI loading imports only VMware.VimAutomation.Storage instead of
          the whole VCF.PowerCLI bundle, with -ErrorAction Stop (#3)
        - Stops up front when PowerCLI modules of different versions are
          already loaded in the session
        - Load failures show the short error, the loaded VMware.* modules and
          a link to the jump-host guide (one PowerCLI version per host,
          completeness check, pitfalls); same text as VDSPortGroupManager

    v1.0.3  2026-03-31  Paul van Dieen
        - Bug fix: script re-saved with UTF-8 BOM so PowerShell 5.1 reads em
          dash characters correctly instead of misinterpreting them as string
          terminators (U+201D) when using the system default ANSI code page

    v1.0.2  2026-03-31  Paul van Dieen
        - Bug fix: -f format strings changed from double-quoted to single-quoted
          to prevent PS5 from misinterpreting {n} format tokens as script blocks

    v1.0.1  2026-03-31  Paul van Dieen
        - Added #Requires -Version 5.1 for explicit PS5 compatibility
        - Refactored $buildRule script block to Build-PolicyRule function with
          explicit parameters — avoids PS5 StrictMode closure edge cases
        - Range constraint creation now falls back to minimum value with a
          warning when New-SpbmCapabilityConstraintRange is unavailable

    v1.0.0  2026-03-31  Paul van Dieen
        - Initial release
        - Export mode: interactive picker lists all storage policies with rule
          set and rule counts; each policy exported to its own JSON file
        - Import mode: interactive picker scans directory for JSON files, shows
          policy name and rule counts; imports capability-based and tag-based
          rules; missing capabilities/tags reported and skipped
        - Credentials cached via Export-Clixml (DPAPI, Windows-only)
        - All cmdlets scoped with -Server to avoid cross-vCenter operations
#>

#Requires -Version 7.4

[CmdletBinding()]
param(
    [string]$vCenterServer = '',
    [ValidateSet('Export','Import')][string]$Mode = '',
    [string[]]$PolicyName = @(),
    [string]$FilePath,
    [string]$NewPolicyName,
    [string]$LogDirectory = '',
    [string]$CredentialPath,
    [switch]$SkipCertificateValidation,
    [switch]$ResetCredentials,
    [switch]$DryRun
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptVersion = '1.5.1'
$scriptAuthor  = 'Paul van Dieen'
$scriptBlogUrl = 'https://www.hollebollevsan.nl'
$scriptDir     = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

# --- Console Banner -----------------------------------------------------------
Write-Host ('=' * 62) -ForegroundColor DarkCyan
Write-Host ("  Invoke-StoragePolicyManager.ps1" + (' ' * 14) + "v$scriptVersion") -ForegroundColor Cyan
Write-Host "  Author : $scriptAuthor"  -ForegroundColor Cyan
Write-Host "  Blog   : $scriptBlogUrl" -ForegroundColor DarkGray
Write-Host ('=' * 62) -ForegroundColor DarkCyan

# --- PowerCLI Module Check ----------------------------------------------------
# The script needs only VMware.VimAutomation.Storage (and what it requires), not
# the whole VCF.PowerCLI bundle. Loading problems almost always come from the
# jump host (several PowerCLI versions side by side, an old one already loaded
# in the session, an incomplete or blocked offline install); the fix belongs
# there, so the script only explains what it found and where to read on.
$jumpHostGuide = 'https://vcf-planning.hollebollevsan.nl/docs/42-jump-host-powershell/'

function Stop-ModuleLoadFailure {
    param([string]$Reason)
    Write-Host '  [ERROR] Could not load PowerCLI (VMware.VimAutomation.Storage).' -ForegroundColor Red
    if ($Reason) { Write-Host "          $Reason" -ForegroundColor Red }
    Write-Host '          Start a clean session with "pwsh -NoProfile" and run the script first.' -ForegroundColor Yellow
    Write-Host '          Keep one complete, unblocked PowerCLI version on this host; see the jump-host' -ForegroundColor Yellow
    Write-Host "          guide, section 4 (completeness check) and 6 (pitfalls): $jumpHostGuide" -ForegroundColor Yellow
    $loaded = @(Get-Module -Name VMware.*, VCF.PowerCLI)
    if ($loaded.Count -gt 0) {
        Write-Host '          Loaded now:' -ForegroundColor Yellow
        $loaded | Sort-Object Name | ForEach-Object {
            Write-Host "            $($_.Name) $($_.Version)  ($($_.ModuleBase))" -ForegroundColor Yellow
        }
    }
    exit 1
}
function Get-ShortError {
    param($ErrorRecord)
    $m = "$($ErrorRecord.Exception.Message)"
    if ($m -match "`t") { $m = @($m -split "`t" | Where-Object { $_.Trim() })[-1].Trim() }
    return $m
}

if (-not (Get-Module -ListAvailable -Name VMware.VimAutomation.Storage)) {
    Write-Host '  [ERROR] No PowerCLI found (VMware.VimAutomation.Storage is not installed).' -ForegroundColor Red
    Write-Host '          Install-Module -Name VCF.PowerCLI -Scope CurrentUser' -ForegroundColor Yellow
    Write-Host "          Without internet access: $jumpHostGuide (section 3)" -ForegroundColor Yellow
    exit 1
}

# All VMware.VimAutomation.* modules of one PowerCLI release share one version
# (13.5.1.x for VCF.PowerCLI 9.1.1); StorageUtility is versioned on its own.
$loadedVersions = @(Get-Module -Name VMware.VimAutomation.* |
    Where-Object { $_.Name -ne 'VMware.VimAutomation.StorageUtility' } |
    ForEach-Object { "$($_.Version)" } | Select-Object -Unique)
if ($loadedVersions.Count -gt 1) {
    Stop-ModuleLoadFailure -Reason "PowerCLI modules of different versions are already loaded in this session ($($loadedVersions -join ', '))."
}

try {
    Import-Module -Name VMware.VimAutomation.Storage -ErrorAction Stop -WarningAction SilentlyContinue 6>$null
}
catch {
    Stop-ModuleLoadFailure -Reason (Get-ShortError $_)
}
Write-Host "  [INFO] PowerCLI $(@(Get-Module -Name VMware.VimAutomation.Storage)[0].Version) loaded." -ForegroundColor Cyan

# --- Logging Setup --------------------------------------------------------------
# (#10) Everything the console shows also goes to a timestamped log file.
$scriptDirLogs = if ($LogDirectory) { $LogDirectory } else { Join-Path $scriptDir 'Logs' }
if (-not (Test-Path -Path $scriptDirLogs)) { New-Item -ItemType Directory -Path $scriptDirLogs -Force | Out-Null }
$timestamp = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
$LogFile   = Join-Path $scriptDirLogs "StoragePolicyManager_$timestamp.log"

$script:LogWriter = $null

function Write-Log {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'SUCCESS', 'WARNING', 'ERROR')]
        [string]$Level = 'INFO'
    )
    $ts    = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $entry = "[$ts] [$Level] $Message"
    # One open writer for the whole run, flushed per line (#14): Add-Content
    # opens the file for every line, 2.5 ms each (7 s for 3000 lines).
    # Shared for reading and deleting, so the file can be tailed or removed
    # while a session still holds it.
    if ($null -eq $script:LogWriter) {
        $fs = [System.IO.FileStream]::new($LogFile, [System.IO.FileMode]::Append, [System.IO.FileAccess]::Write,
            [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
        $script:LogWriter = [System.IO.StreamWriter]::new($fs, [System.Text.UTF8Encoding]::new($false))
        $script:LogWriter.AutoFlush = $true
    }
    $script:LogWriter.WriteLine($entry)
    switch ($Level) {
        'SUCCESS' { Write-Host "  $entry" -ForegroundColor Green  }
        'WARNING' { Write-Host "  $entry" -ForegroundColor Yellow }
        'ERROR'   { Write-Host "  $entry" -ForegroundColor Red    }
        default   { Write-Host "  $entry" -ForegroundColor Cyan   }
    }
}

# --- Run results (#10, as VDSPortGroupManager #20) --------------------------------
# Every policy that fails to export or import is logged as an ERROR (red) and
# collected, so the summary names them with the reason and the
# run ends with exit code 1 (0 = no failures, 2 = stopped for lack of console
# input).
$script:RunFailures = [System.Collections.Generic.List[object]]::new()

function Get-FailReason {
    # The vCenter message without PowerShell's wrapper: 'Exception calling
    # "CreateDVPortgroup" with "1" argument(s): "..."', or PowerCLI's
    # tab-separated 'timestamp<TAB>cmdlet<TAB>detail'.
    param($ErrorRecord)
    $m = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { "$($ErrorRecord.Exception.Message)" } else { "$ErrorRecord" }
    if ($m -match "`t") { $m = @($m -split "`t" | Where-Object { $_.Trim() })[-1].Trim() }
    if ($m -match '^Exception calling "[^"]+" with "\d+" argument\(s\): "(.*)"$') { $m = $Matches[1] }
    return $m.Trim()
}

function Add-RunFailure {
    param([string]$Action, [string]$Name, [string]$Reason)
    $script:RunFailures.Add([pscustomobject]@{ Action = $Action; Name = $Name; Reason = $Reason })
    Write-Log "FAILED $($Action.ToLower()) '$Name': $Reason" -Level ERROR
}

function Write-RunSummary {
    # One summary line, coloured by outcome, then the failures of these actions.
    param([string]$Line, [int]$Failed, [int]$Skipped = 0, [string[]]$Actions = @())
    $level = if ($Failed -gt 0) { 'ERROR' } elseif ($Skipped -gt 0) { 'WARNING' } else { 'SUCCESS' }
    Write-Log $Line -Level $level
    $mine = @($script:RunFailures | Where-Object { $Actions -contains $_.Action })
    if ($mine.Count -gt 0) {
        Write-Log "  Failed ($($mine.Count)):" -Level ERROR
        foreach ($f in $mine) { Write-Log "    - $($f.Name): $($f.Reason)" -Level ERROR }
    }
}

# --- Progress (#12) -------------------------------------------------------------
# A progress bar per long step: "12 of 637: name", percentage and time left.
# Updated at most every 250 ms, so thousands of items don't slow the run down;
# Complete-Progress removes the bar. Id 1 is the outer step, Id 2 the items
# inside it. The log file is unchanged.
$script:ProgressState = @{}
function Show-Progress {
    param(
        [Parameter(Mandatory = $true)][string]$Activity,
        [Parameter(Mandatory = $true)][int]$Index,
        [Parameter(Mandatory = $true)][int]$Total,
        [string]$Item = '',
        [int]$Id = 1,
        [int]$ParentId = -1
    )
    if ($Total -le 0) { return }
    $now = [DateTime]::UtcNow
    if (-not $script:ProgressState.ContainsKey($Id) -or $Index -le 1) {
        $script:ProgressState[$Id] = @{ Start = $now; Last = [DateTime]::MinValue }
    }
    $st = $script:ProgressState[$Id]
    if ($Index -gt 1 -and $Index -lt $Total -and ($now - $st.Last).TotalMilliseconds -lt 250) { return }
    $st.Last = $now
    $p = @{
        Id              = $Id
        Activity        = $Activity
        Status          = "$Index of $Total$(if ($Item) { ": $Item" })"
        PercentComplete = [Math]::Min(100, [int](100 * ($Index - 1) / $Total))
    }
    if ($Index -gt 1) {
        $perItem = ($now - $st.Start).TotalSeconds / ($Index - 1)
        $p.SecondsRemaining = [int]($perItem * ($Total - $Index + 1))
    }
    if ($ParentId -ge 0) { $p.ParentId = $ParentId }
    Write-Progress @p
}

function Complete-Progress {
    param([int]$Id = 1)
    $null = $script:ProgressState.Remove($Id)
    Write-Progress -Id $Id -Activity 'Done' -Completed
}

# --- Menu Functions -------------------------------------------------------------
# Long lists: above $PickerListMax items the picker shows a count and a few
# examples and asks for a filter first; above $PickerEchoMax selected items
# the confirmation shows the count plus the first and last few (#4).
$PickerListMax = 50
$PickerEchoMax = 20

# Words that abort a picker or prompt (#13); -in is case-insensitive.
$CancelWords = @('cancel', 'exit', 'quit', 'q')
function Test-CancelInput {
    param([string]$Text)
    return ($Text -in $CancelWords)
}

# Every prompt goes through Read-Input (#11): without console input (a
# scheduled task, CI, pwsh -NonInteractive, redirected stdin) Read-Host
# throws or returns $null; stop with a clear message instead of a
# null-valued-expression error.
function Stop-NoConsoleInput {
    param([string]$Prompt)
    Write-Host "`n  [ERROR] No console input available (unattended run?). The script asked: $($Prompt.Trim())" -ForegroundColor Red
    Write-Host '  Pass the choices as parameters instead: -Mode, -PolicyName (Export) or -FilePath (Import), and' -ForegroundColor Yellow
    Write-Host '  -FilePath for the folder. Save the credential first with one interactive run.' -ForegroundColor Yellow
    $conn = Get-Variable -Name viConn -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    if ($conn) { Disconnect-VIServer -Server $conn -Confirm:$false -ErrorAction SilentlyContinue }
    exit 2
}

function Read-Input {
    param([string]$Prompt, [switch]$AsSecureString)
    try {
        $value = if ($AsSecureString) { Read-Host $Prompt -AsSecureString } else { Read-Host $Prompt }
    }
    catch {
        $value = $null
    }
    if ($null -eq $value) { Stop-NoConsoleInput -Prompt $Prompt }
    if ($AsSecureString) { return $value }
    return $value.Trim()
}

function Write-ItemList {
    param([array]$Items, [string]$DisplayProperty, [switch]$Full)
    $width = "$($Items.Count)".Length
    $fmt   = '  [{0,' + $width + '}]  {1}'
    if ($Full -or $Items.Count -le $PickerListMax) {
        for ($i = 0; $i -lt $Items.Count; $i++) { Write-Host ($fmt -f ($i + 1), $Items[$i].$DisplayProperty) }
        return
    }
    for ($i = 0; $i -lt 5; $i++) { Write-Host ($fmt -f ($i + 1), $Items[$i].$DisplayProperty) }
    Write-Host ('  ' + (' ' * ($width + 2)) + "  ... $($Items.Count - 10) more ...") -ForegroundColor DarkGray
    for ($i = $Items.Count - 5; $i -lt $Items.Count; $i++) { Write-Host ($fmt -f ($i + 1), $Items[$i].$DisplayProperty) }
    Write-Host "`n  $($Items.Count) items: too many to list. Narrow the list with a filter, or type 'list' to show them all." -ForegroundColor Yellow
}

function Write-SelectionSummary {
    param([array]$Selected, [string]$DisplayProperty)
    Write-Host "`n  Selected $($Selected.Count) item(s):" -ForegroundColor Green
    if ($Selected.Count -le $PickerEchoMax) {
        $Selected | ForEach-Object { Write-Host "    - $($_.$DisplayProperty)" -ForegroundColor White }
    }
    else {
        $Selected[0..4] | ForEach-Object { Write-Host "    - $($_.$DisplayProperty)" -ForegroundColor White }
        Write-Host "    ... $($Selected.Count - 10) more ..." -ForegroundColor DarkGray
        $Selected[($Selected.Count - 5)..($Selected.Count - 1)] | ForEach-Object { Write-Host "    - $($_.$DisplayProperty)" -ForegroundColor White }
    }
    Write-Host ''
}

function Select-ItemsByName {
    # Non-interactive selection by name: every item
    # whose name matches one of the patterns (names or wildcards, -like).
    param(
        [Parameter(Mandatory = $true)][array]$Items,
        [Parameter(Mandatory = $true)][string]$NameProperty,
        [Parameter(Mandatory = $true)][string]$DisplayProperty,
        [Parameter(Mandatory = $true)][string[]]$Patterns,
        [string]$What = 'item'
    )
    $selected = [System.Collections.Generic.List[object]]::new()
    foreach ($pattern in $Patterns) {
        $hits = @($Items | Where-Object { $_.$NameProperty -like $pattern })
        if ($hits.Count -eq 0) {
            Write-Log "No $What matches '$pattern'." -Level WARNING
        }
        foreach ($hit in $hits) { if (-not $selected.Contains($hit)) { $selected.Add($hit) } }
    }
    if ($selected.Count -gt 0) {
        Write-Log "Selected $($selected.Count) $What(s) by name: $($Patterns -join ', ')"
        Write-SelectionSummary -Selected @($selected) -DisplayProperty $DisplayProperty
    }
    return @($selected)
}

function Select-MultipleItems {
    param(
        [Parameter(Mandatory = $true)][array]$Items,
        [Parameter(Mandatory = $true)][string]$DisplayProperty,
        [Parameter(Mandatory = $true)][string]$Title,
        # Property the filter matches on (defaults to the display text)
        [string]$NameProperty = ''
    )
    if ($Items.Count -eq 0) {
        Write-Host '  No items available to select.' -ForegroundColor Yellow
        return @()
    }
    if (-not $NameProperty) { $NameProperty = $DisplayProperty }
    $view   = $Items
    $filter = ''
    Write-Host "`n  $Title" -ForegroundColor Cyan
    Write-ItemList -Items $view -DisplayProperty $DisplayProperty
    Write-Host "`n  Enter numbers (e.g. 1,3,5), a range (e.g. 2-6), a combination (e.g. 1,3-5,8)," -ForegroundColor Gray
    Write-Host "  'all' to select every item shown, or 'cancel' (or exit, quit, q) to abort." -ForegroundColor Gray
    Write-Host "  Filter by name: a wildcard (e.g. *prod*) or /text for a substring; 'reset' clears" -ForegroundColor Gray
    Write-Host "  the filter, 'list' shows every item in the current list.`n" -ForegroundColor Gray
    while ($true) {
        $prompt    = if ($filter) { "  Your selection (filter: $filter, $($view.Count) shown)" } else { '  Your selection' }
        $userInput = Read-Input $prompt
        if (Test-CancelInput $userInput) {
            Write-Host '  Cancelled.' -ForegroundColor Yellow
            return @()
        }
        if ($userInput -eq 'list') {
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty -Full
            continue
        }
        if ($userInput -eq 'reset' -or ($userInput -eq '' -and $filter)) {
            $view = $Items; $filter = ''
            Write-Host "`n  Filter cleared: $($view.Count) item(s)." -ForegroundColor Cyan
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty
            continue
        }
        if ($userInput -match '[*?]' -or $userInput.StartsWith('/')) {
            $pattern = if ($userInput.StartsWith('/')) { '*' + [WildcardPattern]::Escape($userInput.Substring(1)) + '*' } else { $userInput }
            $hits    = @($Items | Where-Object { $_.$NameProperty -like $pattern })
            if ($hits.Count -eq 0) {
                Write-Host "  Nothing matches '$userInput'; the list is unchanged." -ForegroundColor Yellow
                continue
            }
            $view = $hits; $filter = $userInput
            Write-Host "`n  Filter '$filter': $($view.Count) of $($Items.Count) item(s), renumbered." -ForegroundColor Cyan
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty
            continue
        }
        if ($userInput -eq '') { continue }
        if ($userInput -eq 'all') {
            if ($view.Count -gt $PickerListMax -and -not $filter) {
                Write-Host "  'all' selects all $($view.Count) item(s)." -ForegroundColor Yellow
            }
            Write-SelectionSummary -Selected $view -DisplayProperty $DisplayProperty
            return $view
        }
        $selectedIndices = @()
        $parts           = $userInput -split ','
        $parseError      = $false
        foreach ($part in $parts) {
            $part = $part.Trim()
            if ($part -match '^\d+$') {
                $selectedIndices += [int]$part
            }
            elseif ($part -match '^(\d+)-(\d+)$') {
                $start = [int]$Matches[1]
                $end   = [int]$Matches[2]
                if ($start -gt $end) {
                    Write-Host "  Invalid range: $part (start must be equal to or less than end)." -ForegroundColor Red
                    $parseError = $true
                    break
                }
                $selectedIndices += $start..$end
            }
            else {
                Write-Host "  Unrecognised input: '$part'. Use numbers, ranges like 2-5, 'all', or a filter (*text* or /text)." -ForegroundColor Red
                $parseError = $true
                break
            }
        }
        if ($parseError) { continue }
        $selectedIndices = $selectedIndices | Sort-Object -Unique
        $invalid         = $selectedIndices | Where-Object { $_ -lt 1 -or $_ -gt $view.Count }
        if ($invalid) {
            Write-Host "  Out-of-range: $($invalid -join ', '). Valid range is 1-$($view.Count)." -ForegroundColor Red
            continue
        }
        $selected = @($selectedIndices | ForEach-Object { $view[$_ - 1] })
        Write-SelectionSummary -Selected $selected -DisplayProperty $DisplayProperty
        return $selected
    }
}

function Select-SingleItem {
    # One item. With -Filter the list can be narrowed like the multi picker
    # (wildcard or /text, 'reset', 'list'); used for the export file list,
    # which grows with every export (#10).
    param(
        [Parameter(Mandatory = $true)][array]$Items,
        [Parameter(Mandatory = $true)][string]$DisplayProperty,
        [Parameter(Mandatory = $true)][string]$Title,
        [switch]$Filter
    )
    if ($Items.Count -eq 0) {
        Write-Host '  No items available to select.' -ForegroundColor Yellow
        return $null
    }
    $view = $Items
    $flt  = ''
    Write-Host "`n  $Title" -ForegroundColor Cyan
    if ($Filter) { Write-ItemList -Items $view -DisplayProperty $DisplayProperty }
    else { Write-ItemList -Items $view -DisplayProperty $DisplayProperty -Full }
    Write-Host "`n  Enter a number to select one item, or 'cancel' (or exit, quit, q) to abort." -ForegroundColor Gray
    if ($Filter) {
        Write-Host "  Filter by name: a wildcard (e.g. *prod*) or /text for a substring; 'reset' clears" -ForegroundColor Gray
        Write-Host "  the filter, 'list' shows every item in the current list." -ForegroundColor Gray
    }
    Write-Host ''
    while ($true) {
        $prompt    = if ($flt) { "  Your selection (filter: $flt, $($view.Count) shown)" } else { '  Your selection' }
        $userInput = Read-Input $prompt
        if (Test-CancelInput $userInput) {
            Write-Host '  Cancelled.' -ForegroundColor Yellow
            return $null
        }
        if ($Filter -and $userInput -eq 'list') {
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty -Full
            continue
        }
        if ($Filter -and ($userInput -eq 'reset' -or ($userInput -eq '' -and $flt))) {
            $view = $Items; $flt = ''
            Write-Host "`n  Filter cleared: $($view.Count) item(s)." -ForegroundColor Cyan
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty
            continue
        }
        if ($Filter -and ($userInput -match '[*?]' -or $userInput.StartsWith('/'))) {
            $pattern = if ($userInput.StartsWith('/')) { '*' + [WildcardPattern]::Escape($userInput.Substring(1)) + '*' } else { $userInput }
            $hits    = @($Items | Where-Object { $_.$DisplayProperty -like $pattern })
            if ($hits.Count -eq 0) {
                Write-Host "  Nothing matches '$userInput'; the list is unchanged." -ForegroundColor Yellow
                continue
            }
            $view = $hits; $flt = $userInput
            Write-Host "`n  Filter '$flt': $($view.Count) of $($Items.Count) item(s), renumbered." -ForegroundColor Cyan
            Write-ItemList -Items $view -DisplayProperty $DisplayProperty
            continue
        }
        if ($userInput -match '^\d+$') {
            $index = [int]$userInput
            if ($index -ge 1 -and $index -le $view.Count) {
                $selected = $view[$index - 1]
                Write-Host "`n  Selected: $($selected.$DisplayProperty)`n" -ForegroundColor Green
                return $selected
            }
        }
        Write-Host "  Invalid selection. Enter a number between 1 and $($view.Count)." -ForegroundColor Red
    }
}

function Select-FolderTypes {
    param([string[]]$Available = @($folderTypeMap.Keys))
    $items = @($Available | ForEach-Object { [pscustomobject]@{ Label = "$_ folders"; Value = $_ } })
    $choice = Select-MultipleItems -Items $items -DisplayProperty 'Label' -Title 'Select folder types'
    return @($choice | ForEach-Object { $_.Value })
}

# --- vCenter (W38) -------------------------------------------------------------
# Without -vCenterServer: ask for it, with the vCenters that have a saved
# credential (<host>.cred next to the script; file names only) as numbers.
if (-not $vCenterServer) {
    $savedVc = @(Get-ChildItem -LiteralPath $scriptDir -Filter '*.cred' -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending | ForEach-Object { $_.BaseName })
    Write-Host "`n  vCenter Server" -ForegroundColor Cyan
    if ($savedVc.Count -gt 0) {
        Write-Host '  Saved credential for:' -ForegroundColor DarkGray
        for ($i = 0; $i -lt $savedVc.Count; $i++) { Write-Host ("    [{0}] {1}" -f ($i + 1), $savedVc[$i]) }
        Write-Host "  Type a number, or the FQDN or IP of another vCenter ('q' to quit)." -ForegroundColor DarkGray
    } else {
        Write-Host "  Type the FQDN or IP of the vCenter ('q' to quit)." -ForegroundColor DarkGray
    }
    while (-not $vCenterServer) {
        $answer = Read-Input '  vCenter'
        if (-not $answer) { continue }
        if (Test-CancelInput $answer) { Write-Host '  Cancelled.' -ForegroundColor Yellow; exit 0 }
        if ($answer -match '^\d+$' -and $savedVc.Count -gt 0) {
            $n = [int]$answer
            if ($n -ge 1 -and $n -le $savedVc.Count) { $vCenterServer = $savedVc[$n - 1]; Write-Host "  [OK]   $vCenterServer" -ForegroundColor Green }
            else { Write-Host "  Enter a number between 1 and $($savedVc.Count), or a name." -ForegroundColor Red }
            continue
        }
        $answer = $answer -replace '^https?://', '' -replace '/+$', ''
        if ($answer -match '\s') { Write-Host '  A name or IP has no spaces.' -ForegroundColor Red; continue }
        $vCenterServer = $answer
    }
}

# Errors nothing else catches end the run with one red line and exit code 1,
# instead of PowerShell's error record (W38)
trap {
    try { Write-Log "Stopped on an unexpected error at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)" -Level ERROR } catch { Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red }
    try { $script:LogWriter.Dispose() } catch { }
    exit 1
}
# --- Interactive Mode Menu ------------------------------------------------------
if (-not $Mode) {
    $modeOptions = @(
        [pscustomobject]@{ Label = 'Export  - save policies to JSON files'; Value = 'Export' }
        [pscustomobject]@{ Label = 'Import  - create policies from JSON files'; Value = 'Import' }
    )
    $modeChoice = Select-SingleItem -Items $modeOptions -DisplayProperty 'Label' -Title 'Select operation mode'
    if (-not $modeChoice) {
        Write-Host '  No mode selected. Exiting.' -ForegroundColor Yellow
        exit 0
    }
    $Mode = $modeChoice.Value
}
if ($PolicyName.Count -gt 0 -and $Mode -ne 'Export') {
    Write-Host '  [WARN] -PolicyName only applies in Export mode and will be ignored.' -ForegroundColor Yellow
}
if ($DryRun -and $Mode -ne 'Import') {
    Write-Host '  [WARN] -DryRun only applies in Import mode and will be ignored.' -ForegroundColor Yellow
}
if ($NewPolicyName -and $Mode -ne 'Import') {
    Write-Host '  [WARN] -NewPolicyName only applies in Import mode and will be ignored.' -ForegroundColor Yellow
}

# --- Folder (#10, as VDSPortGroupManager #18) ---------------------------------------
# Without -FilePath an interactive run asks for the folder: Enter keeps the
# script folder (the default, as before), B opens the Windows folder browser,
# or type a path. No prompt with -FilePath, or for an export with -PolicyName.
function Test-FolderDialogAvailable {
    if (-not $IsWindows) { return $false }
    if (-not [Environment]::UserInteractive) { return $false }
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { return $false }
    try { Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop; return $true }
    catch { return $false }
}

function Select-FolderDialog {
    param([string]$Description, [string]$StartPath)
    $dialog = [System.Windows.Forms.FolderBrowserDialog]::new()
    $dialog.Description = $Description
    $dialog.UseDescriptionForTitle = $true
    $dialog.ShowNewFolderButton = $true
    if ($StartPath -and (Test-Path -Path $StartPath -PathType Container)) { $dialog.SelectedPath = (Resolve-Path $StartPath).Path }
    # A hidden top-most owner keeps the dialog in front of the console window.
    $owner = [System.Windows.Forms.Form]::new()
    $owner.TopMost = $true
    $owner.ShowInTaskbar = $false
    $owner.WindowState = 'Minimized'
    try {
        if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.SelectedPath }
        return $null
    }
    finally {
        $dialog.Dispose()
        $owner.Dispose()
    }
}

function Get-BackupCount {
    param([string]$Path)
    return @(Get-ChildItem -Path $Path -Filter '*.json' -File -ErrorAction SilentlyContinue).Count
}

if (-not $FilePath -and -not ($Mode -eq 'Export' -and $PolicyName.Count -gt 0)) {
    $folder    = $scriptDir
    $canBrowse = Test-FolderDialogAvailable
    $purpose   = if ($Mode -eq 'Import') { 'to import from' } else { 'to export to' }
    while ($true) {
        Write-Host "`n  Folder ${purpose}:" -ForegroundColor Cyan
        Write-Host "    $folder"
        if ($Mode -eq 'Import' -and (Test-Path -Path $folder -PathType Container)) {
            Write-Host "    ($(Get-BackupCount $folder) JSON file(s) here)" -ForegroundColor DarkGray
        }
        $hint = if ($canBrowse) { "  [Enter] use it, [B] browse, or type a path ('q' to quit)" } else { "  [Enter] use it, or type a path ('q' to quit)" }
        $answer = Read-Input $hint
        if (Test-CancelInput $answer) {
            Write-Host '  Cancelled.' -ForegroundColor Yellow
            exit 0
        }
        $candidate = $folder
        if ($canBrowse -and $answer -match '^[Bb]$') {
            $picked = Select-FolderDialog -Description 'Select the folder with the policy exports (.json)' -StartPath $folder
            if (-not $picked) { Write-Host '  No folder chosen.' -ForegroundColor Yellow; continue }
            $candidate = $picked
        }
        elseif ($answer) {
            $candidate = $answer.Trim('"', "'")
        }
        if ($Mode -eq 'Import') {
            if (-not (Test-Path -Path $candidate -PathType Container)) {
                Write-Host "  Folder not found: $candidate" -ForegroundColor Red
                continue
            }
            $count = Get-BackupCount $candidate
            if ($count -eq 0) {
                Write-Host "  No JSON files in $candidate. Choose another folder." -ForegroundColor Red
                $folder = $candidate
                continue
            }
            Write-Host "  [OK]   $count JSON file(s) in $candidate." -ForegroundColor Green
        }
        elseif (Test-Path -Path $candidate -PathType Leaf) {
            Write-Host "  That is a file, not a folder: $candidate" -ForegroundColor Red
            continue
        }
        $FilePath = $candidate
        break
    }
}

# --- Credential Management ----------------------------------------------------
$safeVc = $vCenterServer -replace '[^\w\-.]', '_'
if (-not $CredentialPath) { $CredentialPath = Join-Path $scriptDir "$safeVc.cred" }

if ($ResetCredentials -or -not (Test-Path $CredentialPath)) {
    if ($ResetCredentials) {
        Write-Host '  [WARN] -ResetCredentials specified - prompting for new credentials.' -ForegroundColor Yellow
    } else {
        Write-Host '  [INFO] No saved credentials found - prompting.' -ForegroundColor Cyan
    }
    $credUser   = Read-Input "  Username for $vCenterServer"
    $credPass   = Read-Input '  Password' -AsSecureString
    $credential = [System.Management.Automation.PSCredential]::new($credUser, $credPass)
    $credential | Export-Clixml -Path $CredentialPath
    Write-Host "  [OK]   Credentials saved to $CredentialPath." -ForegroundColor Green
} else {
    Write-Host "  [INFO] Loading saved credentials from $CredentialPath." -ForegroundColor Cyan
    $credential = Import-Clixml -Path $CredentialPath
}

# --- Connect to vCenter -------------------------------------------------------
Write-Log "===== StoragePolicyManager started (Mode: $Mode) ====="
Write-Log "vCenter:  $vCenterServer"
if ($DryRun -and $Mode -eq 'Import') { Write-Log 'DRY RUN: nothing will be changed on the vCenter.' -Level WARNING }
Write-Log "Folder:   $(if ($FilePath) { $FilePath } else { $scriptDir })"
Write-Log "Log File: $LogFile"
Write-Log "Connecting to $vCenterServer ..."
# An untrusted certificate is no longer accepted silently (#9, W20):
# without -SkipCertificateValidation PowerCLI fails on it, and the script asks
# whether to go on without the check for this run.
$certAction = if ($SkipCertificateValidation) { 'Ignore' } else { 'Fail' }
$viConn = $null
while (-not $viConn) {
    try {
        $null = Set-PowerCLIConfiguration -InvalidCertificateAction $certAction `
            -Confirm:$false -Scope Session -WarningAction SilentlyContinue
        $viConn = Connect-VIServer -Server $vCenterServer -Credential $credential -ErrorAction Stop -WarningAction SilentlyContinue
        Write-Log "Connected to $vCenterServer (version $($viConn.Version), build $($viConn.Build))." -Level SUCCESS
    } catch {
        $reason = Get-FailReason $_
        if ($certAction -eq 'Fail' -and $reason -match '(?i)certificate') {
            Write-Log "The certificate of $vCenterServer is not trusted by this machine (self-signed, or its CA is not imported)." -Level WARNING
            Write-Host '  Unattended runs: pass -SkipCertificateValidation, or trust the certificate.' -ForegroundColor DarkGray
            $answer = Read-Input '  Continue without checking the certificate for this run? (y/N)'
            if ($answer -match '^(y|yes|j|ja)$') {
                $certAction = 'Ignore'
                $SkipCertificateValidation = [switch]$true
                Write-Log 'Certificate check off for this run. Next time add -SkipCertificateValidation.' -Level WARNING
                continue
            }
        }
        Write-Log "Failed to connect to vCenter '$vCenterServer': $reason" -Level ERROR
        exit 1
    }
}
# --- Helper: Serialize a single rule to a PSCustomObject ----------------------
function Export-PolicyRule {
    param($Rule)
    # Capability-based rule
    if ($Rule.PSObject.Properties['Capability'] -and $Rule.Capability) {
        $val     = $Rule.Value
        $valType = $val.GetType().Name
        # Range value — detected by presence of Minimum/Maximum properties
        if ($val.PSObject.Properties['Minimum'] -and $val.PSObject.Properties['Maximum']) {
            return [PSCustomObject]@{
                Type           = 'Capability'
                CapabilityId   = [string]$Rule.Capability.Id
                CapabilityName = $Rule.Capability.Name
                ValueType      = 'Range'
                ValueMin       = [string]$val.Minimum
                ValueMax       = [string]$val.Maximum
            }
        }
        return [PSCustomObject]@{
            Type           = 'Capability'
            CapabilityId   = [string]$Rule.Capability.Id
            CapabilityName = $Rule.Capability.Name
            ValueType      = $valType
            Value          = [string]$val
        }
    }
    # Tag-based rule
    if ($Rule.PSObject.Properties['AnyOfTags'] -and $Rule.AnyOfTags) {
        $tags = @($Rule.AnyOfTags | ForEach-Object {
            [PSCustomObject]@{
                Category = if ($_.PSObject.Properties['Category'] -and $_.Category) { $_.Category.Name } else { '' }
                Name     = $_.Name
            }
        })
        return [PSCustomObject]@{ Type = 'Tag'; Tags = $tags }
    }
    return [PSCustomObject]@{ Type = 'Unknown' }
}

# --- Helper: Reconstruct a SpbmRule from serialized data ----------------------
# Takes explicit parameters rather than a closure so it works correctly under
# PS5 StrictMode where script-block variable capture can be unreliable.
function Build-PolicyRule {
    param(
        [PSCustomObject]$RuleData,
        [object[]]$AllCaps,
        $ViConn
    )
    if ($RuleData.Type -eq 'Capability') {
        $cap = $AllCaps | Where-Object { [string]$_.Id -eq $RuleData.CapabilityId } | Select-Object -First 1
        if (-not $cap) {
            $script:RuleSkips++
            Write-Log "  Capability '$($RuleData.CapabilityId)' ($($RuleData.CapabilityName)) not found on this vCenter: rule skipped." -Level WARNING
            return $null
        }
        if ($RuleData.ValueType -eq 'Range') {
            # New-SpbmCapabilityConstraintRange may not exist in all PowerCLI versions;
            # fall back to minimum value with a warning if the cmdlet is unavailable.
            try {
                $range = New-SpbmCapabilityConstraintRange -Minimum $RuleData.ValueMin -Maximum $RuleData.ValueMax -ErrorAction Stop
                return New-SpbmRule -Capability $cap -Value $range -ErrorAction Stop
            } catch {
                $script:RuleSkips++
                Write-Log "  Range constraint not supported in this PowerCLI version: using the minimum value ($($RuleData.ValueMin)) for '$($RuleData.CapabilityName)'." -Level WARNING
                $val = switch -Regex ($RuleData.ValueMin) {
                    '^\d+$'   { [int]$RuleData.ValueMin }
                    default   { $RuleData.ValueMin }
                }
                return New-SpbmRule -Capability $cap -Value $val -ErrorAction Stop
            }
        }
        $val = switch ($RuleData.ValueType) {
            'Boolean' { [bool]::Parse($RuleData.Value) }
            'Int32'   { [int]$RuleData.Value }
            'Int64'   { [long]$RuleData.Value }
            'Double'  { [double]$RuleData.Value }
            default   { $RuleData.Value }
        }
        return New-SpbmRule -Capability $cap -Value $val -ErrorAction Stop
    }
    if ($RuleData.Type -eq 'Tag') {
        $tags = [System.Collections.Generic.List[object]]::new()
        foreach ($t in @($RuleData.Tags)) {
            $tag = Get-Tag -Server $ViConn -Name $t.Name -ErrorAction SilentlyContinue |
                   Where-Object { $_.Category.Name -eq $t.Category } |
                   Select-Object -First 1
            if ($tag) { $tags.Add($tag) }
            else { $script:RuleSkips++; Write-Log "  Tag '$($t.Category)/$($t.Name)' not found on this vCenter: skipped." -Level WARNING }
        }
        if ($tags.Count -gt 0) {
            return New-SpbmRule -AnyOfTags $tags.ToArray() -Server $ViConn -ErrorAction Stop
        }
        return $null
    }
    $script:RuleSkips++
    Write-Log "  Unknown rule type '$($RuleData.Type)': skipped." -Level WARNING
    return $null
}

# =============================================================================
# EXPORT
# =============================================================================
if ($Mode -eq 'Export') {
    Write-Log '--- EXPORT MODE ---'
    # -FilePath: a folder (existing, or a path without extension), or one .json
    # file when a single policy is exported; the script folder without it.
    # A file name used to be ignored without a word (#6)
    $outFile = $null
    $outDir = if (-not $FilePath) {
        $scriptDir
    } elseif ((Test-Path $FilePath -PathType Container) -or -not [System.IO.Path]::GetExtension($FilePath)) {
        $FilePath
    } elseif ([System.IO.Path]::GetExtension($FilePath) -eq '.json') {
        $outFile = $FilePath
        $parent  = Split-Path -Path $FilePath -Parent
        if ($parent) { $parent } else { (Get-Location).Path }
    } else {
        Write-Log "-FilePath for Export is a folder, or one .json file for a single policy: $FilePath" -Level ERROR
        Disconnect-VIServer -Server $viConn -Confirm:$false -ErrorAction SilentlyContinue
        exit 1
    }
    $all = @(Get-SpbmStoragePolicy -Server $viConn -ErrorAction Stop | Sort-Object Name)
    $items = @($all | ForEach-Object {
        $rsCnt = if ($_.PSObject.Properties['AnyOfRuleSets'] -and $_.AnyOfRuleSets) { @($_.AnyOfRuleSets).Count } else { 0 }
        $ruleCnt = 0
        if ($rsCnt -gt 0) {
            foreach ($rs in @($_.AnyOfRuleSets)) { if ($rs.PSObject.Properties['AllOfRules'] -and $rs.AllOfRules) { $ruleCnt += @($rs.AllOfRules).Count } }
        }
        [pscustomobject]@{ Label = ('{0,-45} ({1} rule set(s), {2} rule(s))' -f $_.Name, $rsCnt, $ruleCnt); Name = $_.Name; Item = $_ }
    })
    $choices = @()
    if ($items.Count -eq 0) {
        Write-Log "No storage policies found on $vCenterServer." -Level WARNING
    } elseif ($PolicyName.Count -gt 0) {
        $choices = @(Select-ItemsByName -Items $items -NameProperty 'Name' -DisplayProperty 'Label' -Patterns $PolicyName -What 'policy')
        if ($choices.Count -eq 0) {
            Write-Log "No policy matches -PolicyName $($PolicyName -join ', '). Policies on this vCenter: $(@($items | ForEach-Object { $_.Name }) -join ', ')" -Level ERROR
            Disconnect-VIServer -Server $viConn -Confirm:$false -ErrorAction SilentlyContinue
            exit 1
        }
    } else {
        $choices = @(Select-MultipleItems -Items $items -DisplayProperty 'Label' -NameProperty 'Name' -Title 'Policies on this vCenter: select the ones to EXPORT')
    }

    if ($outFile -and $choices.Count -gt 1) {
        Write-Log "-FilePath names one file ($outFile), but $($choices.Count) policies are selected. Give a folder instead, or export one policy." -Level ERROR
        Disconnect-VIServer -Server $viConn -Confirm:$false -ErrorAction SilentlyContinue
        exit 1
    }
    if ($choices.Count -gt 0) {
        if (-not (Test-Path -Path $outDir)) { $null = New-Item -ItemType Directory -Path $outDir -Force }
        $exportOk = 0
        $no = 0
        foreach ($choice in $choices) {
            $policy = $choice.Item
            $no++
            Show-Progress -Activity 'Exporting policies' -Index $no -Total $choices.Count -Item $policy.Name
            try {
                # Serialize rule sets
                $exportRuleSets = [System.Collections.Generic.List[object]]::new()
                if ($policy.PSObject.Properties['AnyOfRuleSets'] -and $policy.AnyOfRuleSets) {
                    foreach ($rs in @($policy.AnyOfRuleSets)) {
                        $exportRules = [System.Collections.Generic.List[object]]::new()
                        if ($rs.PSObject.Properties['AllOfRules'] -and $rs.AllOfRules) {
                            foreach ($rule in @($rs.AllOfRules)) {
                                $exportRules.Add((Export-PolicyRule $rule))
                            }
                        }
                        $exportRuleSets.Add([PSCustomObject]@{ Rules = $exportRules.ToArray() })
                    }
                }

                # Serialize common rules
                $exportCommon = [System.Collections.Generic.List[object]]::new()
                if ($policy.PSObject.Properties['CommonRule'] -and $policy.CommonRule) {
                    foreach ($rule in @($policy.CommonRule)) {
                        $exportCommon.Add((Export-PolicyRule $rule))
                    }
                }

                $export = [PSCustomObject]@{
                    ExportedFrom   = $vCenterServer
                    ExportedAt     = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
                    ScriptVersion  = $scriptVersion
                    PolicyName     = $policy.Name
                    Description    = if ($policy.PSObject.Properties['Description'] -and $policy.Description) { $policy.Description } else { '' }
                    RuleSetCount   = $exportRuleSets.Count
                    RuleSets       = $exportRuleSets.ToArray()
                    CommonRules    = $exportCommon.ToArray()
                }

                $safeName = $policy.Name -replace '[^\w\-]', '_'
                $target   = if ($outFile) { $outFile } else { Join-Path $outDir "$safeName.json" }
                $export | ConvertTo-Json -Depth 10 | Out-File -FilePath $target -Encoding UTF8
                Write-Log "Exported '$($policy.Name)', $($exportRuleSets.Count) rule set(s), to: $target" -Level SUCCESS
                $exportOk++
            } catch {
                Add-RunFailure -Action 'Export' -Name $policy.Name -Reason (Get-FailReason $_)
            }
        }
        Complete-Progress
        $exportFail = @($script:RunFailures | Where-Object { $_.Action -eq 'Export' }).Count
        Write-RunSummary -Line "Export complete: $exportOk policy(s) exported, $exportFail failed." -Failed $exportFail -Actions 'Export'
    } elseif ($items.Count -gt 0) {
        Write-Log 'Nothing selected. Skipping export.' -Level WARNING
    }
}

# =============================================================================
# IMPORT
# =============================================================================
if ($Mode -eq 'Import') {
    Write-Log '--- IMPORT MODE ---'
    # -FilePath: a file, a wildcard (every match is imported), or a folder to
    # pick from; the script folder when omitted (as before)
    $files = @()
    if ($FilePath -and (Test-Path $FilePath -PathType Container)) {
        $json = @(Get-ChildItem -Path $FilePath -Filter '*.json' -File | Sort-Object Name)
        if ($json.Count -eq 0) {
            Write-Log "No JSON files found in $FilePath." -Level WARNING
        } elseif ($json.Count -eq 1) {
            Write-Log "Found 1 file: $($json[0].Name)"
            $files = @($json[0])
        } else {
            $fileItems = @($json | ForEach-Object {
                $label = $_.Name
                try {
                    $peek = Get-Content $_.FullName -Raw | ConvertFrom-Json
                    $peekName = if ($peek.PSObject.Properties['PolicyName']) { $peek.PolicyName } else { '?' }
                    $peekInfo = if ($peek.PSObject.Properties['RuleSetCount']) { "$($peek.RuleSetCount) rule set(s)" } else { '?' }
                    $label = '{0,-35} policy: {1,-30} ({2})' -f $_.Name, $peekName, $peekInfo
                } catch { }
                [pscustomobject]@{ Label = $label; Name = $_.Name; Item = $_ }
            })
            $files = @(Select-MultipleItems -Items $fileItems -DisplayProperty 'Label' -NameProperty 'Name' -Title "JSON files in $FilePath`: select the ones to IMPORT" | ForEach-Object { $_.Item })
        }
    } else {
        $files = @(Get-ChildItem -Path $FilePath -File -ErrorAction SilentlyContinue | Sort-Object Name)
        if ($files.Count -eq 0) {
            Write-Log "-FilePath not found: $FilePath" -Level ERROR
            Disconnect-VIServer -Server $viConn -Confirm:$false -ErrorAction SilentlyContinue
            exit 1
        }
    }

    if ($files.Count -eq 0) {
        Write-Log 'No files selected. Skipping import.' -Level WARNING
    } else {
        # Pre-load all capabilities once for matching
        Write-Log "Loading storage capabilities from $vCenterServer ..."
        $allCaps = @(Get-SpbmCapability -Server $viConn -ErrorAction SilentlyContinue)
        Write-Log "$($allCaps.Count) capabilities loaded."
        $script:RuleSkips = 0
        $created = 0; $skipped = 0; $partial = 0; $noRules = 0
        $no = 0
        foreach ($file in $files) {
            $no++
            Show-Progress -Activity 'Importing policies' -Index $no -Total $files.Count -Item $file.Name
            try {
                Write-Log "Reading $($file.Name) ..."
                $import = Get-Content -Path $file.FullName -Raw -ErrorAction Stop | ConvertFrom-Json
                # -NewPolicyName only applies when importing a single file
                $targetName = if ($NewPolicyName -and $files.Count -eq 1) { $NewPolicyName } else { $import.PolicyName }
                Write-Log "Importing '$($import.PolicyName)' as '$targetName' ($($import.RuleSetCount) rule set(s), exported from $($import.ExportedFrom) on $($import.ExportedAt))."

                $existing = Get-SpbmStoragePolicy -Server $viConn -Name $targetName -ErrorAction SilentlyContinue
                if ($existing) {
                    Write-Log "Policy '$targetName' already exists: skipped. Use -NewPolicyName to import it under another name." -Level WARNING
                    $skipped++
                    continue
                }

                $script:RuleSkips = 0
                $ruleSets    = [System.Collections.Generic.List[object]]::new()
                $commonRules = [System.Collections.Generic.List[object]]::new()

                # Build rule sets with Build-PolicyRule (defined at script level).
                # A rule set whose rules were all left out is dropped with a
                # warning: the policy then offers fewer alternatives (#6)
                $rsNo = 0
                foreach ($rsData in @($import.RuleSets)) {
                    $rsNo++
                    $rules = [System.Collections.Generic.List[object]]::new()
                    foreach ($ruleData in @($rsData.Rules)) {
                        $rule = Build-PolicyRule -RuleData $ruleData -AllCaps $allCaps -ViConn $viConn
                        if ($null -ne $rule) { $rules.Add($rule) }
                    }
                    if ($rules.Count -gt 0) {
                        $ruleSets.Add((New-SpbmRuleSet -AllOfRules $rules.ToArray() -ErrorAction Stop))
                    } else {
                        $script:RuleSkips++
                        Write-Log "  Rule set $rsNo of $(@($import.RuleSets).Count): no rule left (see the warnings above), rule set dropped." -Level WARNING
                    }
                }

                # Build common rules
                if ($import.PSObject.Properties['CommonRules'] -and $import.CommonRules) {
                    foreach ($ruleData in @($import.CommonRules)) {
                        $rule = Build-PolicyRule -RuleData $ruleData -AllCaps $allCaps -ViConn $viConn
                        if ($null -ne $rule) { $commonRules.Add($rule) }
                    }
                }

                # Nothing left to create: SPBM would refuse it with "cannot have
                # both CommonRule and AnyOfRuleSets null or empty" (#6). Report it
                # and count it as not created instead of a failure
                if ($ruleSets.Count -eq 0 -and $commonRules.Count -eq 0) {
                    $nc = if ($DryRun) { "[DryRun] '$targetName' would not be created" } else { "'$targetName' not created" }
                    Write-Log "${nc}: no rule is left (see the warnings above). Create the missing tags or capabilities on this vCenter first, then import the file again." -Level WARNING
                    $noRules++
                    continue
                }

                # Create the policy
                $newPolParams = @{
                    Server      = $viConn
                    Name        = $targetName
                    Description = if ($import.PSObject.Properties['Description'] -and $import.Description) { $import.Description } else { '' }
                    ErrorAction = 'Stop'
                }
                if ($ruleSets.Count -gt 0)    { $newPolParams['AnyOfRuleSets'] = $ruleSets.ToArray() }
                if ($commonRules.Count -gt 0)  { $newPolParams['CommonRule']   = $commonRules.ToArray() }

                # The rules above are built locally (nothing written yet), so a
                # dry run shows the same skipped rule parts as a real import
                if ($DryRun) {
                    $leftOut = if ($script:RuleSkips -gt 0) { ", $($script:RuleSkips) rule part(s) left out (see the warnings above)" } else { '' }
                    Write-Log "[DryRun] Would create '$targetName' with $($ruleSets.Count) rule set(s)$(if ($commonRules.Count -gt 0) { " and $($commonRules.Count) common rule(s)" })$leftOut."
                    if ($script:RuleSkips -gt 0) { $partial++ }
                    $created++
                    continue
                }
                $null = New-SpbmStoragePolicy @newPolParams
                if ($script:RuleSkips -gt 0) {
                    Write-Log "'$targetName' created with $($script:RuleSkips) rule part(s) left out (see the warnings above): $($ruleSets.Count) rule set(s) applied." -Level WARNING
                    $partial++
                } else {
                    Write-Log "'$targetName' created: $($ruleSets.Count) rule set(s) applied." -Level SUCCESS
                }
                $created++
            } catch {
                Add-RunFailure -Action 'Import' -Name $file.Name -Reason (Get-FailReason $_)
            }
        }
        Complete-Progress -Id 2
        Complete-Progress
        $importFail = @($script:RunFailures | Where-Object { $_.Action -eq 'Import' }).Count
        $wb = if ($DryRun) { 'would be ' } else { '' }
        $head = if ($DryRun) { 'Dry run complete' } else { 'Import complete' }
        Write-RunSummary -Line "${head}: $created policy(s) ${wb}created ($partial with parts left out), $skipped skipped (already exists), $noRules $(if ($DryRun) { 'would not be created' } else { 'not created' }) (no rule left), $importFail failed." `
            -Failed $importFail -Skipped ($skipped + $partial + $noRules) -Actions 'Import'
        if ($DryRun) { Write-Log 'Dry run: nothing was changed.' -Level WARNING }
    }
}

# --- Disconnect ---------------------------------------------------------------
Disconnect-VIServer -Server $viConn -Confirm:$false -ErrorAction SilentlyContinue
Write-Log "Disconnected from $vCenterServer."
if ($script:RunFailures.Count -gt 0) {
    Write-Log "===== Script finished with $($script:RunFailures.Count) failure(s); see the summary above =====" -Level ERROR
    Write-Host "`n  Log file: $LogFile`n" -ForegroundColor DarkGray
    $script:LogWriter.Dispose()
    exit 1
}
Write-Log '===== Script finished =====' -Level SUCCESS
Write-Host "`n  Log file: $LogFile`n" -ForegroundColor DarkGray
$script:LogWriter.Dispose()
