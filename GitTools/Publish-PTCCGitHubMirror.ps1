<#
.SYNOPSIS
    Publishes the Protecon scripts from the Scripts repo (Forgejo, SHA-256) to one or more GitHub
    repos as clean, filtered snapshots, each with its own include/exclude rules file.

.DESCRIPTION
    The Scripts repo's history holds files that must not go to GitHub (personal scripts, old
    copies, data, embedded credentials), so GitHub never gets the Forgejo history. This script
    publishes a filtered snapshot instead. Forgejo (origin-previous) stays the full working repo.
    Since 3 Dec 2026 GitHub accepts SHA-256 repositories (public preview; the format is chosen
    when the repo is created and cannot be changed), so the publish repo is SHA-256 by default
    (-ObjectFormat sha1 publishes to an older SHA-1 GitHub repo):

      1. Checks the source branch (default main) is committed and equals the Forgejo copy
         (origin-previous/main), so GitHub only ever gets what Forgejo already has.
      2. Lists the files committed on that branch and applies GitHubPublish.rules as committed on
         that branch (last matching rule wins; unmatched files are excluded). Personal scripts, old -backup/-vN copies, data,
         logs and client profiles are excluded by the rules.
      3. Exports the included files from the commit (not the working folder) to a staging folder,
         checks each file's size (-MaxFileMB), scans text files for embedded credentials and
         scans every file path and text file for client terms from the block-terms file
         (-BlockTermsPath, kept in ScriptData, never in the repo). A credential finding stops the
         run (exit 3) unless that path is passed in -AcceptFinding; a client-term finding always
         stops the run (exit 3): fix the file or exclude it in the rules.
      4. Replaces the publish repo's files (a separate repo outside OneDrive, default
         $HOME\GitMirror\Scripts-GitHub) with the snapshot, commits one "Sync from Forgejo" commit
         naming the source commit, and pushes it to GitHub after one confirmation.

    The source repo is never changed (a temporary index is used for the export). GitHub history
    starts fresh with the first sync. Use -Preview to see what would be published without
    touching the mirror. A manifest CSV of every file (included or excluded, rule, size, findings)
    is written to -OutputFolder on every run.

    Targets (from 1.2.0): -Target publishes to a GitHub repo defined in the targets file
    (-TargetsPath, kept in ScriptData): each target names its GitHub URL, rules file, publish-repo
    folder and object format. -Target All publishes every target in the file in turn (one
    confirmation per push); the run exits with the highest exit code of the targets. Without
    -Target the script works as before with -GitHubUrl, -RulesPath, -MirrorPath and -ObjectFormat.
    A rules file can start from another one with '@include <file>' (path relative to the rules
    file); later rules still win, so a rules file can include the shared list and exclude more.

    GitHub main that holds commits this publisher did not make (for example a first commit made in
    GitHub Desktop) is never overwritten silently: the push is refused by GitHub, the run stops
    with exit 2 and says so. -ReplaceRemoteHistory replaces GitHub main with the clean snapshot
    after its own confirmation (force push with lease on the commit that was read, so a change
    made in between is not overwritten). The replaced commits are no longer on main but can stay
    in GitHub's storage until GitHub removes them; deleting and recreating the GitHub repo removes
    them at once.

.PARAMETER RepoPath
    The Scripts repo. Default: $HOME\OneDrive - ProteconTech\Documents\Scripts.

.PARAMETER Branch
    Branch to publish. Default: main.

.PARAMETER SourceRemote
    Forgejo remote the branch must match. Default: origin-previous.

.PARAMETER RulesPath
    Rules file. Default: GitTools\GitHubPublish.rules in -RepoPath.

.PARAMETER MirrorPath
    The publish repo (created on first run with -ObjectFormat). Default:
    $HOME\GitMirror\Scripts-GitHub. Keep it outside OneDrive. An existing publish repo in another
    object format stops the run (rename or remove that folder first).

.PARAMETER ObjectFormat
    Object format of the publish repo and of the GitHub repo: sha256 (default) or sha1. It must
    match the format the GitHub repo was created with.

.PARAMETER GitHubUrl
    GitHub remote URL. Default: https://github.com/sidney-protecon/Scripts.git.

.PARAMETER MaxFileMB
    Largest file allowed (GitHub warns above 50 MB, refuses above 100 MB). Default 50.

.PARAMETER BlockTermsPath
    Block-terms file: one case-insensitive regular expression per line (client names, client
    domains, client server names); # starts a comment. Kept outside the repo because it names
    clients. Default: $HOME\OneDrive - ProteconTech\Documents\ScriptData\GitTools\
    GitHubPublish.blockterms.txt. A missing or empty file stops the run (exit 2).

.PARAMETER AcceptFinding
    Repo paths whose credential-scan findings were reviewed and are acceptable (for example a
    variable that holds a prompt, not a secret). Client-term findings cannot be accepted.

.PARAMETER Preview
    List and scan only: no mirror changes, no commit, no push.

.PARAMETER OutputFolder
    Manifest CSV folder. Default: $HOME\OneDrive - ProteconTech\Documents\ScriptData\GitTools.

.PARAMETER Target
    Name of a target in the targets file, or All for every target. With -Target, the GitHub URL,
    rules file, publish-repo folder and object format come from the targets file; passing
    -GitHubUrl, -RulesPath, -MirrorPath or -ObjectFormat as well stops the run.

.PARAMETER TargetsPath
    Targets file (PowerShell data file with a Targets list; keys Name, GitHubUrl, RulesFile
    relative to -RepoPath, MirrorFolder under $HOME\GitMirror, ObjectFormat). Default:
    $HOME\OneDrive - ProteconTech\Documents\ScriptData\GitTools\GitHubTargets.psd1.

.PARAMETER ReplaceRemoteHistory
    Allows replacing GitHub main when it holds commits this publisher did not make. Asks for its
    own confirmation and pushes with a lease on the GitHub commit that was read.

.PARAMETER Version
    Print the script version and exit.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Preview

    Lists what would be published, runs the size, credential and client-term checks and writes
    the manifest CSV. The mirror and GitHub are not changed.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1"

    Publishes: one "Sync from Forgejo" commit in the publish repo, pushed to GitHub after one
    confirmation. Exit 0 when pushed or already up to date.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Preview -AcceptFinding 'Tools/Example.ps1'

    Preview that accepts a reviewed credential-scan finding in one file.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Target All -Preview

    Previews every target in the targets file (for example the personal repo and the company
    repo), each with its own rules and manifest.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Target All

    Publishes main to every target; run after each merge into main.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Target Company -ReplaceRemoteHistory

    First publish to a GitHub repo that already holds an unrelated commit: replaces its main with
    the clean snapshot after confirmation.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Version

    Prints the script version.

.NOTES
    Script      : Publish-PTCCGitHubMirror.ps1
    Version     : 1.3.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated     : 2026-12-10
    Requires    : Git for Windows (git, Git Credential Manager for the GitHub sign-in), PowerShell 7.

    Changelog:
      1.3.0  2026-12-10  Rules come from the commit being published: a rules file inside the repo
                         (and every '@include' it names) is read with git show from that commit,
                         not from the working folder, so the rules always match the files; a rules
                         file missing from the commit stops the run; uncommitted rule changes give a
                         warning and are not used ('@include' paths in the repo must stay next to or
                         below the rules file). A rules file outside the repo is still read from disk,
                         with a warning. 1.2.0 read the working-folder rules against older committed
                         files, so a preview could select files the committed rules did not list.
      1.2.0  2026-12-10  Publishing targets: -Target <name>|All with -TargetsPath (targets file in
                         ScriptData: GitHub URL, rules file, publish-repo folder, object format per
                         target); one manifest per target (target name in the file name); exit
                         code is the highest of the targets. Rules files accept '@include <file>'
                         (up to 3 levels); the manifest Rule column now names the rules file.
                         GitHub main holding commits not made by this publisher: the rejected push
                         stops with exit 2 and an explanation (was exit 1, 'git push failed');
                         -ReplaceRemoteHistory replaces it after its own confirmation with a
                         force push leased on the commit read; a protected-branch refusal says so.
                         GitHub main is read back after every push and must equal the mirror
                         commit. Invoke-Publish takes BlockTermsPath and ReplaceRemoteHistory as
                         parameters (PSScriptAnalyzer unused-parameter finding cleared).
      1.1.1  2026-12-08  Client-term check: every included file path and text file is scanned
                         against the block-terms file (-BlockTermsPath, regex per line, kept in
                         ScriptData); a hit stops the run (exit 3) and cannot be accepted; a
                         missing or empty block-terms file stops the run (exit 2). #Requires moved
                         below the help block so Get-Help shows the help and examples; more
                         examples.
      1.1.0  2026-12-07  GitHub accepts SHA-256 repositories (public preview since 3 Dec 2026): new
                         -ObjectFormat (default sha256) for the publish repo; an existing publish
                         repo in another format stops the run; a GitHub repo holding commits of the
                         other format stops before the push; a push refused for the hash algorithm
                         says to recreate the GitHub repo in the right format. Rules unchanged.
      1.0.2  2026-12-07  Windows fix: file export failed with 'is not in the cache' because paths
                         piped to git's stdin got a CR at the end of each line; paths now go as
                         arguments in batches, and the mirror commit message is written to a
                         temporary file (no stdin use left).
      1.0.1  2026-12-07  PSScriptAnalyzer clean: Invoke-Publish declares SupportsShouldProcess and
                         takes Branch, SourceRemote, GitHubUrl, MaxFileMB and AcceptFinding as
                         parameters (the push confirmation now uses the function's own
                         ShouldProcess). -WhatIf now runs as -Preview (1.0.0 stopped with exit 1
                         under -WhatIf because the mirror was never created).
      1.0.0  2026-12-07  First release: rules-based snapshot of the committed branch, Forgejo match
                         check, size and credential checks, temporary-index export, SHA-1 mirror
                         repo, one commit per sync naming the source commit, confirmed push,
                         -Preview, manifest CSV.
#>
#Requires -Version 7.2
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console report.')]
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string]$RepoPath = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\Scripts'),

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^[A-Za-z0-9._/-]+$')]
    [string]$Branch = 'main',

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^[A-Za-z0-9._-]+$')]
    [string]$SourceRemote = 'origin-previous',

    [Parameter(ParameterSetName = 'Run')]
    [string]$RulesPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$MirrorPath = (Join-Path $HOME 'GitMirror\Scripts-GitHub'),

    [Parameter(ParameterSetName = 'Run')]
    [ValidateSet('sha256', 'sha1')]
    [string]$ObjectFormat = 'sha256',

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^(https|file)://')]
    [string]$GitHubUrl = 'https://github.com/sidney-protecon/Scripts.git',

    [Parameter(ParameterSetName = 'Run')]
    [ValidateRange(1, 100)]
    [int]$MaxFileMB = 50,

    [Parameter(ParameterSetName = 'Run')]
    [string]$BlockTermsPath = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\ScriptData\GitTools\GitHubPublish.blockterms.txt'),

    [Parameter(ParameterSetName = 'Run')]
    [string[]]$AcceptFinding = @(),

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Preview,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputFolder = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\ScriptData\GitTools'),

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^[A-Za-z0-9_-]+$')]
    [string]$Target,

    [Parameter(ParameterSetName = 'Run')]
    [string]$TargetsPath = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\ScriptData\GitTools\GitHubTargets.psd1'),

    [Parameter(ParameterSetName = 'Run')]
    [switch]$ReplaceRemoteHistory,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.3.0'
if ($WhatIfPreference) { $Preview = [switch]$true }   # -WhatIf behaves as -Preview
$ScriptName = 'Publish-PTCCGitHubMirror'
if ($Version) { "$ScriptName.ps1 v$ScriptVersion"; return }

function Invoke-Git {
    # Runs git; returns stdout lines; throws on a non-zero exit code.
    param([Parameter(Mandatory)][string[]]$Arguments, [switch]$AllowFailure)
    $out = & git @Arguments 2>&1
    $code = $LASTEXITCODE
    $text = @($out | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) { $_.Exception.Message } else { "$_" }
        } | Where-Object { $_ -and $_ -ne 'System.Management.Automation.RemoteException' })
    if ($code -ne 0 -and -not $AllowFailure) {
        throw ("git {0} failed (exit {1}): {2}" -f ($Arguments -join ' '), $code, ($text -join ' | '))
    }
    return , $text
}

function Read-PublishRule {
    # '+ pattern' include, '- pattern' exclude, '@include <file>' reads another rules file in place.
    # With -Commit, RulesRef is a repo path ('GitTools/GitHubPublish.rules') read from that commit,
    # so the rules always match the files being published; without it, RulesRef is a file on disk.
    param([Parameter(Mandatory)][string]$RulesRef, [string]$Commit, [int]$Depth = 0)
    if ($Depth -gt 3) { throw "Rules '@include' nested more than 3 levels deep at $RulesRef" }
    $rules = [System.Collections.Generic.List[object]]::new()
    $name = [System.IO.Path]::GetFileName($RulesRef)
    if ($Commit) {
        $lines = Invoke-Git @('-C', $RepoPath, 'show', ('{0}:{1}' -f $Commit, $RulesRef)) -AllowFailure
        if ($LASTEXITCODE -ne 0) { throw "Rules file $RulesRef is not in the commit being published ($($Commit.Substring(0, 10))). Commit it on this branch first." }
    }
    else { $lines = Get-Content -LiteralPath $RulesRef -Encoding UTF8 }
    $script:RuleFilesRead.Add($RulesRef)
    $n = 0
    foreach ($line in $lines) {
        $n++
        $t = $line.Trim()
        if ($t -eq '' -or $t.StartsWith('#')) { continue }
        if ($t -match '^@include\s+(.+)$') {
            $inc = $Matches[1].Trim()
            if ($Commit) {
                if ([System.IO.Path]::IsPathRooted($inc) -or $inc -match '(^|[\\/])\.\.([\\/]|$)') { throw "Rules file $name line ${n}: '@include' must name a file in the repo next to or below the rules file: $inc" }
                $dir = [System.IO.Path]::GetDirectoryName($RulesRef) -replace '\\', '/'
                $incRef = if ($dir) { '{0}/{1}' -f $dir, ($inc -replace '\\', '/') } else { $inc -replace '\\', '/' }
                foreach ($r in (Read-PublishRule -RulesRef $incRef -Commit $Commit -Depth ($Depth + 1))) { $rules.Add($r) }
            }
            else {
                $incPath = if ([System.IO.Path]::IsPathRooted($inc)) { $inc } else { Join-Path (Split-Path -Parent $RulesRef) $inc }
                if (-not (Test-Path -LiteralPath $incPath -PathType Leaf)) { throw "Rules file $name line ${n}: '@include' file not found: $incPath" }
                foreach ($r in (Read-PublishRule -RulesRef $incPath -Depth ($Depth + 1))) { $rules.Add($r) }
            }
            continue
        }
        if ($t -notmatch '^([+-])\s+(.+)$') { throw "Rules file $name line ${n}: expected '+ pattern', '- pattern' or '@include file', got '$t'" }
        $rules.Add([pscustomobject]@{ Include = ($Matches[1] -eq '+'); Pattern = $Matches[2].Trim(); Line = ('{0} line {1}' -f $name, $n) })
    }
    if ($Depth -eq 0 -and $rules.Count -eq 0) { throw "Rules file has no rules: $RulesRef" }
    return , $rules.ToArray()
}

function Test-PublishPath {
    # Last matching rule wins; no match = excluded. Returns @{Include; Rule}.
    param([string]$RepoRelativePath, [object[]]$Rules)
    $result = [pscustomobject]@{ Include = $false; Rule = '(no rule)' }
    foreach ($r in $Rules) {
        if ($RepoRelativePath -like $r.Pattern) {
            $result = [pscustomobject]@{ Include = $r.Include; Rule = ('{0} {1} ({2})' -f ($(if ($r.Include) { '+' } else { '-' })), $r.Pattern, $r.Line) }
        }
    }
    return $result
}

function Find-CredentialText {
    # Returns short descriptions of lines that look like embedded credentials.
    param([Parameter(Mandatory)][string]$FilePath)
    $patterns = @(
        @{ Name = 'Private key block'; Rx = '-----BEGIN [A-Z ]*PRIVATE KEY-----' },
        @{ Name = 'Password/secret literal'; Rx = '(?i)\b(password|passwd|pwd|secret|client_?secret|api_?key|apikey|token)\b\s*[:=]\s*[''"][^''"$\s]{6,}[''"]' },
        @{ Name = 'ConvertTo-SecureString -AsPlainText literal'; Rx = '(?i)ConvertTo-SecureString\s+(-String\s+)?[''"][^''"]{4,}[''"]\s+-AsPlainText' },
        @{ Name = 'GitHub/Azure style token'; Rx = '\b(ghp_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{30,}|xox[bp]-[A-Za-z0-9-]{20,})\b' }
    )
    $hits = [System.Collections.Generic.List[string]]::new()
    $lineNo = 0
    foreach ($line in [System.IO.File]::ReadLines($FilePath)) {
        $lineNo++
        foreach ($p in $patterns) {
            if ($line -match $p.Rx) { $hits.Add(('{0} at line {1}' -f $p.Name, $lineNo)) }
        }
    }
    return , $hits.ToArray()
}

function Read-BlockTerm {
    # One case-insensitive regex per line; # comments and blank lines skipped.
    param([Parameter(Mandatory)][string]$Path)
    $terms = [System.Collections.Generic.List[object]]::new()
    $n = 0
    foreach ($line in (Get-Content -LiteralPath $Path -Encoding UTF8)) {
        $n++
        $t = $line.Trim()
        if ($t -eq '' -or $t.StartsWith('#')) { continue }
        try { $rx = [regex]::new($t, [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant') }
        catch { throw "Block-terms file line ${n}: not a valid regular expression: $t" }
        $terms.Add([pscustomobject]@{ Pattern = $t; Regex = $rx; Line = $n })
    }
    return , $terms.ToArray()
}

function Find-BlockedTerm {
    # Returns one description per block term found in the path or (for text files) the content.
    param([Parameter(Mandatory)][string]$RepoRelativePath, [string]$FilePath, [Parameter(Mandatory)][object[]]$Terms)
    $hits = [System.Collections.Generic.List[string]]::new()
    foreach ($t in $Terms) {
        if ($t.Regex.IsMatch($RepoRelativePath)) { $hits.Add(("client term '{0}' in the file name" -f $t.Pattern)); continue }
        if (-not $FilePath) { continue }
        $lineNo = 0
        foreach ($line in [System.IO.File]::ReadLines($FilePath)) {
            $lineNo++
            if ($t.Regex.IsMatch($line)) { $hits.Add(("client term '{0}' at line {1}" -f $t.Pattern, $lineNo)); break }
        }
    }
    return , $hits.ToArray()
}

# ---------------------------------------------------------------------------------------------
$git = Get-Command git -CommandType Application -ErrorAction SilentlyContinue
if (-not $git) { throw 'git was not found on PATH.' }
$RepoPath = (Resolve-Path -LiteralPath $RepoPath).ProviderPath
if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false | Out-Null }
$OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

# Publishing runs: one per target (-Target), or the single run described by the parameters.
$runs = [System.Collections.Generic.List[object]]::new()
if ($Target) {
    $conflict = @('GitHubUrl', 'RulesPath', 'MirrorPath', 'ObjectFormat' | Where-Object { $PSBoundParameters.ContainsKey($_) })
    if ($conflict.Count -gt 0) { throw "-Target takes the GitHub URL, rules file, publish-repo folder and object format from $TargetsPath; do not also pass -$($conflict -join ', -')." }
    if (-not (Test-Path -LiteralPath $TargetsPath -PathType Leaf)) { throw "Targets file not found: $TargetsPath" }
    $definitions = @((Import-PowerShellDataFile -LiteralPath $TargetsPath).Targets)
    if ($definitions.Count -eq 0) { throw "Targets file has no Targets: $TargetsPath" }
    $names = @($definitions | ForEach-Object { $_.Name })
    if ($Target -ne 'All') {
        $definitions = @($definitions | Where-Object { $_.Name -eq $Target })
        if ($definitions.Count -eq 0) { throw "Target '$Target' is not in $TargetsPath (targets: $($names -join ', '))." }
    }
    foreach ($d in $definitions) {
        foreach ($key in 'Name', 'GitHubUrl', 'RulesFile', 'MirrorFolder', 'ObjectFormat') {
            if (-not $d.ContainsKey($key) -or [string]::IsNullOrWhiteSpace([string]$d[$key])) { throw "Target '$($d['Name'])' in $TargetsPath has no $key." }
        }
        if ($d.Name -notmatch '^[A-Za-z0-9_-]+$' -or $d.Name -eq 'All') { throw "Target name '$($d.Name)' is not allowed (letters, digits, _ and -; not All)." }
        if ($d.GitHubUrl -notmatch '^(https|file)://') { throw "Target '$($d.Name)': GitHubUrl must start with https:// or file://." }
        if (@('sha256', 'sha1') -notcontains $d.ObjectFormat) { throw "Target '$($d.Name)': ObjectFormat must be sha256 or sha1." }
        if ([System.IO.Path]::IsPathRooted([string]$d.RulesFile)) { throw "Target '$($d.Name)': RulesFile must be relative to the repo ($RepoPath)." }
        $mirror = [string]$d.MirrorFolder
        if (-not [System.IO.Path]::IsPathRooted($mirror)) { $mirror = Join-Path (Join-Path $HOME 'GitMirror') $mirror }
        $runs.Add([pscustomobject]@{
                Name         = [string]$d.Name
                GitHubUrl    = [string]$d.GitHubUrl
                RulesPath    = (Join-Path $RepoPath ([string]$d.RulesFile))
                MirrorPath   = [System.IO.Path]::GetFullPath($mirror)
                ObjectFormat = [string]$d.ObjectFormat
            })
    }
    $dupes = @($runs | Group-Object MirrorPath | Where-Object Count -gt 1)
    if ($dupes.Count -gt 0) { throw "Two targets share the publish-repo folder $($dupes[0].Name); each target needs its own MirrorFolder." }
}
else {
    if (-not $RulesPath) { $RulesPath = Join-Path $RepoPath 'GitTools\GitHubPublish.rules' }
    $runs.Add([pscustomobject]@{ Name = ''; GitHubUrl = $GitHubUrl; RulesPath = $RulesPath; MirrorPath = [System.IO.Path]::GetFullPath($MirrorPath); ObjectFormat = $ObjectFormat })
}
foreach ($run in $runs) {
    if (-not (Test-Path -LiteralPath $run.RulesPath -PathType Leaf)) { throw "Rules file not found: $($run.RulesPath)" }
    if ($run.MirrorPath -like '*OneDrive*') { throw "Keep the publish repo outside OneDrive (got $($run.MirrorPath))." }
}
$script:ExitCode = 0
$script:RuleFilesRead = [System.Collections.Generic.List[string]]::new()

function Invoke-Publish {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory)][string]$Branch,
        [Parameter(Mandatory)][string]$SourceRemote,
        [Parameter(Mandatory)][string]$GitHubUrl,
        [Parameter(Mandatory)][string]$ObjectFormat,
        [Parameter(Mandatory)][int]$MaxFileMB,
        [Parameter(Mandatory)][string]$BlockTermsPath,
        [string[]]$AcceptFinding = @(),
        [switch]$ReplaceRemoteHistory
    )
    Write-Host ("{0} v{1} | Mode: {2}" -f $ScriptName, $ScriptVersion, $(if ($Preview) { 'Preview' } else { 'Publish' }))
    Write-Host "  Source : $RepoPath ($Branch, must match $SourceRemote/$Branch)"
    Write-Host "  Terms  : $BlockTermsPath"
    if (-not (Test-Path -LiteralPath $BlockTermsPath -PathType Leaf)) {
        Write-Warning "Block-terms file not found: $BlockTermsPath. Create it (one client name, domain or server-name pattern per line) before publishing; nothing was checked or published."
        $script:ExitCode = 2
        return
    }
    $blockTerms = Read-BlockTerm -Path $BlockTermsPath
    if ($blockTerms.Count -eq 0) {
        Write-Warning "Block-terms file has no terms: $BlockTermsPath. Nothing was checked or published."
        $script:ExitCode = 2
        return
    }
    Write-Host "  Mirror : $MirrorPath -> $GitHubUrl"

    # 1. Source checks
    $fmt = (Invoke-Git @('-C', $RepoPath, 'rev-parse', '--show-object-format'))[0]
    Invoke-Git @('-C', $RepoPath, 'fetch', $SourceRemote) | Out-Null
    $local = (Invoke-Git @('-C', $RepoPath, 'rev-parse', "refs/heads/$Branch"))[0]
    $remote = (Invoke-Git @('-C', $RepoPath, 'rev-parse', "refs/remotes/$SourceRemote/$Branch"))[0]
    if ($local -ne $remote) {
        Write-Warning "$Branch ($($local.Substring(0,10))) is not the same commit as $SourceRemote/$Branch ($($remote.Substring(0,10))). Push or pull $Branch on Forgejo first; GitHub only gets what Forgejo has."
        $script:ExitCode = 2
        return
    }
    $commitLine = (Invoke-Git @('-C', $RepoPath, 'log', '-1', '--format=%h|%cI|%s', $local))[0]
    $short, $commitDate, $subject = $commitLine -split '\|', 3
    Write-Host ("  Commit : {0} ({1}) {2} [object format {3}]" -f $short, $commitDate, $subject, $fmt)

    # 2. Files and rules
    $script:RuleFilesRead = [System.Collections.Generic.List[string]]::new()
    $repoPrefix = $RepoPath.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar
    if ($RulesPath.StartsWith($repoPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        $rulesRel = $RulesPath.Substring($repoPrefix.Length) -replace '\\', '/'
        $rules = Read-PublishRule -RulesRef $rulesRel -Commit $local
        Write-Host ("  Rules  : {0} as committed in {1}" -f ($script:RuleFilesRead -join ' + '), $short)
        $wtDiff = Invoke-Git (@('-C', $RepoPath, 'diff', '--name-only', $local, '--') + @($script:RuleFilesRead)) -AllowFailure
        if (@($wtDiff).Count -gt 0) {
            Write-Warning ("Uncommitted rule changes are not used: {0} differs from {1}. Commit and push the rules to publish with them." -f ($wtDiff -join ', '), $short)
        }
    }
    else {
        $rules = Read-PublishRule -RulesRef $RulesPath
        Write-Host "  Rules  : $RulesPath"
        Write-Warning "The rules file is outside the repo, so it is read from disk and is not tied to the commit being published."
    }
    $tree = Invoke-Git @('-C', $RepoPath, '-c', 'core.quotePath=false', 'ls-tree', '-r', '-l', $local)
    $files = foreach ($line in $tree) {
        if ($line -notmatch '^(\d+)\s+(\w+)\s+([0-9a-f]+)\s+(-|\d+)\t(.+)$') { continue }
        if ($Matches[2] -ne 'blob') { continue }
        $p = $Matches[5]
        $size = 0L; if ($Matches[4] -ne '-') { $size = [long]$Matches[4] }
        $d = Test-PublishPath -RepoRelativePath $p -Rules $rules
        [pscustomobject]@{ Path = $p; Include = $d.Include; Rule = $d.Rule; SizeKB = [math]::Round($size / 1KB, 1); Bytes = $size; Mode = $Matches[1]; Finding = '' }
    }
    $files = @($files)
    $included = @($files | Where-Object Include)
    Write-Host ("  Files  : {0} in the commit, {1} to publish, {2} excluded" -f $files.Count, $included.Count, ($files.Count - $included.Count))
    if ($included.Count -eq 0) { throw 'No files to publish with these rules.' }
    $links = @($included | Where-Object Mode -eq '120000')
    if ($links.Count -gt 0) { throw "Symbolic links are not published: $($links.Path -join ', ')" }

    # 3. Export to staging from the commit (temporary index: the source repo's index is untouched)
    New-Item -ItemType Directory -Path $staging -Force -WhatIf:$false | Out-Null
    $env:GIT_INDEX_FILE = $tempIndex
    try {
        Invoke-Git @('-C', $RepoPath, 'read-tree', $local) | Out-Null
        $prefix = ($staging.TrimEnd('\', '/') -replace '\\', '/') + '/'
        # Paths go as arguments in batches (piped stdin on Windows adds CR to each line).
        $batch = [System.Collections.Generic.List[string]]::new()
        $batchLength = 0
        foreach ($p in @($included.Path)) {
            $batch.Add($p); $batchLength += $p.Length + 3
            if ($batchLength -ge 6000) {
                Invoke-Git -Arguments (@('-C', $RepoPath, '-c', 'core.autocrlf=false', 'checkout-index', '--force', "--prefix=$prefix", '--') + $batch) | Out-Null
                $batch.Clear(); $batchLength = 0
            }
        }
        if ($batch.Count -gt 0) {
            Invoke-Git -Arguments (@('-C', $RepoPath, '-c', 'core.autocrlf=false', 'checkout-index', '--force', "--prefix=$prefix", '--') + $batch) | Out-Null
        }
    }
    finally { Remove-Item Env:\GIT_INDEX_FILE -ErrorAction SilentlyContinue; Remove-Item -LiteralPath $tempIndex -Force -ErrorAction SilentlyContinue -WhatIf:$false }

    $textExt = @('.ps1', '.psm1', '.psd1', '.py', '.md', '.txt', '.json', '.xml', '.config', '.cmd', '.bat', '.rules', '.gitignore', '.yml', '.yaml', '.ini')
    $blocking = [System.Collections.Generic.List[object]]::new()
    foreach ($f in $included) {
        $full = Join-Path $staging $f.Path
        if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { throw "Export missing: $($f.Path)" }
        if ($f.Bytes -gt ($MaxFileMB * 1MB)) {
            $f.Finding = "Larger than $MaxFileMB MB"
            $blocking.Add($f); continue
        }
        $ext = [System.IO.Path]::GetExtension($f.Path).ToLowerInvariant()
        if ($ext -eq '' -and [System.IO.Path]::GetFileName($f.Path) -eq '.gitignore') { $ext = '.gitignore' }
        $isText = ($textExt -contains $ext)
        $termHits = Find-BlockedTerm -RepoRelativePath $f.Path -FilePath $(if ($isText) { $full } else { '' }) -Terms $blockTerms
        if ($termHits.Count -gt 0) {
            $f.Finding = ($termHits -join '; ')
            $blocking.Add($f); continue
        }
        if ($isText) {
            $hits = Find-CredentialText -FilePath $full
            if ($hits.Count -gt 0) {
                $f.Finding = ($hits -join '; ')
                if ($AcceptFinding -notcontains $f.Path) { $blocking.Add($f) }
            }
        }
    }

    $files | Select-Object Path, Include, Rule, SizeKB, Finding | Export-Csv -LiteralPath $manifestPath -Encoding UTF8 -WhatIf:$false
    Write-Host "  Manifest: $manifestPath"
    $files | Where-Object { -not $_.Include } | Group-Object Rule | Sort-Object Count -Descending |
        ForEach-Object { Write-Host ("    excluded {0,4}  {1}" -f $_.Count, $_.Name) }

    if ($blocking.Count -gt 0) {
        Write-Warning "$($blocking.Count) file(s) need a look before anything is published:"
        $blocking | ForEach-Object { Write-Host ("    {0}: {1}" -f $_.Path, $_.Finding) }
        Write-Host '  Fix the file or move it out of scope in the rules. Reviewed credential findings can be passed to -AcceptFinding; client terms cannot.'
        $script:ExitCode = 3
        return
    }

    if ($Preview) {
        Write-Host ''
        Write-Host '== Would publish =='
        $included | Sort-Object Path | ForEach-Object { Write-Host ("    {0}" -f $_.Path) }
        Write-Host '  Preview: mirror and GitHub not changed.'
        return
    }

    # 4. Publish repo (-ObjectFormat), replace files, commit, push
    if (-not (Test-Path -LiteralPath (Join-Path $MirrorPath '.git'))) {
        New-Item -ItemType Directory -Path $MirrorPath -Force | Out-Null
        Invoke-Git @('init', "--object-format=$ObjectFormat", '-b', 'main', $MirrorPath) | Out-Null
        Invoke-Git @('-C', $MirrorPath, 'config', 'core.autocrlf', 'false') | Out-Null
        foreach ($key in 'user.name', 'user.email') {
            $v = Invoke-Git @('-C', $RepoPath, 'config', '--get', $key) -AllowFailure
            if ($LASTEXITCODE -eq 0 -and $v.Count -gt 0) { Invoke-Git @('-C', $MirrorPath, 'config', $key, $v[0]) | Out-Null }
        }
        Write-Host "  Created publish repo $MirrorPath ($ObjectFormat)"
    }
    $mirrorFormat = (Invoke-Git @('-C', $MirrorPath, 'rev-parse', '--show-object-format'))[0]
    if ($mirrorFormat -ne $ObjectFormat) {
        throw "Publish repo $MirrorPath is $mirrorFormat, not $ObjectFormat. Rename or remove that folder (it holds only published snapshots) and run again."
    }
    $remotes = Invoke-Git @('-C', $MirrorPath, 'remote')
    if ($remotes -notcontains 'github') { Invoke-Git @('-C', $MirrorPath, 'remote', 'add', 'github', $GitHubUrl) | Out-Null }
    else {
        $url = (Invoke-Git @('-C', $MirrorPath, 'remote', 'get-url', 'github'))[0]
        if ($url -ne $GitHubUrl) { throw "Mirror remote 'github' points to $url, not $GitHubUrl." }
    }
    $mirrorBranch = (Invoke-Git @('-C', $MirrorPath, 'symbolic-ref', '--short', 'HEAD'))[0]
    if ($mirrorBranch -ne 'main') { throw "Mirror repo is on '$mirrorBranch', expected main." }

    Get-ChildItem -LiteralPath $MirrorPath -Force | Where-Object Name -ne '.git' | Remove-Item -Recurse -Force
    Get-ChildItem -LiteralPath $staging -Force | Copy-Item -Destination $MirrorPath -Recurse -Force
    Invoke-Git @('-C', $MirrorPath, 'add', '-A') | Out-Null
    Invoke-Git @('-C', $MirrorPath, 'diff', '--cached', '--quiet') -AllowFailure | Out-Null
    $changed = ($LASTEXITCODE -ne 0)
    if ($changed) {
        $msg = @(
            "Sync from Forgejo $Branch $short ($($commitDate))",
            '',
            "Source commit: $local",
            "Source subject: $subject",
            "Files: $($included.Count) published by GitHubPublish.rules (manifest $([System.IO.Path]::GetFileName($manifestPath)))"
        )
        $msgFile = Join-Path ([System.IO.Path]::GetTempPath()) ("ptcc-ghmsg-" + [guid]::NewGuid().ToString('N') + '.txt')
        try {
            [System.IO.File]::WriteAllText($msgFile, (($msg -join "`n") + "`n"), [System.Text.UTF8Encoding]::new($false))
            Invoke-Git -Arguments @('-C', $MirrorPath, 'commit', '-F', $msgFile) | Out-Null
        }
        finally { Remove-Item -LiteralPath $msgFile -Force -ErrorAction SilentlyContinue -WhatIf:$false }
        Write-Host ("  Committed in mirror: {0}" -f (Invoke-Git @('-C', $MirrorPath, 'log', '-1', '--format=%h %s'))[0])
    }
    else { Write-Host '  Mirror already matches this snapshot: nothing to commit.' }

    $ahead = Invoke-Git @('-C', $MirrorPath, 'ls-remote', '--heads', 'github', 'main') -AllowFailure
    $mirrorHead = (Invoke-Git @('-C', $MirrorPath, 'rev-parse', 'HEAD'))[0]
    $remoteHead = ''
    if ($ahead.Count -gt 0 -and $ahead[0] -match '^([0-9a-f]+)\s') { $remoteHead = $Matches[1] }
    if ($remoteHead -eq $mirrorHead) { Write-Host '  GitHub already has this commit.'; return }
    if ($remoteHead -and $remoteHead.Length -ne $mirrorHead.Length) {
        $remoteFormat = if ($remoteHead.Length -eq 64) { 'sha256' } else { 'sha1' }
        throw "GitHub repo $GitHubUrl holds $remoteFormat commits; the publish repo is $ObjectFormat. Use -ObjectFormat $remoteFormat or recreate the GitHub repo as $ObjectFormat."
    }
    if ($PSCmdlet.ShouldProcess($GitHubUrl, "Push main ($($included.Count) files from $short)")) {
        $pushOut = Invoke-Git @('-C', $MirrorPath, 'push', '-u', 'github', 'main') -AllowFailure
        $pushCode = $LASTEXITCODE
        $pushOut | ForEach-Object { Write-Host "    $_" }
        if ($pushCode -ne 0) {
            $pushText = $pushOut -join ' '
            if ($pushText -match 'does not support this repository''s hash algorithm|object-format') {
                throw "GitHub refused the push: the GitHub repo was not created as $ObjectFormat. Recreate it with the $ObjectFormat object format (GitHub web page or REST API), or use -ObjectFormat to match it."
            }
            if ($pushText -match 'GH006|protected branch') {
                throw "GitHub refused the push: main is a protected branch on $GitHubUrl. Ask the repo administrator to allow the push (or recreate the repo empty)."
            }
            if ($pushText -notmatch 'non-fast-forward|fetch first|\[rejected\]') { throw "git push failed (exit $pushCode)." }
            if (-not $ReplaceRemoteHistory) {
                Write-Warning ("GitHub main ({0}) holds commits this publisher did not make (for example a commit made in GitHub Desktop or on the GitHub web page), so it was not overwritten. Check what is there, then rerun with -ReplaceRemoteHistory to replace GitHub main with the clean snapshot." -f $remoteHead.Substring(0, [Math]::Min(10, $remoteHead.Length)))
                $script:ExitCode = 2
                return
            }
            $replaceText = "REPLACE GitHub main $($remoteHead.Substring(0, [Math]::Min(10, $remoteHead.Length))) with $($mirrorHead.Substring(0, 10)); the commits now on GitHub main are dropped from it"
            if (-not $PSCmdlet.ShouldProcess($GitHubUrl, $replaceText)) { Write-Host '  GitHub main not replaced.'; return }
            $pushOut = Invoke-Git @('-C', $MirrorPath, 'push', "--force-with-lease=main:$remoteHead", '-u', 'github', 'main') -AllowFailure
            $pushCode = $LASTEXITCODE
            $pushOut | ForEach-Object { Write-Host "    $_" }
            if ($pushCode -ne 0) {
                if (($pushOut -join ' ') -match 'GH006|protected branch') {
                    throw "GitHub refused the replace: main is a protected branch on $GitHubUrl. Ask the repo administrator to allow force pushes to main for this one push, or to recreate the repo empty."
                }
                throw "Replacing GitHub main failed (exit $pushCode). If GitHub main changed since it was read, nothing was replaced: check it and run again."
            }
            Write-Host '  Replaced GitHub main with the clean snapshot.'
        }
        else { Write-Host '  Pushed to GitHub.' }
        $after = Invoke-Git @('-C', $MirrorPath, 'ls-remote', '--heads', 'github', 'main')
        $afterHead = ''
        if ($after.Count -gt 0 -and $after[0] -match '^([0-9a-f]+)\s') { $afterHead = $Matches[1] }
        if ($afterHead -ne $mirrorHead) { throw "GitHub main reads back as '$afterHead', expected $mirrorHead." }
        Write-Host "  Verified: GitHub main = $($mirrorHead.Substring(0, 10))"
    }
    else { Write-Host '  Not pushed.' }
}

$results = [System.Collections.Generic.List[object]]::new()
foreach ($run in $runs) {
    $script:ExitCode = 0
    $RulesPath = (Resolve-Path -LiteralPath $run.RulesPath).ProviderPath
    $MirrorPath = $run.MirrorPath
    $label = if ($run.Name) { "-$($run.Name)" } else { '' }
    $manifestPath = Join-Path $OutputFolder ("GitHubPublish{0}-{1}-{2}.csv" -f $label, $(if ($Preview) { 'Preview' } else { 'Run' }), $stamp)
    $staging = Join-Path ([System.IO.Path]::GetTempPath()) ("ptcc-ghpub-" + [guid]::NewGuid().ToString('N'))
    $tempIndex = Join-Path ([System.IO.Path]::GetTempPath()) ("ptcc-ghidx-" + [guid]::NewGuid().ToString('N'))
    if ($run.Name) { Write-Host ''; Write-Host "=== Target: $($run.Name) ===" }
    try {
        $publishArgs = @{
            Branch               = $Branch
            SourceRemote         = $SourceRemote
            GitHubUrl            = $run.GitHubUrl
            ObjectFormat         = $run.ObjectFormat
            MaxFileMB            = $MaxFileMB
            AcceptFinding        = $AcceptFinding
            BlockTermsPath       = $BlockTermsPath
            ReplaceRemoteHistory = $ReplaceRemoteHistory
        }
        Invoke-Publish @publishArgs
    }
    catch {
        $script:ExitCode = 1
        Write-Error $_ -ErrorAction Continue
    }
    finally {
        Remove-Item Env:\GIT_INDEX_FILE -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $staging) { Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue -WhatIf:$false }
    }
    $results.Add([pscustomobject]@{ Target = $(if ($run.Name) { $run.Name } else { '(parameters)' }); ExitCode = $script:ExitCode })
}
$script:ExitCode = [int](($results | Measure-Object -Property ExitCode -Maximum).Maximum)
if ($runs.Count -gt 1) {
    Write-Host ''
    Write-Host '== Targets =='
    $results | ForEach-Object { Write-Host ("    {0,-20} exit {1}" -f $_.Target, $_.ExitCode) }
}
Write-Host ("{0} v{1} finished, exit {2}" -f $ScriptName, $ScriptVersion, $script:ExitCode)
exit $script:ExitCode

# End of Script
