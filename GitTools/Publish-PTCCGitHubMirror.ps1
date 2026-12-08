<#
.SYNOPSIS
    Publishes the Protecon scripts from the Scripts repo (Forgejo, SHA-256) to the GitHub repo
    (SHA-256 by default) as a clean, filtered snapshot, using an include/exclude rules file.

.DESCRIPTION
    The Scripts repo's history holds files that must not go to GitHub (personal scripts, old
    copies, data, embedded credentials), so GitHub never gets the Forgejo history. This script
    publishes a filtered snapshot instead. Forgejo (origin-previous) stays the full working repo.
    Since 3 Dec 2026 GitHub accepts SHA-256 repositories (public preview; the format is chosen
    when the repo is created and cannot be changed), so the publish repo is SHA-256 by default
    (-ObjectFormat sha1 publishes to an older SHA-1 GitHub repo):

      1. Checks the source branch (default main) is committed and equals the Forgejo copy
         (origin-previous/main), so GitHub only ever gets what Forgejo already has.
      2. Lists the files committed on that branch and applies GitHubPublish.rules (last matching
         rule wins; unmatched files are excluded). Personal scripts, old -backup/-vN copies, data,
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
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\GitTools\Publish-PTCCGitHubMirror.ps1" -Version

    Prints the script version.

.NOTES
    Script      : Publish-PTCCGitHubMirror.ps1
    Version     : 1.1.1
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated     : 2026-12-08
    Requires    : Git for Windows (git, Git Credential Manager for the GitHub sign-in), PowerShell 7.

    Changelog:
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

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.1.1'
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
    param([Parameter(Mandatory)][string]$Path)
    $rules = [System.Collections.Generic.List[object]]::new()
    $n = 0
    foreach ($line in (Get-Content -LiteralPath $Path -Encoding UTF8)) {
        $n++
        $t = $line.Trim()
        if ($t -eq '' -or $t.StartsWith('#')) { continue }
        if ($t -notmatch '^([+-])\s+(.+)$') { throw "Rules file line ${n}: expected '+ pattern' or '- pattern', got '$t'" }
        $rules.Add([pscustomobject]@{ Include = ($Matches[1] -eq '+'); Pattern = $Matches[2].Trim(); Line = $n })
    }
    if ($rules.Count -eq 0) { throw "Rules file has no rules: $Path" }
    return , $rules.ToArray()
}

function Test-PublishPath {
    # Last matching rule wins; no match = excluded. Returns @{Include; Rule}.
    param([string]$RepoRelativePath, [object[]]$Rules)
    $result = [pscustomobject]@{ Include = $false; Rule = '(no rule)' }
    foreach ($r in $Rules) {
        if ($RepoRelativePath -like $r.Pattern) {
            $result = [pscustomobject]@{ Include = $r.Include; Rule = ('{0} {1} (line {2})' -f ($(if ($r.Include) { '+' } else { '-' })), $r.Pattern, $r.Line) }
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
if (-not $RulesPath) { $RulesPath = Join-Path $RepoPath 'GitTools\GitHubPublish.rules' }
$RulesPath = (Resolve-Path -LiteralPath $RulesPath).ProviderPath
$MirrorPath = [System.IO.Path]::GetFullPath($MirrorPath)
if ($MirrorPath -like '*OneDrive*') { throw "Keep the mirror outside OneDrive (got $MirrorPath)." }
if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false | Out-Null }
$OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$manifestPath = Join-Path $OutputFolder ("GitHubPublish-{0}-{1}.csv" -f $(if ($Preview) { 'Preview' } else { 'Run' }), $stamp)
$staging = Join-Path ([System.IO.Path]::GetTempPath()) ("ptcc-ghpub-" + [guid]::NewGuid().ToString('N'))
$tempIndex = Join-Path ([System.IO.Path]::GetTempPath()) ("ptcc-ghidx-" + [guid]::NewGuid().ToString('N'))
$script:ExitCode = 0

function Invoke-Publish {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory)][string]$Branch,
        [Parameter(Mandatory)][string]$SourceRemote,
        [Parameter(Mandatory)][string]$GitHubUrl,
        [Parameter(Mandatory)][string]$ObjectFormat,
        [Parameter(Mandatory)][int]$MaxFileMB,
        [string[]]$AcceptFinding = @()
    )
    Write-Host ("{0} v{1} | Mode: {2}" -f $ScriptName, $ScriptVersion, $(if ($Preview) { 'Preview' } else { 'Publish' }))
    Write-Host "  Source : $RepoPath ($Branch, must match $SourceRemote/$Branch)"
    Write-Host "  Rules  : $RulesPath"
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
    $rules = Read-PublishRule -Path $RulesPath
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
            if (($pushOut -join ' ') -match 'does not support this repository''s hash algorithm|object-format') {
                throw "GitHub refused the push: the GitHub repo was not created as $ObjectFormat. Recreate it with the $ObjectFormat object format (GitHub web page or REST API), or use -ObjectFormat to match it."
            }
            throw "git push failed (exit $pushCode)."
        }
        Write-Host '  Pushed to GitHub.'
    }
    else { Write-Host '  Not pushed.' }
}

try {
    $publishArgs = @{
        Branch        = $Branch
        SourceRemote  = $SourceRemote
        GitHubUrl     = $GitHubUrl
        ObjectFormat  = $ObjectFormat
        MaxFileMB     = $MaxFileMB
        AcceptFinding = $AcceptFinding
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
exit $script:ExitCode

# End of Script
