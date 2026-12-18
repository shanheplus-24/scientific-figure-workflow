[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet('Codex', 'Claude', 'Both')][string]$Client = 'Codex',
    [string]$CodexRoot = $(if ($env:CODEX_HOME) { Join-Path $env:CODEX_HOME 'skills' } else { Join-Path $HOME '.codex\skills' }),
    [string]$ClaudeRoot = $(Join-Path $HOME '.claude\skills')
)
$ErrorActionPreference = 'Stop'
$names = @('vector-ppt-word-pdf', 'nature-figure', 'nature-shared', 'origin-figure')
$roots = @()
if ($Client -ne 'Claude') { $roots += $CodexRoot }
if ($Client -ne 'Codex') { $roots += $ClaudeRoot }
$planned = @{}
foreach ($root in $roots) {
    foreach ($name in $names) {
        $source = Join-Path $PSScriptRoot "skills\$name"
        $dest = [System.IO.Path]::GetFullPath((Join-Path $root $name))
        if (!(Test-Path -LiteralPath (Join-Path $source 'SKILL.md') -PathType Leaf)) { throw "Missing skill in $source" }
        $current = Get-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
        if ($current) {
            if (($current.FullName -eq $source -or $current.Target -contains $source) -and
                (Test-Path -LiteralPath (Join-Path $dest 'SKILL.md') -PathType Leaf)) {
                Write-Output "Already installed: $dest"
                continue
            }
            throw "Existing entry at $dest. Compare it first. No links were created."
        }
        $planned[$dest] = $source
    }
}
foreach ($dest in ($planned.Keys | Sort-Object)) {
    $source = $planned[$dest]
    if ($PSCmdlet.ShouldProcess($dest, "Create junction to $source")) {
        [System.IO.Directory]::CreateDirectory((Split-Path -Parent $dest)) | Out-Null
        New-Item -ItemType Junction -Path $dest -Target $source -ErrorAction Stop | Out-Null
        if (!(Test-Path -LiteralPath (Join-Path $dest 'SKILL.md') -PathType Leaf)) { throw "Verify $dest" }
        Write-Output "Linked $dest"
    }
}
