$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$config = Join-Path $scriptDir "configure-onenote.mjs"

$candidateNodes = @()
if ($env:ONENOTE_CODEX_NODE) {
  $candidateNodes += $env:ONENOTE_CODEX_NODE
}
$candidateNodes += "node.exe"
$candidateNodes += "node"
$candidateNodes += Join-Path $env:USERPROFILE ".cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"

foreach ($candidate in $candidateNodes) {
  try {
    $cmd = Get-Command $candidate -ErrorAction Stop
    & $cmd.Source $config
    exit $LASTEXITCODE
  } catch {
  }
}

Write-Error "Node.js was not found. Set ONENOTE_CODEX_NODE to a node executable path."
exit 1
