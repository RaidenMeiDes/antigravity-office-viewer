param(
  [ValidateSet('Install','Uninstall')][string]$Mode='Install',
  [Parameter(ValueFromRemainingArguments=$true)][string[]]$Arguments
)
$ErrorActionPreference = 'Stop'

$candidates = @()
$cmdNode = Get-Command node -CommandType Application -ErrorAction SilentlyContinue
if ($cmdNode) {
  $candidates += $cmdNode.Source
}
$appData = [Environment]::GetFolderPath('ApplicationData')
if ($appData) {
  $candidates += (Join-Path $appData 'Antigravity\bin\agy-node.cmd')
}

$runtime = $null
foreach ($candidate in $candidates) {
  if (-not $candidate -or -not (Test-Path -LiteralPath $candidate)) { continue }
  $ok = & $candidate -p "Number(process.versions.node.split('.')[0])>=22" 2>$null
  if ($LASTEXITCODE -eq 0 -and "$ok".Trim() -eq 'true') {
    $runtime = $candidate
    break
  }
}

if (-not $runtime) {
  throw '未找到可用的 Node.js 22+ 运行环境。请安装 Node.js >= 22，或先安装并启动一次 Antigravity。'
}

$scriptRel = if ($Mode -eq 'Uninstall') { 'scripts\uninstall.mjs' } else { 'scripts\install.mjs' }
& $runtime (Join-Path $PSScriptRoot $scriptRel) @Arguments
exit $LASTEXITCODE
