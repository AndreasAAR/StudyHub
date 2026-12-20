$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $repoRoot
try {
  $envFile = Join-Path $repoRoot '.env'
  if (Test-Path $envFile) {
    Get-Content $envFile | ForEach-Object {
      if ($_ -match '^\s*([^#=]+?)\s*=\s*(.+?)\s*$') {
        [Environment]::SetEnvironmentVariable($Matches[1], $Matches[2], 'Process')
      }
    }
  }

  $deployId = $env:CLASP_DEPLOYMENT_ID
  if (-not $deployId) {
    throw 'CLASP_DEPLOYMENT_ID is not set (set it in .env or environment).'
  }

  npx @google/clasp push --force
  if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

  npx @google/clasp deploy --deploymentId $deployId --description 'Update StudyHub'
  if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
} finally {
  Pop-Location
}
