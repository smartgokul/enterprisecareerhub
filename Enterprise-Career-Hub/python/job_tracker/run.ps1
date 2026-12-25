$ErrorActionPreference = "Stop"

$python = Join-Path $PSScriptRoot ".venv\Scripts\python.exe"
if (-not (Test-Path $python)) {
    $python = "python"
}

& $python (Join-Path $PSScriptRoot "appy.py")
if ($LASTEXITCODE -ne 0) {
    exit $LASTEXITCODE
}
