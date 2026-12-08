$ErrorActionPreference = "Stop"

$envBin = $env:SAFU_DOCGEN_BIN
$venvBin = Join-Path $HOME "Projects\safu-docgen\.venv\Scripts\safu-docgen.exe"

if ($envBin -and (Test-Path $envBin)) {
    & $envBin @args
    exit $LASTEXITCODE
}
elseif (Test-Path $venvBin) {
    & $venvBin @args
    exit $LASTEXITCODE
}
elseif (Get-Command safu-docgen -ErrorAction SilentlyContinue) {
    safu-docgen @args
    exit $LASTEXITCODE
}
else {
    Write-Error "Не найден safu-docgen. Установите проект в $HOME\Projects\safu-docgen\.venv или добавьте в PATH."
    exit 1
}
