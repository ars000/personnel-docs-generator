# Builds PersonnelDocs.exe (single file, no console window).
# Run from the project root:  powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

function Invoke-PythonStep {
    param([string]$Label, [string[]]$PythonArgv)
    Write-Host ""
    Write-Host "== $Label =="
    & python @PythonArgv
    if ($LASTEXITCODE -ne 0) {
        throw "Ошибка: $Label (код $LASTEXITCODE)."
    }
}

function Unlock-DistExe {
    $exePath = Join-Path $PSScriptRoot "dist\PersonnelDocs.exe"
    if (-not (Test-Path $exePath)) {
        return
    }
    $running = Get-Process -Name "PersonnelDocs" -ErrorAction SilentlyContinue
    if ($running) {
        Write-Host "Закрываю запущенный PersonnelDocs.exe..."
        $running | Stop-Process -Force
        Start-Sleep -Seconds 2
    }
    try {
        Remove-Item -LiteralPath $exePath -Force -ErrorAction Stop
    } catch {
        throw @"
Не удалось удалить dist\PersonnelDocs.exe (файл занят).
Закройте программу PersonnelDocs, дождитесь антивируса и повторите сборку.
"@
    }
}

Invoke-PythonStep "Зависимости" @("-m", "pip", "install", "-r", "requirements.txt")

# 1. templates_ready\ — в exe; исходники templates\ только локально (не в git)
Write-Host ""
Write-Host "== Шаблоны =="
$srcProc = Join-Path $PSScriptRoot "templates\Согласие на обраб.персон.данных.docx"
$srcDist = Join-Path $PSScriptRoot "templates\Согласие на распростр.перс.дан..docx"
$srcLabor = Join-Path $PSScriptRoot "templates\ТД_трудовой_договор.docx"
$ready = @(
    (Join-Path $PSScriptRoot "templates_ready\consent_processing.docx"),
    (Join-Path $PSScriptRoot "templates_ready\consent_distribution.docx"),
    (Join-Path $PSScriptRoot "templates_ready\labor_contract.docx")
)
$haveAllReady = ($ready | Where-Object { Test-Path -LiteralPath $_ }).Count -eq 3
if ((Test-Path -LiteralPath $srcProc) -and (Test-Path -LiteralPath $srcDist) -and (Test-Path -LiteralPath $srcLabor)) {
    & python "tools\prepare_templates.py"
    if ($LASTEXITCODE -ne 0) { throw "Ошибка: Шаблоны (код $LASTEXITCODE)." }
} elseif ($haveAllReady) {
    Write-Host "  Пропуск prepare_templates.py: нет канонических имён в templates\, используем templates_ready\"
} elseif (Test-Path (Join-Path $PSScriptRoot "dist\PersonnelDocs.exe")) {
    Write-Host "  Восстановление templates_ready\ из dist\PersonnelDocs.exe..."
    & python "tools\extract_templates_from_exe.py"
    if ($LASTEXITCODE -ne 0) { throw "Ошибка: Шаблоны (код $LASTEXITCODE)." }
} else {
    throw @"
Нет шаблонов для сборки.
  • Положите в templates\ три файла с именами как в tools\prepare_templates.py и запустите prepare_templates, или
  • Скопируйте готовые templates_ready\*.docx, или
  • Соберите exe один раз при наличии шаблонов, затем можно извлекать их из dist\PersonnelDocs.exe.
"@
}

Unlock-DistExe

# 2. Build the exe
Invoke-PythonStep "PyInstaller" @(
    "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
    "--name", "PersonnelDocs",
    "--exclude-module", "numpy", "--exclude-module", "PIL", "--exclude-module", "pandas",
    "--exclude-module", "pymupdf", "--exclude-module", "matplotlib",
    "--add-data", "templates_ready;templates_ready",
    "run.py"
)

Write-Host ""
Write-Host "Done: dist\PersonnelDocs.exe"