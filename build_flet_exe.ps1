# Build del ejecutable (Windows) para la UI Flet
# Uso:
#   PowerShell -ExecutionPolicy Bypass -File .\build_flet_exe.ps1

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

$py = Join-Path $root ".venv\Scripts\python.exe"
if (-not (Test-Path $py)) {
  throw "No se encontró el venv en: $py. Crea/activa .venv e instala dependencias."
}

# Dependencias mínimas para empaquetar
& $py -m pip install --upgrade pip pyinstaller

# Usar un workpath en TEMP para evitar bloqueos (WinError 5) sobre .\build\...\localpycs
$workPath = Join-Path $env:TEMP "RecalculoNomina_pyi_work"
if (Test-Path $workPath) {
  try {
    Get-ChildItem $workPath -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object {
      try { $_.Attributes = 'Normal' } catch {}
    }
    Remove-Item $workPath -Recurse -Force -ErrorAction SilentlyContinue
  } catch {
    # Si TEMP está bloqueado por antivirus u otro proceso, continuamos; PyInstaller puede reusar.
  }
}

# Limpieza ligera de dist para asegurar el .exe actualizado
if (Test-Path (Join-Path $root "dist")) {
  try { Remove-Item (Join-Path $root "dist") -Recurse -Force -ErrorAction SilentlyContinue } catch {}
}

# Datos (plantillas/tablas) en la raíz del proyecto
# Nota: el separador de add-data en Windows es ';'
$addData = @(
  "TABLA.xlsx;.",
  "Libro2.xlsx;.",
  "src/view/70-2_7.py;src/view",
  "Calculo_Nomina.xlsx;.",
  "Tabla_CargaSocial.xlsx;.",
  "Tabla_IMSS.xlsx;.",
  "Tabla_IMSSS.xlsx;.",
  "Tabla_Infonavit.xlsx;.",
  "Tabla_Resico.xlsx;.",
  "Tabla_Resico_Anterior.xlsx;.",
  "Tabla_Subsidio.xlsx;.",
  "Tabla_UMA.xlsx;.",
  "Tabla_UMA_Anterior.xlsx;.",
  "Tabla_Umi.xlsx;.",
  "Tabla_Umi_Anterior.xlsx;.",
  "Tabla_UMi.xlsx;.",
  "Tabla_UMI.xlsx;.",
  "TABLA_SUBSIDIO.xlsx;.",
  "TABLA_IMSS.xlsx;.",
  "TABLA_UMA.xlsx;.",
  "TABLA_UMI.xlsx;."
)

$addDataArgs = @()
foreach ($item in $addData) {
  if ($item -and ($item -match "^[^;]+;.+$")) {
    $src = ($item -split ";")[0]
    if (Test-Path (Join-Path $root $src)) {
      $addDataArgs += "--add-data"
      $addDataArgs += $item
    }
  }
}

# Hidden imports comunes (por import dinámico + dependencias nativas)
$hidden = @(
  "fitz",
  "pymupdf",
  "pdfplumber",
  "pandas",
  "numpy",
  "openpyxl",
  "xlsxwriter",
  "flet"
)

$hiddenArgs = @()
foreach ($h in $hidden) {
  $hiddenArgs += "--hidden-import"
  $hiddenArgs += $h
}

# Flet incluye archivos de datos (p.ej. flet/controls/material/icons.json) que
# PyInstaller no siempre detecta; en onefile causa: "No such file ... icons.json".
$collectArgs = @(
  "--collect-data", "flet",
  "--collect-data", "flet_core",
  "--collect-data", "flet_runtime"
)

# --- Flet Desktop runtime (flet.exe + DLLs) ---
# Si no se incluye, en modo onefile puede fallar con:
# "FileNotFoundError: Flet executable not found at ...\flet_desktop\app"
try {
  $fletDesktopPkg = & $py -c "import flet_desktop, pathlib; print(pathlib.Path(flet_desktop.__file__).resolve().parent)"
  $fletDesktopPkg = ($fletDesktopPkg | Out-String).Trim()
  if ($fletDesktopPkg) {
    $fletDesktopApp = Join-Path $fletDesktopPkg "app"
    if (Test-Path $fletDesktopApp) {
      $addDataArgs += "--add-data"
      $addDataArgs += "${fletDesktopApp};flet_desktop/app"
      Write-Host "Incluyendo Flet Desktop runtime: $fletDesktopApp" -ForegroundColor Cyan
    } else {
      Write-Host "Aviso: No se encontró flet_desktop/app en: $fletDesktopPkg" -ForegroundColor Yellow
    }
  }
} catch {
  Write-Host "Aviso: No se pudo localizar flet_desktop para empaquetado: $($_.Exception.Message)" -ForegroundColor Yellow
}

# Compila
& $py -m PyInstaller `
  --noconfirm `
  --clean `
  --name "RecalculoNomina" `
  --onefile `
  --windowed `
  --workpath $workPath `
  --distpath (Join-Path $root "dist") `
  --paths "src" `
  $hiddenArgs `
  $collectArgs `
  $addDataArgs `
  "src\entry_flet.py"

if ($LASTEXITCODE -ne 0) {
  throw "PyInstaller falló con código de salida: $LASTEXITCODE"
}

Write-Host "\nListo. Revisa: .\dist\RecalculoNomina.exe" -ForegroundColor Green
