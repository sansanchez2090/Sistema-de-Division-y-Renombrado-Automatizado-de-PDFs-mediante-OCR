<#
.SYNOPSIS
    Construye CartasPGN.exe (carpeta portable) con PyInstaller.

.DESCRIPTION
    1. Genera el icono a partir del logo.
    2. Compila la app con PyInstaller (empaquetado\CartasPGN.spec).
    3. Copia Tesseract (con español) y Poppler a _internal\vendor, con SOLO las DLL
       que necesitan (empaquetado\dependencias_dll.py).
    4. Deja junto al .exe la plantilla .env.example, el LEEME.txt y el instructivo
       (docs\Instructivo_CartasPGN.pdf, si existe).
    5. Comprime la carpeta en <Salida>\CartasPGN.zip, lista para distribuir.

    Resultado: <Salida>\dist\CartasPGN\CartasPGN.exe y <Salida>\CartasPGN.zip
    Construye FUERA de OneDrive (por defecto %USERPROFILE%\CartasPGN_build).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File empaquetado\construir.ps1
.EXAMPLE
    .\empaquetado\construir.ps1 -Tesseract "D:\Tesseract-OCR" -Poppler "D:\poppler\Library\bin"
#>
param(
    [string]$Salida = (Join-Path $env:USERPROFILE "CartasPGN_build"),
    [string]$Tesseract = "C:\Program Files\Tesseract-OCR",
    [string]$Poppler = ""
)
$ErrorActionPreference = "Stop"
$raiz = Split-Path $PSScriptRoot -Parent
$python = Join-Path $raiz "venv\Scripts\python.exe"
if (-not (Test-Path $python)) { throw "No se encontró el venv: $python" }

if (-not $Poppler) {
    $candidato = Get-ChildItem "C:\Program Files\poppler-*\Library\bin" -Directory -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending | Select-Object -First 1
    if (-not $candidato) { throw "No se encontró Poppler. Indica -Poppler <carpeta bin>." }
    $Poppler = $candidato.FullName
}
if (-not (Test-Path (Join-Path $Tesseract "tesseract.exe"))) { throw "No se encontró tesseract.exe en $Tesseract" }
if (-not (Test-Path (Join-Path $Tesseract "tessdata\spa.traineddata"))) { throw "Tesseract no tiene el idioma español (spa.traineddata)." }
if (-not (Test-Path (Join-Path $Poppler "pdftoppm.exe"))) { throw "No se encontró pdftoppm.exe en $Poppler" }

Write-Host "Tesseract: $Tesseract"
Write-Host "Poppler:   $Poppler"
Write-Host "Salida:    $Salida"
New-Item -ItemType Directory -Force $Salida | Out-Null

# --- 1. icono ------------------------------------------------------------------------
$icono = Join-Path $Salida "CartasPGN.ico"
& $python -c "import sys; from PIL import Image; im=Image.open(sys.argv[1]).convert('RGBA'); s=max(im.size); c=Image.new('RGBA',(s,s),(255,255,255,0)); c.paste(im,((s-im.width)//2,(s-im.height)//2)); c.save(sys.argv[2], sizes=[(16,16),(32,32),(48,48),(64,64),(128,128),(256,256)])" (Join-Path $raiz "logo_procuraduria.jpg") $icono
if ($LASTEXITCODE -ne 0) { throw "No se pudo generar el icono." }

# --- 2. PyInstaller ------------------------------------------------------------------
$env:CARTAS_ICONO = $icono
& $python -m PyInstaller (Join-Path $PSScriptRoot "CartasPGN.spec") --noconfirm --clean `
    --distpath (Join-Path $Salida "dist") --workpath (Join-Path $Salida "work")
if ($LASTEXITCODE -ne 0) { throw "PyInstaller falló (código $LASTEXITCODE)." }
$dist = Join-Path $Salida "dist\CartasPGN"

# --- 3. Tesseract y Poppler (solo lo necesario) ---------------------------------------
$vendor = Join-Path $dist "_internal\vendor"
$copiar = Join-Path $PSScriptRoot "dependencias_dll.py"
$vt = Join-Path $vendor "tesseract"
& $python $copiar $Tesseract $vt "tesseract.exe"
if ($LASTEXITCODE -ne 0) { throw "No se pudo copiar Tesseract." }
$vd = New-Item -ItemType Directory -Force (Join-Path $vt "tessdata")
foreach ($idioma in "spa", "eng") {  # osd (orientación) no se usa
    Copy-Item (Join-Path $Tesseract "tessdata\$idioma.traineddata") $vd
}
Copy-Item (Join-Path $Tesseract "tessdata\configs") $vd -Recurse
Copy-Item (Join-Path $Tesseract "doc\LICENSE") (Join-Path $vt "LICENSE.txt")

$vp = Join-Path $vendor "poppler\bin"
& $python $copiar $Poppler $vp "pdftoppm.exe" "pdfinfo.exe"
if ($LASTEXITCODE -ne 0) { throw "No se pudo copiar Poppler." }
$licPoppler = Join-Path (Split-Path (Split-Path $Poppler -Parent) -Parent) "share\poppler"
Get-ChildItem $licPoppler -Filter "COPYING*" -ErrorAction SilentlyContinue |
    ForEach-Object { Copy-Item $_.FullName (Join-Path $vendor "poppler\$($_.Name).txt") }

# --- 4. extras junto al .exe ---------------------------------------------------------
Copy-Item (Join-Path $raiz ".env.example") (Join-Path $dist ".env.example")
Copy-Item (Join-Path $PSScriptRoot "LEEME.txt") (Join-Path $dist "LEEME.txt")
$instructivo = Join-Path $raiz "docs\Instructivo_CartasPGN.pdf"
if (Test-Path $instructivo) {
    Copy-Item $instructivo (Join-Path $dist "Instructivo_CartasPGN.pdf")
} else {
    Write-Warning "No se encontró $instructivo : el paquete se genera sin instructivo."
}

# --- 5. ZIP para distribuir ----------------------------------------------------------
$zip = Join-Path $Salida "CartasPGN.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Push-Location (Join-Path $Salida "dist")
try { tar.exe -a -c -f $zip CartasPGN } finally { Pop-Location }
if ($LASTEXITCODE -ne 0) { throw "No se pudo crear el ZIP (código $LASTEXITCODE)." }

$mb = [math]::Round(((Get-ChildItem $dist -Recurse -File | Measure-Object Length -Sum).Sum / 1MB), 0)
$mbZip = [math]::Round((Get-Item $zip).Length / 1MB, 0)
Write-Host ""
Write-Host "Listo: $dist\CartasPGN.exe  ($mb MB)" -ForegroundColor Green
Write-Host "ZIP para distribuir: $zip  ($mbZip MB)" -ForegroundColor Green
Write-Host "Prueba rápida: & '$dist\CartasPGN.exe' --diagnostico"
