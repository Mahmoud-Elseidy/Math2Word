# Build Math2Word.exe (onedir) with PyInstaller.
# Bundles Pandoc, the pix2tex OCR model weights, torch, and drag-drop support.
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot   # the folder this script lives in — portable across machines

pyinstaller --noconfirm --windowed --name Math2Word `
  --distpath "$root\dist" --workpath "$root\build" --specpath "$root" `
  --collect-all pix2tex `
  --collect-all torch `
  --collect-all torchvision `
  --collect-all x_transformers `
  --collect-all timm `
  --collect-all tkinterdnd2 `
  --collect-all pypandoc `
  --collect-all albumentations `
  --collect-data bs4 `
  --hidden-import PIL._tkinter_finder `
  --add-data "$root\repair.py;." `
  --add-data "$root\README.md;." `
  --add-data "$root\GUIDE.html;." `
  "$root\math2word.pyw"

Write-Output "BUILD_DONE exit=$LASTEXITCODE"
