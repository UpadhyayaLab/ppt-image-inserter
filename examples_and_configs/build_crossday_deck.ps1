# Build one cross-day results deck (make_dec14_results_configs.py CROSSDAY entry) and export its slide PNGs.
# Usage (PowerShell): & 'K:\FF\Code\Scripts\PPT_image_inserter\examples_and_configs\build_crossday_deck.ps1' <key>
#   <key> = a CROSSDAY key: nfat, h3k9me3, h3k27me3_drugs, h3k27me3_dmso, btub
# Run only after the director's DONE for that compile. Stops if the deck is open (lock file). Steps: generator config,
# batch_insert_images, --finish (slide 1 wells and caveats), PNG export under the mutex Global\dec14_png_export,
# then prints the deck's sha256 and the PNG folder.
param([Parameter(Mandatory = $true)][string]$Key)
$ErrorActionPreference = 'Stop'
$env:PYTHONIOENCODING = 'utf-8'
$PY = 'C:\Users\Upadhyaya_Lab\miniforge3\python.exe'
$EC = 'K:\FF\Code\Scripts\PPT_image_inserter\examples_and_configs'
$PNGROOT = 'L:\FF\Nucleus_centrosome\crossday_compilations\tests\deck_png_20261222'
Set-Location 'K:\FF\Code\Scripts\PPT_image_inserter'
$paths = & $PY -X utf8 -B -c "import sys; sys.path.insert(0, r'$EC'); import make_dec14_results_configs as g; print(g.crossday_out('$Key')); print(g.crossday_config('$Key'))"
if ($LASTEXITCODE -or $paths.Count -ne 2) { "STOP: unknown key $Key"; exit 1 }
$deck = $paths[0] -replace '/', '\'
$cfg = $paths[1]
$D = Split-Path $deck
$png = Join-Path $PNGROOT ([IO.Path]::GetFileNameWithoutExtension($deck))
if ((Test-Path $D) -and (Get-ChildItem $D -Filter '~$*' -Force)) { "STOP: lock file in $D (deck open)"; exit 1 }
& $PY -X utf8 -B "$EC\make_dec14_results_configs.py" $Key --crossday
if ($LASTEXITCODE) { "STOP: generator rc=$LASTEXITCODE"; exit 1 }
& $PY -X utf8 -B "$EC\batch_insert_images.py" $cfg
"batch rc=$LASTEXITCODE"
& $PY -X utf8 -B "$EC\make_dec14_results_configs.py" $Key --crossday --finish
"finish rc=$LASTEXITCODE"
$mx = New-Object System.Threading.Mutex($false, 'Global\dec14_png_export')
[void]$mx.WaitOne()
try { & $PY -X utf8 -B "$EC\export_named.py" $deck $png } finally { $mx.ReleaseMutex() }
"DECK $deck"
"SHA $((Get-FileHash $deck -Algorithm SHA256).Hash.ToLower())"
"PNG $png"
