# 12/19 tubulin results deck: generate, build, finish, export, check.
#   powershell -File mt19_build.ps1 -Compile <compile folder> [-Front]
param([Parameter(Mandatory = $true)][string]$Compile, [switch]$Front)
$ErrorActionPreference = 'Stop'
$env:PYTHONIOENCODING = 'utf-8'
Get-ChildItem Env: | Where-Object { $_.Name -like 'DEC14_*' } | ForEach-Object { Remove-Item "Env:$($_.Name)" }
$PY = 'C:\Users\Upadhyaya_Lab\miniforge3\python.exe'
$REPO = 'K:\FF\Code\Scripts\PPT_image_inserter\examples_and_configs'
$SP = 'C:\Users\Upadhyaya_Lab\AppData\Local\Temp\claude\c73767e316cf55a5\b0257e5e-1bbd-45b3-b239-3fe0f7949e40\scratchpad'
$EXP19 = 'L:\FF\Nucleus_centrosome\ciliobrevin_fixed\12192026_cilioTreatmentJurkats_'
$D = 'K:\FF\PPT\PPT_autogeneration\Fixed Jurkats, Miscellaneous\Centrin2_cilio_20261219\bTub_20261219'
if (-not (Test-Path -LiteralPath $Compile)) { "STOP: compile folder not on disk: $Compile"; exit 1 }
"COMPILE FOLDER: $Compile"
$flag = @(); $tag = ''; $name = 'MT_results_20261219'
if ($Front) { $flag = @('--front'); $tag = '_front'; $name = 'MT_results_20261219_front_part' }
$deck = if ($Front) { "$D\MT, results, 20261219, front part.pptx" } else { "$D\MT, results, 20261219.pptx" }
$cfg = "$REPO\configs\fixed\Jurkats\config_Cilio_MT_12192026_fixed_cells$tag.yaml"
$png = "$EXP19\deck_png_20261221\$name"
"OUTPUT FOLDER: $D"
"DECK: $deck"
"PNG FOLDER: $png"
if (Get-ChildItem -LiteralPath $D -Filter '~$*' -ErrorAction SilentlyContinue) { 'STOP: lock file (deck open in PowerPoint)'; exit 1 }
if (Test-Path -LiteralPath $png) { "STOP: PNG folder exists: $png"; exit 1 }
$env:DEC14_COMPILE_ROOT = $Compile
& $PY "$REPO\make_dec14_results_configs.py" btub --exp 20261219 @flag
if ($LASTEXITCODE -ne 0) { 'STOP: generator failed'; exit 1 }
# batch_insert_images backs the deck up first if it exists (template preservation mode)
& $PY "$REPO\batch_insert_images.py" $cfg
"batch_insert rc=$LASTEXITCODE"
& $PY "$REPO\make_dec14_results_configs.py" btub --exp 20261219 @flag --finish
"finish rc=$LASTEXITCODE"
$mx = New-Object System.Threading.Mutex($false, 'Global\dec14_png_export')
[void]$mx.WaitOne()
try { & $PY "$REPO\export_named.py" $deck $png } finally { $mx.ReleaseMutex() }
& $PY "$REPO\check_mt19_deck.py" $deck $cfg
"check rc=$LASTEXITCODE"
