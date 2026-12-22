# 12/19 antibody-well results deck (default H3K27me3): generate, build, finish, export, check.
#   powershell -File h3k19_build.ps1 -Compile <compile folder> [-Marker h3k27me3] [-OutDir <folder>] [-NoExport]
#                                    [-SeedDepth <seed-depth run folder>] [-NameTag <tag>]
# -OutDir: a scratch deck folder (DEC14_OUT_DIR; stand-in tests); the config then gets that folder's name as suffix.
# -SeedDepth: the seed run's deepest (S3) slides, as the 12/14 deck (generator --seed-depth <folder> --s3-only).
# -NameTag: the deck as "<M>, results, 20261219, <tag>.pptx" beside the plain-name one (generator --name-tag); PNGs in
#   "<M>_results_20261219, <tag>"; the config name is unchanged.
param([Parameter(Mandatory = $true)][string]$Compile, [string]$Marker = 'h3k27me3', [string]$OutDir = '',
      [switch]$NoExport, [string]$SeedDepth = '', [string]$NameTag = '')
$ErrorActionPreference = 'Stop'
$env:PYTHONIOENCODING = 'utf-8'
Get-ChildItem Env: | Where-Object { $_.Name -like 'DEC14_*' } | ForEach-Object { Remove-Item "Env:$($_.Name)" }
$PY = 'C:\Users\Upadhyaya_Lab\miniforge3\python.exe'
$REPO = 'K:\FF\Code\Scripts\PPT_image_inserter\examples_and_configs'
$SP = 'C:\Users\Upadhyaya_Lab\AppData\Local\Temp\claude\c73767e316cf55a5\b0257e5e-1bbd-45b3-b239-3fe0f7949e40\scratchpad'
$EXP19 = 'L:\FF\Nucleus_centrosome\ciliobrevin_fixed\12192026_cilioTreatmentJurkats_'
$names = @{ h3k27me3 = 'H3K27me3'; nfat = 'NFAT'; h3k9me3 = 'H3K9me3' }
$M = $names[$Marker]
if (-not $M) { "STOP: marker $Marker not one of $($names.Keys -join ', ')"; exit 1 }
if (-not (Test-Path -LiteralPath $Compile)) { "STOP: compile folder not on disk: $Compile"; exit 1 }
$D = if ($OutDir) { $OutDir } else { "K:\FF\PPT\PPT_autogeneration\Fixed Jurkats, Miscellaneous\Centrin2_cilio_20261219\${M}_20261219" }
$tail = if ($OutDir) { '_' + (Split-Path $OutDir -Leaf) } else { '' }
$nt = if ($NameTag) { ", $NameTag" } else { '' }
$deck = "$D\$M, results, 20261219$nt.pptx"
$cfg = "$REPO\configs\fixed\Jurkats\config_Cilio_${M}_12192026_fixed_cells$tail.yaml"
$png = "$EXP19\deck_png_$(Get-Date -Format yyyyMMdd)\${M}_results_20261219$nt"
"COMPILE FOLDER: $Compile"
"DECK: $deck"
"CONFIG: $cfg"
if (-not $NoExport) { "PNG FOLDER: $png" }
if ((Test-Path -LiteralPath $D) -and (Get-ChildItem -LiteralPath $D -Filter '~$*' -ErrorAction SilentlyContinue)) {
    'STOP: lock file (deck open in PowerPoint)'; exit 1 }
if (-not $NoExport -and (Test-Path -LiteralPath $png)) { "STOP: PNG folder exists: $png"; exit 1 }
$env:DEC14_COMPILE_ROOT = $Compile
if ($OutDir) { $env:DEC14_OUT_DIR = $OutDir }
$tagArgs = @(); if ($NameTag) { $tagArgs = @('--name-tag', $NameTag) }
# NFAT: the 12/14 NFAT results deck's form: transport slides and the one-well correlation scatters
$markArgs = @(); if ($Marker -eq 'nfat') { $markArgs = @('--transport', '--correlations') }   # (an if-expression unrolls a 1-item array)
$seedArgs = @()
if ($SeedDepth) {
    if (-not (Test-Path -LiteralPath $SeedDepth)) { "STOP: seed-depth folder not on disk: $SeedDepth"; exit 1 }
    "SEED-DEPTH FOLDER: $SeedDepth"
    $seedArgs = @('--seed-depth', $SeedDepth, '--s3-only')
}
& $PY "$REPO\make_dec14_results_configs.py" $Marker --exp 20261219 @markArgs @seedArgs @tagArgs
if ($LASTEXITCODE -ne 0) { 'STOP: generator failed'; exit 1 }
& $PY "$REPO\batch_insert_images.py" $cfg
"batch_insert rc=$LASTEXITCODE"
& $PY "$REPO\make_dec14_results_configs.py" $Marker --exp 20261219 --finish @tagArgs
"finish rc=$LASTEXITCODE"
if (-not $NoExport) {
    $mx = New-Object System.Threading.Mutex($false, 'Global\dec14_png_export')
    [void]$mx.WaitOne()
    try { & $PY "$REPO\export_named.py" $deck $png } finally { $mx.ReleaseMutex() }
}
& $PY "$REPO\check_mt19_deck.py" $deck $cfg
"check rc=$LASTEXITCODE"
