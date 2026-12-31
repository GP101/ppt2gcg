$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
foreach ($file in 'GenCG_News.gcg','GenCG_News(hd).gcg','rhwp.exe','seongan_logo.png') {
    if (!(Test-Path -LiteralPath $file -PathType Leaf)) { throw "Missing $file - see README.md" }
}
$python = '.\.buildenv\Scripts\python.exe'
if (!(Test-Path $python)) {
    python -m venv .buildenv
    if ($LASTEXITCODE) { throw 'venv failed' }
}
& $python -m pip install -r requirements.txt
if ($LASTEXITCODE) { throw 'Dependency installation failed' }
foreach ($app in 'ppt','hwp') {
    $opt = if ($app -eq 'ppt') {
        '--exclude-module','notices'
    } else {
        '--exclude-module','convert','--add-binary','rhwp.exe;.'
    }
    $name = $app.ToUpper() + '_to_GCG'
    & $python -m PyInstaller --noconfirm --log-level WARN --onefile --windowed --collect-all tkinterdnd2 --add-data 'seongan_logo.png;.' --add-data 'GenCG_News.gcg;.' --add-data 'GenCG_News(hd).gcg;.' --name $name @opt "${app}_app.py"
    if ($LASTEXITCODE) { throw "$name build failed" }
}

& $python -m PyInstaller --noconfirm --log-level WARN --onefile --windowed --collect-all tkinterdnd2 --collect-all winrt --collect-binaries onnxruntime --collect-all pypdfium2_raw --collect-data pypdfium2 --add-binary 'rhwp.exe;.' --add-data 'seongan_logo.png;.' --add-data 'GenCG_News.gcg;.' --add-data 'GenCG_News(hd).gcg;.' --add-data '개역개정성경.txt;.' --add-data '성경찾기규칙.txt.md;.' --exclude-module notices GenCgTools.py
if ($LASTEXITCODE) { throw 'GenCgTools build failed' }
