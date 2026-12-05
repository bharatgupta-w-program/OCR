# Optional isolated installation. Your existing GPU Paddle installation already
# passed the CUDA smoke test; run_conversion.ps1 can use it without this setup.
param([switch]$Cpu)
$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$venvFolder = Join-Path $PSScriptRoot '.venv'
if (-not (Test-Path -LiteralPath $venvFolder)) {
    py -3.11 -m venv $venvFolder
    if ($LASTEXITCODE -ne 0) { throw 'Python 3.11 virtual environment creation failed.' }
}
$pythonCommand = Join-Path $venvFolder 'Scripts\python.exe'
& $pythonCommand -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) { throw 'pip update failed.' }
if ($Cpu) {
    & $pythonCommand -m pip install paddlepaddle==3.2.2
} else {
    # CUDA 12.9 build for RTX 50-series (Blackwell). NVIDIA driver required.
    & $pythonCommand -m pip install paddlepaddle-gpu==3.2.2 -i https://www.paddlepaddle.org.cn/packages/stable/cu129/
}
if ($LASTEXITCODE -ne 0) { throw 'Paddle installation failed. Do not install CPU and GPU Paddle together.' }
& $pythonCommand -m pip install -r (Join-Path $PSScriptRoot 'requirements.txt')
if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
& $pythonCommand -c "import paddle; print(paddle.__version__); paddle.utils.run_check()"
if ($LASTEXITCODE -ne 0) { throw 'Paddle verification failed.' }
