# Bootstrap for Portable MailMiner (Oracle-friendly, no Docker)
# - Creates a venv at repo root (../.venv)
# - Prefers offline install if requirements.lock.txt + wheelhouse/ are present in this folder
# - Falls back to online install using ../requirements.txt
# - Optional guarded pywin32 postinstall (set RUN_PYWIN32_POSTINSTALL=1 to enable)
# - Sanity-checks critical imports (win32com.client, msoffcrypto)
# - Clear messages and proper exit codes
# Usage:
#   1) Right-click this file -> Run with PowerShell (or open PowerShell and run: .\bootstrap.ps1)
#   2) To enable pywin32 postinstall: $env:RUN_PYWIN32_POSTINSTALL=1; .\bootstrap.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Section($msg) {
  Write-Host ""
  Write-Host "==> $msg" -ForegroundColor Cyan
}

function Write-Ok($msg) {
  Write-Host "[OK] $msg" -ForegroundColor Green
}

function Write-Warn($msg) {
  Write-Host "[WARN] $msg" -ForegroundColor Yellow
}

function Write-Err($msg) {
  Write-Host "[ERROR] $msg" -ForegroundColor Red
}

function Get-PythonLauncher {
  $py = Get-Command "py" -ErrorAction SilentlyContinue
  if ($null -ne $py) { return "py -3" }
  $python = Get-Command "python" -ErrorAction SilentlyContinue
  if ($null -ne $python) { return "python" }
  throw "No Python launcher found. Install Python 3.10+ and ensure 'py' or 'python' is on PATH."
}

try {
  Write-Section "Locating folders"
  $BundleDir = $PSScriptRoot
  $RepoRoot  = (Resolve-Path (Join-Path $BundleDir "..")).Path
  $VenvDir   = Join-Path $RepoRoot ".venv"
  $VenvPy    = Join-Path $VenvDir "Scripts\python.exe"
  $ReqTxt    = Join-Path $RepoRoot "requirements.txt"
  $LockTxt   = Join-Path $BundleDir "requirements.lock.txt"
  $WheelDir  = Join-Path $BundleDir "wheelhouse"

  Write-Ok "BundleDir = $BundleDir"
  Write-Ok "RepoRoot  = $RepoRoot"
  Write-Ok "VenvDir   = $VenvDir"

  Write-Section "Ensuring Python is available"
  $PyCmd = Get-PythonLauncher
  Write-Ok "Using Python launcher: $PyCmd"

  Write-Section "Creating virtual environment (if missing)"
  if (-not (Test-Path $VenvPy)) {
    & $PyCmd -m venv $VenvDir
    if ($LASTEXITCODE -ne 0) { throw "venv creation failed (exit $LASTEXITCODE)" }
    Write-Ok "Virtual environment created at $VenvDir"
  } else {
    Write-Ok "Virtual environment already exists"
  }

  Write-Section "Upgrading pip/setuptools/wheel"
  & $VenvPy -m pip install --upgrade pip setuptools wheel
  if ($LASTEXITCODE -ne 0) { throw "pip upgrade failed (exit $LASTEXITCODE)" }
  Write-Ok "pip/setuptools/wheel upgraded"

  Write-Section "Installing dependencies"
  if ((Test-Path $LockTxt) -and (Test-Path $WheelDir)) {
    Write-Ok "Offline-first: using $LockTxt with wheelhouse $WheelDir"
    & $VenvPy -m pip install --no-index --find-links $WheelDir -r $LockTxt
    if ($LASTEXITCODE -ne 0) {
      Write-Warn "Offline install failed (exit $LASTEXITCODE). Falling back to online using requirements.txt if present."
      if (-not (Test-Path $ReqTxt)) { throw "requirements.txt not found at $ReqTxt" }
      & $VenvPy -m pip install -r $ReqTxt
      if ($LASTEXITCODE -ne 0) { throw "Online install failed (exit $LASTEXITCODE)" }
      Write-Ok "Online install complete"
    } else {
      Write-Ok "Offline install complete"
    }
  } else {
    if (-not (Test-Path $ReqTxt)) { throw "requirements.txt not found at $ReqTxt" }
    Write-Ok "Offline artifacts not present; installing online via $ReqTxt"
    & $VenvPy -m pip install -r $ReqTxt
    if ($LASTEXITCODE -ne 0) { throw "Online install failed (exit $LASTEXITCODE)" }
    Write-Ok "Online install complete"
  }

  Write-Section "Optional pywin32 postinstall"
  if ($env:RUN_PYWIN32_POSTINSTALL -eq "1") {
    Write-Ok "RUN_PYWIN32_POSTINSTALL=1 detected; attempting pywin32 postinstall"
    $pyCode = @'
import sys, site, pathlib, subprocess, os
candidates = []
try:
    for p in site.getsitepackages():
        x = pathlib.Path(p) / "pywin32_postinstall.py"
        if x.exists():
            candidates.append(str(x))
except Exception:
    pass
try:
    # Also check purelib paths
    from sysconfig import get_paths
    p = get_paths().get("purelib")
    if p:
        x = pathlib.Path(p) / "pywin32_postinstall.py"
        if x.exists():
            candidates.append(str(x))
except Exception:
    pass

seen = set()
ok = True
for x in candidates:
    if x in seen:
        continue
    seen.add(x)
    try:
        subprocess.check_call([sys.executable, x, "-install", "-quiet"],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception as e:
        ok = False

print("pywin32_postinstall attempted; success=" + str(ok))
sys.exit(0)
'@
    & $VenvPy -c $pyCode
    if ($LASTEXITCODE -ne 0) {
      Write-Warn "pywin32 postinstall step returned code $LASTEXITCODE (continuing)"
    } else {
      Write-Ok "pywin32 postinstall step attempted"
    }
  } else {
    Write-Ok "Skipped (set RUN_PYWIN32_POSTINSTALL=1 to enable)"
  }

  Write-Section "Sanity check: critical imports"
  $sanity = @'
import importlib, sys
mods = ["win32com.client", "msoffcrypto"]
ok = True
for m in mods:
    try:
        importlib.import_module(m)
        print("[SANITY] Import OK:", m)
    except Exception as e:
        print("[SANITY] Import FAILED:", m, "->", e)
        ok = False
sys.exit(0 if ok else 2)
'@
  & $VenvPy -c $sanity
  if ($LASTEXITCODE -ne 0) { throw "Sanity import check failed (exit $LASTEXITCODE)" }
  Write-Ok "Sanity check passed"

  Write-Host ""
  Write-Host "Bootstrap complete." -ForegroundColor Green
  Write-Host "Next steps:" -ForegroundColor Green
  Write-Host "  1) Copy Portable_MailMiner_v1\SAMPLE_config.yaml to repo root as config.yaml (update placeholders)" -ForegroundColor Green
  Write-Host "  2) Copy Portable_MailMiner_v1\SAMPLE_app_config.ini to app\config.ini (update placeholders)" -ForegroundColor Green
  Write-Host "  3) Run: $((Join-Path $VenvDir 'Scripts\python.exe')) process_emails.py" -ForegroundColor Green
  exit 0
}
catch {
  Write-Err $_.Exception.Message
  exit 1
}
