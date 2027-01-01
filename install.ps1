[CmdletBinding()]
param(
    [switch]$NoHostCheck
)

$ErrorActionPreference = 'Stop'
$env:PYTHONDONTWRITEBYTECODE = '1'
Set-Location -LiteralPath $PSScriptRoot

function Write-Step([string]$Message) {
    Write-Host "`n==> $Message" -ForegroundColor Cyan
}

function Update-SessionPath {
    $machine = [Environment]::GetEnvironmentVariable('Path', 'Machine')
    $user = [Environment]::GetEnvironmentVariable('Path', 'User')
    $parts = @($machine, $user) | Where-Object { $_ }
    if ($parts.Count -gt 0) {
        $env:Path = ($parts -join ';')
    }
}

function Get-PythonExe {
    foreach ($name in @('python', 'python3')) {
        $cmd = Get-Command $name -ErrorAction SilentlyContinue
        if ($cmd -and $cmd.Source -and ($cmd.Source -notmatch 'WindowsApps')) {
            return $cmd.Source
        }
    }

    $py = Get-Command py -ErrorAction SilentlyContinue
    if ($py -and $py.Source) {
        try {
            $exe = & $py.Source -3 -c "import sys; print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $exe -and (Test-Path $exe.Trim())) {
                return $exe.Trim()
            }
        } catch { }
    }

    $roots = @(
        (Join-Path $env:LOCALAPPDATA 'Programs\Python'),
        $env:ProgramFiles,
        ${env:ProgramFiles(x86)}
    )
    foreach ($root in $roots) {
        if (-not $root -or -not (Test-Path $root)) { continue }
        $dirs = Get-ChildItem -LiteralPath $root -Directory -Filter 'Python3*' -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending
        foreach ($dir in $dirs) {
            $candidate = Join-Path $dir.FullName 'python.exe'
            if (Test-Path $candidate) { return $candidate }
        }
        $candidate = Join-Path $root 'python.exe'
        if (Test-Path $candidate) { return $candidate }
    }
    return $null
}

function Test-PythonVersion([string]$Exe) {
    & $Exe -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" 2>$null
    return ($LASTEXITCODE -eq 0)
}

function Install-Python {
    $installed = $false
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if ($winget) {
        Write-Step "Installing Python 3.12 with winget..."
        & winget install --id Python.Python.3.12 --exact --source winget `
            --accept-package-agreements --accept-source-agreements --silent
        if ($LASTEXITCODE -eq 0) {
            Update-SessionPath
            $candidate = Get-PythonExe
            if ($candidate -and (Test-PythonVersion $candidate)) {
                $installed = $true
            }
        }
    }

    if (-not $installed) {
        Write-Step "winget unavailable or failed; downloading the official Python installer..."
        $url = 'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe'
        $installer = Join-Path $env:TEMP 'python-3.12.8-amd64.exe'
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $url -OutFile $installer -UseBasicParsing
        $proc = Start-Process -FilePath $installer -Wait -PassThru -ArgumentList @(
            '/quiet', 'InstallAllUsers=0', 'PrependPath=1',
            'Include_launcher=1', 'Include_test=0'
        )
        if ($proc.ExitCode -notin @(0, 3010)) {
            throw "Python installer failed with exit code $($proc.ExitCode)."
        }
    }
    Update-SessionPath
}

Write-Step "Checking Python 3.10+..."
$python = Get-PythonExe
$needsInstall = (-not $python) -or (-not (Test-PythonVersion $python))
if ($needsInstall) {
    Install-Python
    $python = Get-PythonExe
}

if (-not $python) {
    throw "Python 3.10+ was not found after installation. Install it manually from https://www.python.org/downloads/ and rerun this script."
}
if (-not (Test-PythonVersion $python)) {
    throw "Found Python at $python, but it is older than 3.10. Install Python 3.10+ and rerun this script."
}

Write-Step "Python found"
& $python --version

Write-Step "Installing Python dependencies..."
try {
    & $python -m ensurepip --upgrade 2>$null | Out-Null
} catch { }
& $python -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) {
    Write-Host "pip upgrade failed; continuing with the installed pip." -ForegroundColor Yellow
}

$requirements = Join-Path $PSScriptRoot 'requirements.txt'
& $python -m pip install -r $requirements
if ($LASTEXITCODE -ne 0) {
    Write-Step "Retrying dependency installation for the current user..."
    & $python -m pip install --user -r $requirements
    if ($LASTEXITCODE -ne 0) {
        throw "Dependency installation failed. Run 'python -m pip install -r requirements.txt' manually for details."
    }
}

if (-not $NoHostCheck) {
    Write-Step "Checking Microsoft Office / WPS Office COM..."
    $hostScript = Join-Path $PSScriptRoot 'skills\02-build\engine\office_cli.py'
    if (Test-Path $hostScript) {
        try {
            $hostOut = & $python -B $hostScript hosts --doc-type pptx 2>&1
            $hostOut | ForEach-Object { Write-Host $_ }
            if ($LASTEXITCODE -ne 0) {
                Write-Host "Office/WPS COM was not fully detected. Install Microsoft Office or WPS Office before generating files." -ForegroundColor Yellow
            }
        } catch {
            Write-Host "Office/WPS COM check failed: $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
}

Write-Host "`nInstallation complete." -ForegroundColor Green
Write-Host "Python: $python"
Write-Host "Next: python skills\02-build\engine\office_cli.py engines --doc-type pptx"
