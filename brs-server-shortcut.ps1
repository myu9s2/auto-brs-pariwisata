param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Start", "Stop")]
    [string]$Action
)

$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonPath = Join-Path $projectRoot ".venv\Scripts\python.exe"
$pidFile = Join-Path $projectRoot ".brs-server.pid"
$stdoutLog = Join-Path $projectRoot ".brs-server.stdout.log"
$stderrLog = Join-Path $projectRoot ".brs-server.stderr.log"
$port = 8000
$configuredPort = if ($env:BRS_PORT) { $env:BRS_PORT } else { $env:PORT }
if ($configuredPort) {
    $parsedPort = 0
    if (-not [int]::TryParse($configuredPort, [ref]$parsedPort) -or $parsedPort -lt 1 -or $parsedPort -gt 65535) {
        Write-Host "Port BRS_PORT/PORT tidak valid: $configuredPort" -ForegroundColor Red
        exit 1
    }
    $port = $parsedPort
}
$serverUrl = "http://127.0.0.1:$port"

function Test-BRSHealth {
    try {
        $health = Invoke-RestMethod -Uri "$serverUrl/api/health" -TimeoutSec 2
        return $health.status -eq "ok"
    } catch {
        return $false
    }
}

function Get-TrackedServer {
    if (-not (Test-Path -LiteralPath $pidFile)) {
        return $null
    }

    $serverProcessId = 0
    $pidText = (Get-Content -LiteralPath $pidFile -Raw).Trim()
    if (-not [int]::TryParse($pidText, [ref]$serverProcessId) -or $serverProcessId -lt 1) {
        Remove-Item -LiteralPath $pidFile
        return $null
    }

    $process = Get-CimInstance -ClassName Win32_Process -Filter "ProcessId = $serverProcessId" -ErrorAction SilentlyContinue
    if (-not $process) {
        Remove-Item -LiteralPath $pidFile
        return $null
    }

    $expectedPython = [IO.Path]::GetFullPath($pythonPath)
    $isOwned = $false
    if ($process.ExecutablePath -and $process.CommandLine -like "*main.py*") {
        $actualPython = [IO.Path]::GetFullPath($process.ExecutablePath)
        $isOwned = $actualPython -ieq $expectedPython
    }

    return [pscustomobject]@{
        Id = $serverProcessId
        IsOwned = $isOwned
    }
}

function Wait-ForBRS([int]$serverProcessId, [int]$timeoutSeconds = 45) {
    for ($attempt = 0; $attempt -lt $timeoutSeconds; $attempt++) {
        if (Test-BRSHealth) {
            return $true
        }
        if (-not (Get-Process -Id $serverProcessId -ErrorAction SilentlyContinue)) {
            return $false
        }
        Start-Sleep -Seconds 1
    }
    return Test-BRSHealth
}

function Open-BRSWebsite {
    Start-Process -FilePath $serverUrl
}

function Show-StartupLogs {
    foreach ($logPath in @($stdoutLog, $stderrLog)) {
        if (Test-Path -LiteralPath $logPath) {
            Get-Content -LiteralPath $logPath -Tail 30
        }
    }
}

Set-Location -LiteralPath $projectRoot

if ($Action -eq "Start") {
    if (Test-BRSHealth) {
        Open-BRSWebsite
        Write-Host "BRS sudah aktif; website dibuka di browser."
        exit 0
    }

    $trackedServer = Get-TrackedServer
    if ($trackedServer -and $trackedServer.IsOwned) {
        if (Wait-ForBRS $trackedServer.Id) {
            Open-BRSWebsite
            Write-Host "Server BRS sudah mulai; website dibuka di browser."
            exit 0
        }
        Write-Host "Server BRS yang dilacak belum siap. Periksa log di folder proyek:" -ForegroundColor Red
        Show-StartupLogs
        exit 1
    }
    if ($trackedServer) {
        Remove-Item -LiteralPath $pidFile
    }

    if (-not (Test-Path -LiteralPath $pythonPath)) {
        Write-Host "Python virtual environment tidak ditemukan: $pythonPath" -ForegroundColor Red
        Write-Host "Buat .venv dan pasang requirements.txt sesuai panduan README."
        exit 1
    }

    Set-Content -LiteralPath $stdoutLog -Value ""
    Set-Content -LiteralPath $stderrLog -Value ""
    $previousPort = $env:PORT
    $env:PORT = "$port"
    try {
        $process = Start-Process `
            -FilePath $pythonPath `
            -ArgumentList "main.py" `
            -WorkingDirectory $projectRoot `
            -WindowStyle Hidden `
            -PassThru `
            -RedirectStandardOutput $stdoutLog `
            -RedirectStandardError $stderrLog
    } finally {
        if ($null -eq $previousPort) {
            Remove-Item Env:PORT -ErrorAction SilentlyContinue
        } else {
            $env:PORT = $previousPort
        }
    }
    Set-Content -LiteralPath $pidFile -Value $process.Id -NoNewline

    if (Wait-ForBRS $process.Id) {
        Open-BRSWebsite
        Write-Host "BRS aktif dan website telah dibuka."
        exit 0
    }

    Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $pidFile -ErrorAction SilentlyContinue
    Write-Host "Server BRS gagal siap. Detail log:" -ForegroundColor Red
    Show-StartupLogs
    exit 1
}

$trackedServer = Get-TrackedServer
if (-not $trackedServer) {
    if (Test-BRSHealth) {
        Write-Host "BRS aktif, tetapi bukan proses yang dijalankan shortcut ini; tidak dihentikan." -ForegroundColor Yellow
        exit 1
    }
    Write-Host "Tidak ada server BRS dari shortcut ini yang sedang berjalan."
    exit 0
}

if (-not $trackedServer.IsOwned) {
    Remove-Item -LiteralPath $pidFile
    Write-Host "PID tidak lagi cocok dengan server BRS; proses tidak dihentikan demi keamanan." -ForegroundColor Yellow
    exit 1
}

Stop-Process -Id $trackedServer.Id -Force
for ($attempt = 0; $attempt -lt 10; $attempt++) {
    if (-not (Get-Process -Id $trackedServer.Id -ErrorAction SilentlyContinue)) {
        break
    }
    Start-Sleep -Milliseconds 300
}
if (Get-Process -Id $trackedServer.Id -ErrorAction SilentlyContinue) {
    Write-Host "Server BRS masih berjalan; coba matikan kembali." -ForegroundColor Red
    exit 1
}
Remove-Item -LiteralPath $pidFile -ErrorAction SilentlyContinue
Write-Host "Server BRS berhasil dihentikan."
