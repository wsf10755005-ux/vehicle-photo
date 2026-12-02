$ErrorActionPreference = 'Stop'
$nodeCommand = Get-Command node.exe -ErrorAction SilentlyContinue
$nodeExe = if ($nodeCommand) { $nodeCommand.Source } else { $null }
if (-not $nodeExe) {
    $runtimePackage = Get-AppxPackage -Name 'OpenAI.CodexPrimaryRuntime*' | Sort-Object Version -Descending | Select-Object -First 1
    if ($runtimePackage) {
        $candidate = Join-Path $runtimePackage.InstallLocation 'dependencies\node\bin\node.exe'
        if (Test-Path -LiteralPath $candidate) { $nodeExe = $candidate }
    }
}
if (-not $nodeExe) { throw 'Node.js is required for local preview. The published website needs only a browser.' }
$alreadyRunning = $false
try {
    $reply = Invoke-WebRequest -UseBasicParsing 'http://127.0.0.1:8765/' -TimeoutSec 2
    $alreadyRunning = $reply.Content.Contains('VehiclePhoto') -or $reply.Content.Contains('word-engine.js')
} catch { }
if ($alreadyRunning) { Start-Process 'http://127.0.0.1:8765/'; exit 0 }
Start-Process 'http://127.0.0.1:8765/'
& $nodeExe (Join-Path $PSScriptRoot 'serve.cjs')
exit $LASTEXITCODE
