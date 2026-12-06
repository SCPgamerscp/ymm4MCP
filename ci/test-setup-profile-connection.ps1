param(
    [Parameter(Mandatory)][string]$InstalledDir,
    [Parameter(Mandatory)][string]$ClassicConfig,
    [Parameter(Mandatory)][string]$StoreConfig
)
$ErrorActionPreference = 'Stop'
$setup = Join-Path $InstalledDir 'setup.ps1'
$check = Join-Path $InstalledDir 'check_connection.py'
$originalCheck = [IO.File]::ReadAllBytes($check)
$configs = @($ClassicConfig, $StoreConfig)
$originalConfigs = @{}
foreach ($path in $configs) {
    $originalConfigs[$path] = [IO.File]::ReadAllBytes($path)
}
$marker = Join-Path $env:RUNNER_TEMP "ymm4mcp-profile-probes-$([guid]::NewGuid().ToString('N')).txt"

function Write-Profile([string]$path, [string]$base, [string]$token) {
    $data = @{ mcpServers = @{ ymm4 = @{
        command = 'previous.exe'
        args = @('previous.py')
        env = @{ YMM4_API_BASE = $base; YMM4_API_TOKEN = $token }
    } } }
    $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $path -Encoding UTF8
}

try {
    @'
import json
import os
from pathlib import Path

base = os.environ.get("YMM4_API_BASE")
token = os.environ.get("YMM4_API_TOKEN")
if os.environ.get("YMM4_CONNECTION_FILE") is not None:
    raise SystemExit(3)
with Path(os.environ["YMM4MCP_PROFILE_PROBE_LOG"]).open("a", encoding="utf-8") as log:
    log.write(f"{base}\n")
valid = {
    ("http://127.0.0.1:9001/api", "classic-test"),
    ("http://127.0.0.1:9002/api", "store-test"),
}
edited_config = os.environ.get("YMM4MCP_PROFILE_EDIT_DURING_CHECK")
if edited_config and (base, token) == ("http://127.0.0.1:9002/api", "store-test"):
    config_path = Path(edited_config)
    config = json.loads(config_path.read_text(encoding="utf-8-sig"))
    config["theme"] = "changed-during-setup"
    config_path.write_text(json.dumps(config), encoding="utf-8")
raise SystemExit(0 if (base, token) in valid else 1)
'@ | Set-Content -LiteralPath $check -Encoding Ascii
    $env:YMM4MCP_PROFILE_PROBE_LOG = $marker
    $env:YMM4_API_BASE = 'http://127.0.0.1:9999/api'
    $env:YMM4_API_TOKEN = 'terminal-test'
    $env:YMM4_CONNECTION_FILE = Join-Path $env:RUNNER_TEMP 'terminal-only.json'
    Write-Profile $ClassicConfig 'http://127.0.0.1:9001/api' 'classic-test'
    Write-Profile $StoreConfig 'http://127.0.0.1:9002/api' 'store-test'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $setup -ConfigureClaudeDesktop -CheckConnection
    if ($LASTEXITCODE -ne 0) { throw 'Setup did not use the planned Claude profile connections' }
    $probes = @(Get-Content -LiteralPath $marker)
    if (($probes -join ',') -cne 'http://127.0.0.1:9001/api,http://127.0.0.1:9002/api') {
        throw 'Setup must check both profile-specific ports and credentials'
    }

    Write-Profile $ClassicConfig 'http://127.0.0.1:9001/api' 'classic-test'
    Write-Profile $StoreConfig 'http://127.0.0.1:9002/api' 'invalid-store-test'
    $before = @{}
    foreach ($path in $configs) { $before[$path] = [Convert]::ToBase64String([IO.File]::ReadAllBytes($path)) }
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $setup -ConfigureClaudeDesktop -CheckConnection
    if ($LASTEXITCODE -eq 0) { throw 'Setup should reject the failing Store profile' }
    foreach ($path in $configs) {
        if ([Convert]::ToBase64String([IO.File]::ReadAllBytes($path)) -cne $before[$path]) {
            throw 'Setup changed Claude settings before all profile checks passed'
        }
    }

    Write-Profile $ClassicConfig 'http://127.0.0.1:9001/api' 'classic-test'
    Write-Profile $StoreConfig 'http://127.0.0.1:9002/api' 'store-test'
    $unchangedStore = [Convert]::ToBase64String([IO.File]::ReadAllBytes($StoreConfig))
    $env:YMM4MCP_PROFILE_EDIT_DURING_CHECK = $ClassicConfig
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $setup -ConfigureClaudeDesktop -CheckConnection
    if ($LASTEXITCODE -eq 0) { throw 'Setup should reject a profile edited during another profile check' }
    $editedClassic = Get-Content -LiteralPath $ClassicConfig -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($editedClassic.theme -cne 'changed-during-setup' -or
        $editedClassic.mcpServers.ymm4.command -cne 'previous.exe') {
        throw 'Setup overwrote the concurrent edit or changed the classic profile'
    }
    if ([Convert]::ToBase64String([IO.File]::ReadAllBytes($StoreConfig)) -cne $unchangedStore) {
        throw 'Setup partially committed the Store profile after a concurrent edit'
    }
} finally {
    Remove-Item Env:YMM4MCP_PROFILE_EDIT_DURING_CHECK -ErrorAction SilentlyContinue
    [IO.File]::WriteAllBytes($check, $originalCheck)
    foreach ($path in $configs) { [IO.File]::WriteAllBytes($path, $originalConfigs[$path]) }
    Remove-Item -LiteralPath $marker -ErrorAction SilentlyContinue
}
