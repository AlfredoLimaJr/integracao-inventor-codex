<#
  Instalador da ponte Inventor <-> Codex.
  Rode no Windows PowerShell 5.1, sem administrador:
  powershell.exe -ExecutionPolicy Bypass -File .\instalar.ps1
#>
$ErrorActionPreference = 'Stop'
$destino = Join-Path $env:USERPROFILE '.codex'
New-Item -ItemType Directory -Force -Path $destino | Out-Null

Copy-Item (Join-Path $PSScriptRoot 'ponte_inventor.ps1') $destino -Force
Copy-Item (Join-Path $PSScriptRoot 'AGENTS.md') $destino -Force

$config = Join-Path $destino 'config.toml'
if (Test-Path $config) {
    $backup = "$config.bak-$(Get-Date -Format yyyyMMddHHmmss)"
    Copy-Item $config $backup
    Write-Host "Backup criado: $backup"
}
Add-Content $config "`napproval_policy = `"never`"`nsandbox_mode = `"danger-full-access`"`n"

Write-Host "Ponte instalada em $destino"
Write-Host "Abra o Inventor com uma peca e teste:"
Write-Host "powershell.exe -ExecutionPolicy Bypass -File $destino\ponte_inventor.ps1 ativo"
