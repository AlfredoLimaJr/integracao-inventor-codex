# Criar-Bucha.ps1 - Cria bucha via COM do Autodesk Inventor, em segundo plano.
# Bucha: diametro externo 40 mm, furo passante 16 mm, altura 12 mm.
# Tenta reutilizar sessao COM acessivel; se GetActiveObject retornar
# MK_E_UNAVAILABLE (0x800401E3), inicia o Inventor via COM com interface oculta.
# Requer Windows PowerShell 5.1 e Inventor instalado/licenciado.
# Uso: powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Criar-Bucha.ps1 -OutputDirectory .\outputs
param(
    [string]$OutputDirectory = (Join-Path (Get-Location) 'outputs'),
    [string]$FileName = 'Bucha teste MCP.ipt'
)
$ErrorActionPreference = 'Stop'
$etapa = 'inicio'
try {
    $etapa = 'preparar destino'
    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }
    $path = Join-Path (Resolve-Path -LiteralPath $OutputDirectory) $FileName
    if (Test-Path -LiteralPath $path) { throw "Arquivo ja existe: $path" }

    $etapa = 'conectar ou iniciar Inventor via COM'
    $app = $null
    $iniciado = $false
    try {
        $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Inventor.Application')
    } catch {
        $app = New-Object -ComObject Inventor.Application
        $iniciado = $true
    }
    $app.Visible = $false

    $etapa = 'criar peca invisivel'
    $part = $null
    try {
        $part = $app.Documents.Add(12290, '', $false)   # 12290 = kPartDocumentObject
        $def = $part.ComponentDefinition
        $sketch = $def.Sketches.Add($def.WorkPlanes.Item(3))
        $center = $app.TransientGeometry.CreatePoint2d(0, 0)
        $outer = $sketch.SketchCircles.AddByCenterRadius($center, 2)    # raio 2 cm = Ø40 mm
        $inner = $sketch.SketchCircles.AddByCenterRadius($center, 0.8)  # raio 0,8 cm = Ø16 mm
        $profile = $sketch.Profiles.AddForSolid()
        $features = $def.Features.ExtrudeFeatures
        $ext = $features.CreateExtrudeDefinition($profile, 20481)       # 20481 = join
        $ext.SetDistanceExtent(1.2, 20993)                              # 1,2 cm = 12 mm
        $feature = $features.Add($ext)

        $etapa = 'verificar volume'
        $volume = $def.MassProperties.Volume
        $esperado = [Math]::PI * (4 - 0.64) * 1.2
        if ([Math]::Abs($volume - $esperado) -gt 0.001) {
            throw "Volume inesperado: $volume (esperado $esperado)"
        }

        $etapa = 'salvar'
        $part.SaveAs($path, $false)
        $item = Get-Item -LiteralPath $path
        [ordered]@{
            ok = $true
            arquivo = $item.FullName
            tamanhoBytes = $item.Length
            volumeCm3 = $volume
            volumeEsperadoCm3 = $esperado
            inventorIniciadoViaCom = $iniciado
        } | ConvertTo-Json -Depth 5
    } finally {
        if ($null -ne $part) { $part.Close($true) }
        # Nao chama Quit: nao fecha um Inventor que ja estava aberto.
    }
} catch {
    [ordered]@{
        ok = $false
        etapa = $etapa
        erro = $_.Exception.Message
    } | ConvertTo-Json -Depth 5
    exit 1
}
