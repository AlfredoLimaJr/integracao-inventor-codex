<#
.SYNOPSIS
  Ponte somente leitura entre o Codex e o Autodesk Inventor aberto, via COM.
.DESCRIPTION
  Requer Windows PowerShell 5.1 (powershell.exe), nao pwsh/PowerShell 7:
  Marshal.GetActiveObject nao existe no .NET moderno.
  Conecta na instancia do Inventor ja aberta do mesmo usuario/sessao,
  Procedimento validado: Codex aberto como administrador, em Acesso completo.
  Nunca salva, edita, exporta ou fecha documentos.
.EXAMPLE
  powershell.exe -ExecutionPolicy Bypass -File .\ponte_inventor.ps1 listar
  powershell.exe -ExecutionPolicy Bypass -File .\ponte_inventor.ps1 ativo
#>
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateSet('listar', 'ativo')]
    [string]$Comando
)

$ErrorActionPreference = 'Stop'

try {
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Inventor.Application')
} catch {
    [pscustomobject]@{
        erro = 'Nao foi possivel conectar ao Inventor aberto via COM.'
        detalhe = $_.Exception.Message
        dica = 'Confirme: Inventor aberto, mesmo usuario, Windows PowerShell 5.1, Codex aberto como administrador, em Acesso completo, fora do sandbox de integridade Baixa.'
    } | ConvertTo-Json -Depth 4
    exit 1
}

function Get-Prop($doc, [int]$id) {
    try {
        $set = $doc.PropertySets.Item('{32853F0F-3444-11D1-9E93-0060B03C1CA6}')
        return $set.ItemByPropId($id).Value
    } catch { return $null }
}

switch ($Comando) {
    'listar' {
        $docs = @()
        foreach ($doc in $app.Documents) {
            $docs += [pscustomobject]@{
                arquivo = $doc.DisplayName
                caminho = $doc.FullFileName
                tipo = $doc.DocumentType
            }
        }
        [pscustomobject]@{ documentos_abertos = $docs } | ConvertTo-Json -Depth 5
    }
    'ativo' {
        $doc = $app.ActiveDocument
        if ($null -eq $doc) {
            [pscustomobject]@{ erro = 'Nenhum documento ativo no Inventor.' } | ConvertTo-Json
            exit 1
        }

        $iproperties = @{}
        foreach ($set in $doc.PropertySets) {
            foreach ($prop in $set) {
                try { $iproperties["$($set.Name)/$($prop.Name)"] = [string]$prop.Value } catch {}
            }
        }

        $parametros = @()
        try {
            foreach ($p in $doc.ComponentDefinition.Parameters) {
                $parametros += [pscustomobject]@{
                    nome = $p.Name
                    valor = $p.Value
                    expressao = $p.Expression
                    unidade = $p.Units
                }
            }
        } catch {}

        [pscustomobject]@{
            arquivo = $doc.DisplayName
            caminho = $doc.FullFileName
            tipo_documento = $doc.DocumentType
            part_number = Get-Prop $doc 5
            material = Get-Prop $doc 20
            iproperties = $iproperties
            parametros = $parametros
        } | ConvertTo-Json -Depth 6
    }
}
