---
name: inventor-com
description: Trabalhar com o Autodesk Inventor no Windows via COM, sempre em segundo plano. Usar quando o pedido envolver ler o documento aberto no Inventor (arquivo, tipo, Part Number, material, iProperties, parâmetros) ou criar/modelar peça IPT sem abrir interface. Primeiro tenta enxergar o Inventor aberto; se não encontrar, inicia o Inventor via COM oculto.
---

# Inventor via COM — sempre em segundo plano

## Regra principal

Nunca abrir interface gráfica para o usuário, nunca pedir para ele clicar em nada
no Inventor. Todo o trabalho é por Windows PowerShell 5.1 (`powershell.exe`,
nunca `pwsh` — `Marshal.GetActiveObject` não existe no PowerShell 7), com saída
em JSON.

Pré-requisitos do ambiente: Windows com terminal local, Autodesk Inventor
instalado e licenciado, acesso COM na sessão do usuário. Para enxergar o
Inventor aberto, o agente/Codex deve estar fora do sandbox de integridade
Baixa — procedimento validado: aberto como administrador + Acesso completo
(`approval_policy = "never"`, `sandbox_mode = "danger-full-access"`).

## Fluxo de decisão

### 1. Tentar enxergar o Inventor aberto (somente leitura)

```powershell
powershell.exe -ExecutionPolicy Bypass -File "$env:USERPROFILE\.codex\ponte_inventor.ps1" listar
powershell.exe -ExecutionPolicy Bypass -File "$env:USERPROFILE\.codex\ponte_inventor.ps1" ativo
```

- `listar`: documentos abertos (arquivo, caminho, tipo, qual está ativo).
- `ativo`: documento ativo completo (arquivo, tipo, Part Number, material,
  iProperties, parâmetros) em JSON.
- Se a ponte não existir em `%USERPROFILE%\.codex\`, instalar a partir de
  `scripts/ponte_inventor.ps1` deste skill.
- Leitura é somente leitura: nunca salvar, editar, exportar ou fechar
  documentos do Inventor aberto por esta via.

### 2. Se não encontrar o Inventor aberto

Sintomas: `MK_E_UNAVAILABLE` (HRESULT 0x800401E3) em
`Marshal.GetActiveObject('Inventor.Application')` e/ou `Get-Process Inventor`
sem resultado. Isso significa processo restrito (sandbox integridade Baixa,
S-1-16-4096) ou Inventor realmente fechado — não é erro de ProgID se
`[type]::GetTypeFromProgID('Inventor.Application')` retornar `System.__ComObject`.

Não insistir na ponte. Passar para o modo criação em segundo plano:

```powershell
$app = New-Object -ComObject Inventor.Application
$app.Visible = $false
$part = $app.Documents.Add(12290, '', $false)  # 12290 = peça, invisível
```

Modelar por sketch + features, verificar geometricamente (ex.: volume via
`ComponentDefinition.MassProperties.Volume` comparado ao cálculo esperado,
tolerância 0,001 cm³), salvar arquivo NOVO e fechar o documento em `finally`
com `$part.Close($true)`. Nunca chamar `$app.Quit()` — não fechar um Inventor
que já estava aberto. Nunca sobrescrever arquivo existente: se o destino
existir, parar e usar outro nome/pasta.

Exemplo completo e reutilizável: `scripts/Criar-Bucha.ps1` (bucha Ø40 mm,
furo passante Ø16 mm, altura 12 mm; reutiliza sessão COM acessível ou inicia
via COM se der 0x800401E3; saída JSON com caminho, tamanho e volume).

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Criar-Bucha.ps1 -OutputDirectory .\outputs
```

## Diagnóstico rápido

| Sintoma | Causa provável | Ação |
|---|---|---|
| `MK_E_UNAVAILABLE` 0x800401E3 | Sandbox integridade Baixa ou Inventor fechado | Administrador + Acesso completo para ler; ou criar via COM oculto |
| `Get-Process Inventor` vazio com Inventor aberto | Processo restrito não enxerga o Inventor | Mesmo acima; usar como teste de diagnóstico |
| `GetActiveObject` não existe | Rodando em `pwsh` (PowerShell 7) | Usar `powershell.exe` 5.1 |
| Aprovação pontual rejeitada, `sandbox_approval: false` | Política granular bloqueia fora do sandbox | Acesso completo permanente, com autorização do dono da máquina |
| Script bloqueado por política de execução | ExecutionPolicy da máquina | `-ExecutionPolicy Bypass` só naquele processo |
| Material/parâmetros vazios em `ativo` | Documento ativo não é peça | Esperado; ativar uma peça (.ipt) |

## Evidências validadas (13/12/2026)

- Leitura: `nist-ftc-06-part.ipt`, Peça (12290), Part Number
  `INV_nist_ftc_06_asme1_2021_UCS`, material Genérico; `listar` retornou
  1 documento aberto.
- Criação: `Bucha teste MCP.ipt`, 61.440 bytes, volume 12,6669 cm³ conferido;
  reteste com script reutilizável gerou segundo IPT idêntico em tamanho/volume.
- Repositório: github.com/AlfredoLimaJr/integracao-inventor-codex

Detalhes completos em `references/procedimento.md`.
