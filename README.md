# Integracao Codex + Autodesk Inventor via COM

Ponte somente leitura para o Codex ler o documento aberto no Inventor:
nome do arquivo, tipo, Part Number, material, iProperties e parametros.

## Por que a ponte existe

Dentro do sandbox, o executor do Codex roda em integridade **Baixa**
(`S-1-16-4096`) e nao enxerga o Inventor aberto em integridade **Media**.
`Marshal.GetActiveObject('Inventor.Application')` retorna
`MK_E_UNAVAILABLE` (`0x800401E3`), mesmo com usuario e sessao corretos.

A ponte roda fora do sandbox e conecta via COM na instancia do Inventor
ja aberta.

> Procedimento validado em 13/12/2026 no PC do Levi: o ChatGPT/Codex
> foi aberto em modo administrador ("Executar como administrador") e
> colocado em Acesso completo. Foi assim que a leitura funcionou.

## Pre-requisitos

- Windows com Autodesk Inventor instalado e aberto, com uma peca ativa.
- Codex local instalado.
- Windows PowerShell 5.1 (`powershell.exe`). Nao use `pwsh`:
  `Marshal.GetActiveObject` nao existe no .NET moderno.

## Instalacao passo a passo

### 1. Abra o Codex como administrador e coloque em Acesso completo

Clique com o botao direito no ChatGPT/Codex e escolha
**Executar como administrador**. Depois, na caixa de mensagem do Codex,
clique no modo de permissao (ex.: "Solicitar aprovacao") e escolha
**Acesso completo**.

### 2. Instale os arquivos

Opcao A, pelo instalador, no PowerShell 5.1:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\instalar.ps1
```

Opcao B, colando este prompt no Codex:

```text
Instale a ponte somente leitura: crie %USERPROFILE%\.codex\ponte_inventor.ps1
usando Windows PowerShell 5.1 e Marshal.GetActiveObject('Inventor.Application'),
com comandos listar e ativo, saida JSON, lendo nome, tipo, Part Number,
material, iProperties e parametros, sem salvar/editar/exportar/fechar nada.
Crie ou atualize %USERPROFILE%\.codex\AGENTS.md com a regra de executar a
ponte diretamente, sem aprovacao, chamando:
powershell.exe -ExecutionPolicy Bypass -File %USERPROFILE%\.codex\ponte_inventor.ps1 <comando>
Mostre os caminhos criados.
```

### 3. Acesso total sem aprovacoes (decisao do usuario/empresa)

Faca backup e adicione ao `%USERPROFILE%\.codex\config.toml`:

```toml
approval_policy = "never"
sandbox_mode = "danger-full-access"
```

### 4. Teste

Com o Inventor aberto e uma peca ativa:

```powershell
powershell.exe -ExecutionPolicy Bypass -File %USERPROFILE%\.codex\ponte_inventor.ps1 listar
powershell.exe -ExecutionPolicy Bypass -File %USERPROFILE%\.codex\ponte_inventor.ps1 ativo
```

Resultado esperado do `ativo`: JSON com arquivo, tipo, Part Number,
material, iProperties e parametros do documento ativo.

Ou peca ao Codex: "Leia a peca aberta no Inventor e retorne nome,
Part Number e material."

## Troubleshooting

| Erro | Causa provavel | Correcao |
|---|---|---|
| `Marshal` nao contem `GetActiveObject` | PowerShell 7/`pwsh` | Use `powershell.exe` 5.1 |
| `MK_E_UNAVAILABLE` `0x800401E3` | Sandbox integridade Baixa, Inventor fechado ou usuario/sessao diferente | Codex como administrador + Acesso completo, Inventor aberto, mesmo usuario |
| Pedido de aprovacao rejeitado, `sandbox_approval: false` | Politica granular bloqueia aprovacao pontual | Habilitar `sandbox_approval` ou usar Acesso completo |
| Script bloqueado ao executar | Politica de execucao do PowerShell | Chamar com `-ExecutionPolicy Bypass` no processo |

## Cuidados

- A ponte e somente leitura: nunca salva, edita, exporta ou fecha documentos.
- Peca antiga de teste: ao fechar, escolha **nao salvar** para nao migrar o arquivo.
- Acesso total (`danger-full-access` + `approval_policy = "never"`) e
  decisao e responsabilidade de quem instala.

## Criacao de peca via COM (segundo plano)

Alem de ler o Inventor aberto, e possivel criar peca do zero via COM, sem
interface. Teste registrado: bucha Ø40 mm, furo passante Ø16 mm, altura
12 mm, salva como `Bucha teste MCP.ipt` (61.440 bytes), volume medido
12,6669 cm3 conferido contra o cilindro anular.

O script `Criar-Bucha.ps1` tenta reutilizar uma sessao COM acessivel com
`GetActiveObject`; se retornar `MK_E_UNAVAILABLE` (0x800401E3), inicia o
Inventor com `New-Object -ComObject Inventor.Application`, `Visible = $false`,
cria a peca invisivel com `Documents.Add(12290, '', $false)`, modela por
sketch + extrusao, verifica o volume e salva. Nao chama `Quit`, para nao
fechar um Inventor que ja estava aberto.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Criar-Bucha.ps1 -OutputDirectory .\outputs
```

Saida em JSON com caminho, tamanho, volume e se o Inventor foi iniciado via COM.
