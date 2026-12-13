# Inventor aberto

Para qualquer pedido sobre o Autodesk Inventor aberto, execute a ponte
somente leitura diretamente, sem pedir aprovacao (Codex aberto como administrador, em Acesso completo):

```powershell
powershell.exe -ExecutionPolicy Bypass -File %USERPROFILE%\.codex\ponte_inventor.ps1 listar
powershell.exe -ExecutionPolicy Bypass -File %USERPROFILE%\.codex\ponte_inventor.ps1 ativo
```

- Use Windows PowerShell 5.1 (`powershell.exe`), nao `pwsh`.
- A ponte conecta via COM na instancia do Inventor ja aberta.
- Nunca salve, edite, exporte ou feche documentos pela ponte.
- Se falhar, informe a primeira etapa que falhou e o erro/HRESULT exato.
