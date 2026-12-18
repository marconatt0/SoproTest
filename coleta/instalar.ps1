# Rode uma vez (e de novo se trocar alguma senha):
#   powershell -ExecutionPolicy Bypass -File instalar.ps1
# Guarda as senhas cifradas para o seu usuário do Windows e agenda a coleta a cada 30 minutos.
$pasta = Join-Path $env:LOCALAPPDATA 'SoproRead'
New-Item -ItemType Directory -Force $pasta | Out-Null

$portal = Get-Credential -Message 'Login e senha do portal Storm'
$gmail = Get-Credential -Message 'Seu Gmail e a SENHA DE APP do Google (não a senha normal)'
$copias = @(Read-Host 'Email para receber uma cópia, ex.: o da empresa (Enter para pular)') | Where-Object { $_ }
[pscustomobject]@{ Portal = $portal; Gmail = $gmail; Copias = $copias } | Export-Clixml (Join-Path $pasta 'config.xml')
Copy-Item (Join-Path $PSScriptRoot 'baixar_planilha.ps1') $pasta -Force

$acao = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$pasta\baixar_planilha.ps1`""
$gatilho = New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName 'SoproRead - coleta da planilha' -Action $acao -Trigger $gatilho -Force | Out-Null

Write-Host 'Tarefa agendada. Rodando a primeira coleta agora...'
Remove-Item (Join-Path $pasta 'ultimo_envio.txt') -ErrorAction SilentlyContinue
& (Join-Path $pasta 'baixar_planilha.ps1')
Get-Content (Join-Path $pasta 'coleta.log') -Tail 3 -ErrorAction SilentlyContinue
