# Baixa a planilha de chamados do portal Storm (rede corporativa) e manda por email para o SoproRead.
# Roda pelo Agendador de Tarefas a cada 30 min; envia no máximo uma vez por dia, quando o portal responde.
$ErrorActionPreference = 'Stop'
$pasta = Join-Path $env:LOCALAPPDATA 'SoproRead'
$log = Join-Path $pasta 'coleta.log'
function Log($texto) { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $texto" | Add-Content $log }

$hoje = Get-Date -Format 'yyyy-MM-dd'
$marca = Join-Path $pasta 'ultimo_envio.txt'
if ((Test-Path $marca) -and ((Get-Content $marca) -eq $hoje)) { exit 0 }

# Criado pelo instalar.ps1: as senhas ficam cifradas e só este usuário do Windows consegue abrir
$cfg = Import-Clixml (Join-Path $pasta 'config.xml')
$portal = 'http://10.129.251.146/storm'
$login = @{ sistema = 'sopro'; retorno = ''; login = $cfg.Portal.UserName
            senha = $cfg.Portal.GetNetworkCredential().Password; entrar = 'entrar' }
try {
    Invoke-WebRequest "$portal/login.php" -Method Post -Body $login -SessionVariable sessao -UseBasicParsing -TimeoutSec 20 | Out-Null
} catch {
    exit 0  # fora da rede corporativa (home office) ou portal fora do ar: tenta de novo em 30 min
}

$nome = "Chamados_$(Get-Date -Format 'yyyyMMddHHmmss').xls"
$arquivo = Join-Path $pasta $nome
Invoke-WebRequest "$portal/toa_form176_lista.php?excel=S&reg%5B%5D=RS&mes=0-0&STS=0&tipof=0&empf=0" `
    -WebSession $sessao -OutFile $arquivo -UseBasicParsing -TimeoutSec 600
if (-not (Select-String -Path $arquivo -Pattern 'ID Sopro' -SimpleMatch -Quiet)) {
    Remove-Item $arquivo
    Log 'O portal não devolveu a planilha: confira o login e a senha (rode o instalar.ps1 de novo).'
    exit 1
}

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12  # o Gmail exige TLS 1.2
$smtp = New-Object Net.Mail.SmtpClient('smtp.gmail.com', 587)
$smtp.EnableSsl = $true
$smtp.Credentials = $cfg.Gmail.GetNetworkCredential()
$email = New-Object Net.Mail.MailMessage
$email.From = $cfg.Gmail.UserName
$email.To.Add($cfg.Gmail.UserName)
foreach ($copia in $cfg.Copias) { $email.To.Add($copia) }  # ex.: email da empresa
$email.Subject = "SoproRead $nome"  # o app procura este assunto
$email.Body = 'Planilha extraída automaticamente do portal Storm.'
# Compactada: o .xls do portal tem ~10 MB e cresce; em .zip fica ~10x menor, longe dos limites de anexo
$zip = $arquivo -replace '\.xls$', '.zip'
Compress-Archive -Path $arquivo -DestinationPath $zip -Force
$email.Attachments.Add((New-Object Net.Mail.Attachment $zip))
$smtp.Send($email)
$email.Dispose()

$hoje | Set-Content $marca
Remove-Item $zip
Get-ChildItem $pasta -Filter 'Chamados_*.xls' | Where-Object Name -ne $nome | Remove-Item  # guarda só a última
Log "Enviado $nome"
