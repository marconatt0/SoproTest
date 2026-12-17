# SoproTest
App para ler relatórios extraídos do Portal de Chamados da Claro

## Planilha automática do portal Storm

Um script no PC da rede corporativa baixa a planilha (regional RS, todos os meses) uma vez por dia e manda para o Gmail; o app carrega o anexo mais recente depois do código do autenticador.

**No PC** (uma vez): copie a pasta `coleta/` e rode `powershell -ExecutionPolicy Bypass -File instalar.ps1`. Ele pede o login do Storm, o Gmail com a [senha de app do Google](https://myaccount.google.com/apppasswords) e, opcional, o email do canal do Teams; guarda as senhas cifradas para o seu usuário do Windows e agenda a coleta a cada 30 min. O registro fica em `%LOCALAPPDATA%\SoproRead\coleta.log`.

**No Streamlit Cloud** (Settings → Secrets):

```toml
[gmail]
usuario = "seu.email@gmail.com"
senha_app = "a senha de app do Google"
totp_segredo = "o segredo base32 cadastrado no app autenticador"
```

Sem esses secrets o app funciona como antes, só com o envio manual.
