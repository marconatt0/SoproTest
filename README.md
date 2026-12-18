# SoproTest
App para ler relatórios extraídos do Portal de Chamados da Claro

## Planilha automática do portal Storm

O portal Storm só abre na rede corporativa, e o app roda na internet (Streamlit Cloud). Por isso a planilha faz este caminho:

1. **PC na rede corporativa:** a cada 30 min, um script entra no portal e baixa a planilha (regional RS, todos os meses), uma vez por dia.
2. **Gmail:** o script manda a planilha em `.zip`, com o assunto `SoproRead Chamados_AAAAMMDDhhmmss.xls`, para a conta Gmail do app (e, se quiser, uma cópia para outro email).
3. **App:** procura nessa conta o email mais recente com esse assunto mandado por ela mesma, abre o `.zip` e carrega a planilha. O botão de subir arquivo continua funcionando para usar outra planilha.

### 1. Conta Google (uma vez)

Na conta Gmail que vai receber as planilhas:

1. Ative a **verificação em duas etapas** (myaccount.google.com/security). Sem ela o Google não cria senha de app.
2. Em [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords), crie duas senhas de app: **SoproRead PC** e **SoproRead app**. Com uma senha para cada lugar, dá para cancelar uma sem derrubar a outra.

### 2. PC na rede corporativa (uma vez)

1. Baixe o repositório (botão **Code → Download ZIP** no GitHub) e extraia. Só a pasta `coleta/` é necessária.
2. Na pasta `coleta`, abra o PowerShell (digite `powershell` na barra de endereço do Explorador) e rode:

   ```
   powershell -ExecutionPolicy Bypass -File .\instalar.ps1
   ```

3. Informe o login e a senha do Storm, o Gmail com a senha de app **SoproRead PC** e, se quiser, um email para receber cópia.

O instalador guarda as senhas cifradas para o seu usuário do Windows, agenda a tarefa **SoproRead - coleta da planilha** a cada 30 min e já faz a primeira coleta. Não precisa de administrador.

**Quando roda:** com o PC ligado, na rede corporativa e com você logado no Windows. Tela bloqueada (Win+L ou por inatividade) não atrapalha; PC suspenso, desligado ou na tela de login (depois de reiniciar ou sair da conta) não roda. Nos dias sem coleta, o app mostra a última planilha recebida.

**Trocou alguma senha?** Se a senha do Storm mudar, ou se a senha da conta Google mudar (o Google cancela as senhas de app), rode o `instalar.ps1` de novo.

**Registro:** `%LOCALAPPDATA%\SoproRead\coleta.log`, com uma linha "Enviado Chamados_..." a cada envio, ou o motivo da falha.

### 3. Streamlit Cloud

Em **Settings → Secrets** do app:

```toml
[gmail]
usuario = "conta@gmail.com"
senha_app = "a senha de app SoproRead app"
```

Faça depois da primeira coleta, para já existir um email na conta. Sem esses secrets o app funciona como antes, só com o envio manual.

Para rodar no próprio computador, os mesmos secrets vão em `.streamlit/secrets.toml`, que o `.gitignore` deixa fora do GitHub (o repositório é público).

**Mensagens do app:**

| Mensagem | O que fazer |
|---|---|
| 📬 Planilha mais recente do portal: Chamados_... | Tudo certo; a data está no nome do arquivo. |
| Nenhuma planilha do portal no Gmail ainda... | A mensagem diz onde procurou e quais remetentes achou. Confira se o `usuario` dos secrets é a mesma conta que o instalador usa para enviar. |
| Não consegui ler o Gmail: ... | Senha de app errada ou cancelada: crie outra e atualize os secrets. |

**Atenção:** com os secrets configurados, o app mostra os chamados a quem tiver o link.
