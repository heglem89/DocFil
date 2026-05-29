# Deploy do Backend DocFill Online

## Pré-requisitos
- Conta gratuita em https://render.com
- Repositório Git (GitHub/GitLab) com a pasta `backend/` do projeto

## Passo a passo

### 1. Crie um repositório Git
Coloque a pasta `backend/` em um repositório Git e faça push no GitHub.

### 2. Crie o serviço no Render
1. Acesse https://dashboard.render.com → **New → Web Service**
2. Conecte seu repositório GitHub
3. Configure:
   - **Root Directory:** `backend`
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `uvicorn main:app --host 0.0.0.0 --port $PORT`
   - **Instance Type:** Free

### 3. Configure as variáveis de ambiente
No painel do Render, em **Environment**, adicione:

| Variável       | Valor                                      |
|----------------|--------------------------------------------|
| `BASE_URL`     | URL gerada pelo Render (ex: `https://docfill-api.onrender.com`) |
| `SMTP_HOST`    | `smtp-mail.outlook.com`                    |
| `SMTP_PORT`    | `587`                                      |
| `SMTP_USER`    | Seu e-mail Outlook/Hotmail (remetente)     |
| `SMTP_PASSWORD`| Senha do e-mail remetente                  |
| `DB_PATH`      | `/opt/render/project/data/docfill.db`      |

> **Dica de segurança:** Marque `SMTP_PASSWORD` como **Secret** no Render.

### 4. Configure o DocFill local
Após o deploy, copie a URL do serviço (ex: `https://docfill-api.onrender.com`) e cole em:
- DocFill → ⚙ Configurações → **Formulários Online → URL do backend**

Configure também o **E-mail de notificação** (onde você quer receber os .docx gerados).

### 5. Teste
1. No DocFill, vá em 🌐 **Formulários Online**
2. Selecione uma configuração e clique em **Publicar Formulário Online**
3. Compartilhe o link gerado
4. Ao receber uma resposta, o .docx chegará no seu e-mail automaticamente

## Observações
- O tier gratuito do Render hiberna após 15 min de inatividade.
  O primeiro acesso após inatividade pode levar ~30s para "acordar".
- O banco SQLite fica em `/opt/render/project/data/` — persiste entre deploys
  no mesmo serviço, mas **não é backup automático**. Para produção, considere
  migrar para PostgreSQL (Render oferece tier gratuito).
