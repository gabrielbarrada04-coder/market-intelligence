# Rodar na Nuvem 100% Grátis + Abrir no Celular com 1 Toque

Para o código rodar **todo dia às 07h30 (inclusive sábados, domingos e feriados)** **mesmo com o seu computador desligado**, e você abrir o HTML atualizado direto no celular com **1 toque**, usamos **GitHub Actions + GitHub Pages** (100% gratuito, sem cartão de crédito e sem servidor para manter).

---

## Passo a Passo (5 minutos, faz 1 única vez)

### 1. Crie um repositório no GitHub
1. Acesse [github.com/new](https://github.com/new).
2. Dê o nome **`market-intelligence`**.
3. Deixe como **Public** *(necessário para o GitHub Pages gratuito — seus dados são apenas notícias públicas + cotações; sua chave do Gemini fica 100% protegida e invisível nos Secrets, nunca no código!)*.
4. Clique em **Create repository**.

### 2. Suba a pasta do projeto para o GitHub
Abra o PowerShell dentro da pasta `C:\Users\Xani\OneDrive\Desktop\Barrada\Market Intelligence` e rode (trocando `SEU-USUARIO` pelo seu usuário do GitHub):
```powershell
git init
git add .
git commit -m "feat: initial market & macro intelligence pipeline"
git branch -M main
git remote add origin https://github.com/SEU-USUARIO/market-intelligence.git
git push -u origin main
```
*(Fique tranquilo: o `.gitignore` bloqueia automaticamente o arquivo `.env`, então nenhuma senha local sobe para o GitHub!)*

### 3. Cadastre sua chave do Gemini nos Secrets do GitHub
1. No seu repositório no GitHub, vá em **Settings** -> **Secrets and variables** -> **Actions**.
2. Clique em **New repository secret**:
   - **Name:** `GEMINI_API_KEY`
   - **Secret:** cole sua chave do Gemini (`AIzaSy...`).
3. Clique em **Add secret**.

*(Opcional — se quiser TAMBÉM receber o HTML por e-mail no Gmail toda manhã: crie uma Senha de App na sua Conta Google e adicione os Secrets `GMAIL_USER`, `GMAIL_APP_PASSWORD`, `EMAIL_TO` e `PAGES_URL`.)*

### 4. Ative o GitHub Pages (seu link fixo de celular!)
1. No repositório, vá em **Settings** -> **Pages**.
2. Em **Build and deployment** -> **Source**, deixe **Deploy from a branch**.
3. Em **Branch**, escolha **`main`** e a pasta **`/docs`** -> clique em **Save**.
4. Em ~1 minuto, o GitHub vai mostrar seu link fixo:
   `https://SEU-USUARIO.github.io/market-intelligence/`

### 5. Teste agora na nuvem e salve o ícone no seu celular!
1. No repositório, clique na aba **Actions** -> **Daily Market & Macro Intelligence** -> botão **Run workflow** -> **Run workflow**.
2. Em ~30 segundos ele roda na nuvem com o Gemini 2.5 Flash e atualiza automaticamente o seu link!
3. Abra `https://SEU-USUARIO.github.io/market-intelligence/` no navegador do **celular**:
   - **iPhone (Safari):** toque em *Compartilhar* -> **Adicionar à Tela de Início** (*"Market Brief"*).
   - **Android (Chrome):** toque nos *3 pontinhos* -> **Adicionar à tela inicial**.
4. Pronto! **Todos os dias às 07h30 da manhã (segunda a domingo)**, mesmo com seu PC desligado, o GitHub roda o Python + Gemini e atualiza o app na tela do seu celular — e no rodapé ainda tem o link direto para baixar o Excel histórico atualizado!

---

## Como contar isso na entrevista (bônus enorme para o Slide 3!)
> *"To make sure I actually use it every single day without relying on my laptop being turned on, I deployed it serverlessly on GitHub Actions (running daily at 7:30 AM BRT via cron, storing my Gemini API key safely in encrypted Secrets) and auto-publishing a mobile-friendly HTML brief via GitHub Pages at zero infrastructure cost."*
