# Daily Market & Macro Intelligence — Guia Didático & Roteiro da Entrevista

Este guia foi escrito para você **dominar 100% do projeto de forma didática** e apresentar com tranquilidade, clareza e rigor analítico em inglês para **Shirleena Edwin** e **Rohit Shastri** (Time de Pricing).

---

## 1. Como ativar sua chave do Gemini e agendar todo dia (2 minutos)

1. Abra o arquivo [`.env`](./.env) no Bloco de Notas e cole sua chave logo após o `=`:
   ```env
   GEMINI_API_KEY=AIzaSy...sua_chave_aqui...
   ```
2. Dê dois cliques em [`run_brief.bat`](./run_brief.bat) — em ~8 segundos ele puxa os dados reais, roda o **Gemini 2.5 Flash**, atualiza o Excel e abre o [`output/Morning_Brief.html`](./output/Morning_Brief.html) no seu navegador!
3. *(Opcional — rodar todo dia automaticamente, inclusive fins de semana):* clique com o botão direito em [`setup_daily_schedule.ps1`](./setup_daily_schedule.ps1) -> **"Executar com o PowerShell"**. Ele agenda no Windows para rodar **todo dia às 07h30** (com *catch-up* automático: se o notebook estiver desligado às 07h30, roda assim que você ligar!).

---

## 2. Decisão Estratégica: Manhã (07h30) vs. Fim do Dia (18h30) + Fins de Semana

Se alguém perguntar *"Por que você escolheu rodar de manhã em vez de no fim da tarde?"*, você tem uma resposta **nível sênior**:

| Critério | Rodar de Manhã (07h30 BRT) ⭐ *Recomendado* | Rodar no Fim do Dia (18h30 BRT) |
| :--- | :--- | :--- |
| **Cobertura de mercado** | Pega o fechamento completo de ontem (B3 + NYSE) **+ mercados da Ásia/Europa e futuros da manhã** antes da B3 abrir (10h). | Pega o fechamento do dia, mas **perde choques globais da madrugada** e balanços pós-fechamento por 24h. |
| **Valor para decisão** | **Acionável antes do expediente:** você já entra em reuniões/aulas atualizado em 3 minutos com café. | Mais passivo (retrospectivo). |
| **Fins de semana / feriados** | O código detecta `weekday >= 5` e muda automaticamente para o modo **`Weekend Wrap & Week Ahead`** (usa fechamento de sexta + notícias macro do fim de semana sem quebrar!). | Mesmo comportamento, mas o hábito de ler sábado/domingo de manhã é muito mais consistente. |

*Bônus de engenharia:* o script já adapta o modo automaticamente conforme o horário (`Morning Pre-Market`, `Intraday`, `End-of-Day`, `Weekend Wrap`), então mudar o horário no agendador exige alterar **1 único parâmetro**.

---

## 3. Explicação Didática da Arquitetura (Entenda as 4 Camadas para Explicar Fácil)

Pense no projeto como uma **linha de montagem em 4 etapas** — cada ferramenta faz **só aquilo em que é melhor**:

### Camada 1 — Dados Quantitativos Reais (Python Determinístico — *Zero Matemática na IA*)
* **O que faz:** Busca cotações reais no **Yahoo Finance** (`USD/BRL`, `Ibovespa`, `S&P 500`, `Petróleo Brent`, `Bitcoin`) e taxas oficiais na API pública do **Banco Central do Brasil (SGS)** (`Selic` e `IPCA 12 meses`).
* **Cálculos exatos em Python:** calcula variação de **1 dia**, **5 dias** e dispara uma flag automática **`HIGH MOVE`** quando qualquer indicador oscila mais que **±1,5%** num único dia.
* **Por que NÃO usar IA aqui?** LLMs alucinam números e não têm dados em tempo real confiáveis. Matemática financeira precisa ser 100% determinística e auditável.

### Camada 2 — Coleta de Notícias & Filtro Pré-IA (Python Determinístico — *Economia de Custo & Ruído*)
* **O que faz:** Coleta ~90 manchetes ao vivo de **5 feeds RSS gratuitos** (Brasil + Global: InfoMoney, Investing.com BR, CNBC Markets, CNBC Economy, MarketWatch).
* **Por que RSS em vez de Web Scraping?** RSS é estruturado, rápido, legal e não quebra quando um site muda o layout HTML.
* **Limpeza antes da IA:** remove clickbait/conteúdo patrocinado e roda um algoritmo de **deduplicação por similaridade de palavras (Jaccard >= 55%)** para não mandar a mesma notícia repetida de 3 portais diferentes para o Gemini.

### Camada 3 — Triagem Estruturada com Gemini 2.5 Flash (*Anti-Alucinação*)
* **O que faz:** Em vez de pedir *"resuma as notícias"* (que gera texto genérico), o Python envia um prompt estruturado exigindo **JSON estrito** (`temperature = 0.1`):
  - Classifica cada manchete em **5 categorias fixas** (`Macro & Rates`, `FX & Commodities`, `Equities & Earnings`, `Inflation & Pricing`, `Global Markets`).
  - Dá nota de impacto de **1 a 5** e divide em **3 níveis**: `High Impact` (5–9 notícias realmente relevantes), `Monitor` e `Noise` (descartado).
  - Gera um resumo executivo **proibido de inventar números** + uma caixa especial **`Pricing & Cost Lens`** (traduzindo câmbio, petróleo, juros e inflação para impacto em custos e poder de preço!).
* **Trava Anti-Alucinação:** O Python **re-associa o título e o link original pelo `ID`** da notícia depois que o Gemini responde — assim é tecnicamente impossível a IA inventar um link falso ou distorcer a fonte.
* **Resiliência:** Se a API ficar fora do ar ou sem chave, cai automaticamente num *fallback* determinístico (o briefing nunca falha de manhã).

### Camada 4 — Duas Saídas com Papéis Claros (HTML + Excel)
* **`output/Morning_Brief.html` (Consumo em 3 min):** Visual editorial limpo com KPIs, flags `HIGH MOVE`, resumo executivo, lente de Pricing e só os alertas de alto impacto clicáveis.
* **`output/Market_Intelligence_Log.xlsx` (Análise Histórica em Excel):** Toda rodada salva o histórico e calcula por fórmulas (`COUNTIFS`/`AVERAGE`):
  - **Taxa de Redução de Ruído** (ex: 90 manchetes -> 5–7 alertas = **~92–94% de ruído filtrado**);
  - **Ranking de Qualidade das Fontes (`Signal Rate %`)** — mostra com dados qual portal entrega sinal de verdade e qual gera mais ruído!

---

## 4. Roteiro Pronto dos 4 Slides em Inglês (~16 minutos)

> **Dica de tempo:** Treine falando em voz alta cronometrando ~15–17 min para sobrar 25+ min de conversa aberta com Shirleena e Rohit.

### Slide 1 — About Me (~3 min)
* **Objetivo:** Quem você é, sua bagagem analítica (USP, Excel, resolução estruturada de problemas) e o que te motiva.
* **Fala-chave (gancho autêntico):**
  > *"What drives me is curiosity and building practical systems that remove repetitive friction in everyday life — from a voice task manager I built for my mom to organize her weekly routine, to the daily market intelligence workflow I'm going to walk you through today."*

### Slide 2 — The Problem (~3.5 min)
* **Visual sugerido:** Lado esquerdo = "The Problem" (5 portais + 90 manchetes/dia + 40 min -> resultado: *ficar desatualizado*); Lado direito = "Why simply pasting into ChatGPT isn't enough".
* **Pontos-chave para falar:**
  - I love financial markets, yet I was staying out of the loop because checking 5 news portals and market benchmarks every morning took 35–45 minutes of sifting through clickbait and duplicate stories.
  - Simply asking ChatGPT *"summarize today's news"* fails on 3 fronts: inconsistent criteria (no real Signal-vs-Noise filter), risk of hallucinated prices/links, and zero historical tracking of which sources are actually worth reading.
  - Goal: build an **automated daily briefing** (weekdays + weekends, serverless on GitHub Actions + GitHub Pages) that delivers verified market moves + the top 8–12 high-impact stories with **progressive disclosure** (5–10 min executive read + 1-tap drill-down into original articles on Brazil Journal, Valor, CNBC, etc.).

### Slide 3 — Approach, Architecture & Trade-offs (~5 min)
* **Visual sugerido:** Diagrama horizontal de 4 caixas:
  `[1. Yahoo + BCB APIs]` -> `[2. 5 RSS Feeds + Dedup]` -> `[3. Gemini 2.5 Structured JSON]` -> `[4. HTML Brief + Excel Tracker]`
* **Trade-offs (o que o time MAIS quer ouvir!):**
  1. **Why separate Quant (Python) from Qual (Gemini)?** LLMs shouldn't do financial math. Yahoo Finance + Banco Central APIs give verified numbers and deterministic `HIGH MOVE` (>1.5%) flags; Gemini strictly handles unstructured text triage and synthesis.
  2. **Why RSS + Deduplication before AI?** RSS is structured and reliable (unlike brittle web scraping). Filtering clickbait and collapsing duplicates in Python first reduces LLM noise, cost, and latency.
  3. **Why Morning (07:30 AM) + Weekend Mode?** Running before market open captures prior close + overnight global moves so it's actionable before the day starts; on Sat/Sun it automatically switches to `Weekend Wrap` mode instead of breaking on closed markets.
  4. **Anti-hallucination guardrail:** Python re-binds every URL and headline by ID after Gemini responds, and enforces a controlled 5-category taxonomy.

### Slide 4 — Impact, Analytics & Connection to Pricing (~4.5 min)
* **Visual sugerido:** Print limpo do `Morning_Brief.html` (KPI cards + Pricing & Cost Lens + Top Stories) + print pequeno da tabela **Source Quality Ranking** no Excel!
* **Métricas quantificadas reais:**
  - **Compression / Noise Reduction:** ~90 raw headlines across 5 sources -> 5–7 high-impact signals (**>90% noise filtered**).
  - **Time Saved:** ~40 min/day -> **3 minutes/day** (~2.5–3 hours saved per week) — zero manual copy-paste via daily Windows schedule.
  - **Unexpected Analytical Insight:** Logging every run into Excel unlocked a **Source Quality Ranking** (measuring each portal's Signal-to-Noise ratio over time, so low-signal feeds can be replaced with data!).
* **What I'd do differently in v2:**
  - Run a 7-day manual audit of discarded `Noise` articles to measure **false negative rate** (ensuring the AI never drops a major event) and tune the prompt rubric.
  - Add WhatsApp/Email delivery and customizable watchlists (e.g., tracking specific competitor tickers or commodity costs).
* **Ponte final para o time de Pricing (frase de ouro!):**
  > *"What excites me most is how directly this pattern translates to Pricing: combining verified quantitative inputs (FX, inflation, commodity costs, competitor prices) with AI triage of unstructured market signals — always keeping calculations deterministic, outputs traceable, and human judgment in control."*

---

## 5. Perguntas Difíceis de Q&A (e como responder bem)

1. **"How do you know Gemini isn't missing an important news story (false negatives)?"**
   - *Resposta:* *"Great question — that's why I built the `3_Article_Audit_Log` tab in Excel. Every single article, including `Monitor` and `Noise`, is logged with its score and rationale so I can spot-check discarded rows and refine the scoring rubric if any major story was under-scored."*
2. **"Why didn't you just subscribe to a free newsletter like Morning Brew or Money Times?"**
   - *Resposta:* *"Newsletters give someone else's editorial filter and don't log structured data. With my own pipeline, I control the exact macro benchmarks (USD/BRL, Brent, Selic, IPCA), enforce a Pricing & Cost Lens, track source quality quantitatively in Excel, and can easily plug in specific companies or competitors."*
3. **"Tell me about that voice task manager you built for your mom." (STAR)**
   - Tenha 60 segundos prontos: **Situation** (rotina corrida dela, dificuldade de digitar tarefas) -> **Task** (criar algo sem fricção) -> **Action** (fluxo por voz com IA resumindo e organizando por dia/semana/mês) -> **Result** (ela passou a usar no dia a dia, economizando tempo e reduzindo esquecimentos).

---

## 6. Perguntas Boas para Fazer para Shirleena e Rohit
1. *"In the Pricing team's day-to-day workflows, where do you see AI creating the most real value right now — cleaning messy data, automating recurring reports, or synthesizing competitive/market intelligence?"*
2. *"When you evaluate a new analytical or AI initiative in Pricing, how do you balance moving fast with accuracy and governance?"*
3. *"What does success look like in the first 90 days for an intern on your team?"*
