# Power Analytics — instruções para o Claude

Dashboard de indicadores do suporte técnico da **Power System**. Este arquivo reúne as regras e decisões acumuladas até 01/12/2026 (versão do site **1.3.1**). Leia tudo antes de mexer em código, planilhas ou cadastro.

## Como trabalhar com o usuário
- Responda sempre em **português do Brasil**, de forma direta. O usuário (gestor do suporte) não é desenvolvedor de formação: explique o que mudou e o que ele precisa fazer, sem jargão.
- **Não diga que algo está pronto sem validar.** Respostas antigas declararam correções "prontas" que não funcionavam. Valide sempre: `node --check` no JS, JSON válido, caminhos existentes, e abra o site num navegador comparando os números com a versão anterior, período a período.
- Diga o que **verificou** e o que apenas **inferiu**. Se errar, corrija abertamente.
- **Nunca altere períodos já fechados** (meses/trimestres anteriores) sem pedido explícito.
- **Nunca** coloque senhas, chaves, e-mails ou dados pessoais em respostas, commits ou documentos. A senha da Central do Gestor está escrita no `bundle.js` (barreira casual, não segurança) — não a repita.
- Antes de mudanças visuais ou de regra, mostre uma prévia (capturas) e peça aprovação.

## Fluxo de publicação (site atual)
- Site estático no **GitHub Pages**: https://edersonpower.github.io/Indicadores-Suporte-Power/ — e uma cópia no **Cloudflare Pages** (`power-analytics.pages.dev`) que publica sozinha a cada merge. O login da equipe via Cloudflare Access foi iniciado e está **pausado**; não divulgar o link do Cloudflare antes de ativá-lo.
- Toda mudança vai num **ramo separado + pull request**; o usuário revisa e clica em **Merge**. Nunca gravar direto no `main`.
- O GitHub Pages leva 1–2 min para publicar; depois `Ctrl + F5`.
- Ao mudar o `bundle.js`, mude o `?v=` no `index.html` **e** o texto da versão no rodapé.
- O repositório é **público**. Não deixá-lo privado antes de existir outra hospedagem funcionando (no GitHub Free o Pages sai do ar).

## Estrutura
- `index.html` — páginas e menu lateral. Equipe tem submenu (Indicadores, Day Off) via `.nav-group` / `.nav-sub`; `showPage()` destaca o item pai.
- `assets/js/bundle.js` — **todo o código ativo** (IIFE). Lê Excel (SheetJS), calcula, filtra, desenha (Chart.js), login de gestor, perfis, Day Off.
- `assets/js/app.js`, `data-engine.js`, `ui.js`, `config/people-profile.json`, `README-v1.*.md` — **legado, não usados**. Não editar.
- `assets/css/main.css`; fotos em `assets/img/team/` (o GitHub Pages diferencia maiúsculas: `Thamires.jpg`; novas em minúsculas, 500×500).
- `config/team.json` — **fonte única** de colaboradores: id/ramal, nome, cargo, status, foto, metas, `admissionDate`, `birthDayMonth` (dd/mm), `terminationDate`.
- `config/settings.json` — metas padrão. `config/dayoff.json` — regras e exceções do Day Off.
- `data/manifest.json` — lista das planilhas carregadas. **Precisa ser JSON válido** (um erro já derrubou o site para o JSON de contingência). Trimestre novo exige entrada nova.
- `data/2026/1trim2026.xlsx … 4trim2026.xlsx` — dados. Manter os nomes dos arquivos.
- `data/dashboard-data.json` — contingência, usada só se o Excel falhar. Regenerar quando um trimestre fechar.
- O site busca planilhas, `team.json` e `dayoff.json` com `?v=Date.now()`; só a Gestão da Equipe usa `localStorage`.

## Planilhas (uma por trimestre)
- Abas por mês: base bruta (`Out`), resumo `Nps Out`, comentários `Avaliações Out`; total `NPS Trim`.
- O site lê cada `Nps <mês>` e reconstrói o trimestre **somando os meses por pessoa** (o `NPS Trim` só é usado como reserva).
- Resumo (linhas 2–7, TOTAL na 9): A colaborador (`1005 - Dayane`), B atendimentos, C avaliados (= QSA + QEA), D taxa, E média, F descontos, G nota final, **I Caixinha = nota final × avaliados**.
- Base (linhas 15–20): QSA, QEA, TS, TE, TE WhatsApp, WhatsApp avaliados. **QEA já inclui WhatsApp — não somar duas vezes.** O site lê o resumo nas linhas 2–9 e a base nas 15–30.
- **A partir de 01/10/2026 (4º tri)** a coluna B (atendimentos) é **digitada manualmente**, vinda de outro sistema. 1º–3º tri mantêm a metodologia antiga (coluna B = TS + TE + WhatsApp por fórmula; a bonificação desses trimestres usa TE + QSA + WhatsApp). A Auditoria acusa coluna B vazia com avaliações.
- Fórmulas usam códigos de ramal `PSYSTEM_xxxx` e contam até a linha **6000** da base. O usuário costuma editar a partir de uma **cópia local antiga** — compare célula a célula com a versão publicada e reaplique ajustes se necessário.
- O site lê os **valores gravados** das fórmulas. Nunca regravar o `.xlsx` com biblioteca que descarte esses valores (ex.: openpyxl salvando); edite o XML de forma cirúrgica ou peça ao usuário para editar no Excel. Se remover `calcChain.xml`, ponha `fullCalcOnLoad="1"`.
- Abas de comentários: colunas `Colaborador` e `Descrição avaliação`.

## Regras de pessoas (críticas)
- **Ramal/ID não identifica pessoa.** Ramais são reaproveitados (1002: Luiz → Thamires; 1001: Gabriel → Wilton; 1003: Pamela → Ryan). Associe tudo pelo **nome**.
- **Ignorar totalmente:** `Livre`, `Murilo`, `Sem colaborador`, `Sem atendente`, `Vago`, `Disponível`. Normalizar `Thamies` → `Thamires`, `Dayan` → `Dayane`.
- Se um ramal de pessoa ativa aparecer como "Livre", os números dela somem sem aviso — confira os rótulos de cada mês novo.
- **Desligados** (`status: inactive` + `terminationDate`): saem do mural, aniversários, novas conquistas e Day Off; **permanecem no histórico** dos períodos em que trabalharam. O desligamento do `team.json` prevalece sobre a Gestão da Equipe salva no navegador (v1.3.1).
- Admissão e desligamento são avaliados por período; não invente divisão diária quando só há agregado mensal.
- Metas padrão: 500 atendimentos, 100 avaliações, **30%** de taxa, nota 4,9, 500 de Caixinha.

## Consolidação, Caixinha e bonificação
- "Trimestre completo" soma os meses válidos por pessoa. Mês selecionado mostra **só aquele mês**. Meses sem dados não aparecem nos filtros nem nos gráficos.
- Caixinha trimestral = soma dos meses. Bonificação e Caixinha pertencem à **pessoa**, não ao ramal.
- Bonificação por trimestre = atendimentos × nota final ÷ 10, **teto R$ 500** por pessoa. Quem entra ou sai no meio do trimestre recebe **proporcional** aos meses trabalhados (confirmado pelos pagamentos reais de Pamela, Luiz e Thamires). O site é a referência correta; a linha "1002 - Thamires" do `NPS Trim` do 3º tri soma o julho do Luiz.

## Colaborador do Período
Pontuação (0–100), máximos com piso 1, taxa em porcentagem; concorre quem trabalhou no período. Atendimentos aparecem no card mas **não pontuam**.
- **Até out/2026:** 38% média/5 + 20% taxa/maior taxa + 17% Caixinha/maior + 15% avaliações/maior + **10% comentários/maior**.
- **A partir de nov/2026** (inclui o 4º tri completo): comentários **não pontuam**; pesos redistribuídos: **42,2% média, 22,2% taxa, 18,9% Caixinha, 16,7% avaliações** (`scoreWeights()` no bundle).
- Referência out/2026: Lucas 89,42 · Dayane 89,29 · Lukas 88,62. Diferenças pequenas decidem — explique o cálculo antes de o usuário divulgar.

## Day Off de aniversário (Equipe → Day Off)
- Calculado automaticamente pelo `team.json`: dia útil = no aniversário; fim de semana = sexta anterior **ou** segunda posterior; feriado = dia útil anterior ou posterior. Sem direito durante a **experiência de 90 dias** ou se admitido depois do aniversário. Só **feriados nacionais** (inclui Sexta-feira Santa e 20/11).
- Escolhas, férias e exceções ficam em `config/dayoff.json` → `exceptions` (`{"name","year","date","note"}` ou `{"name","year","noDayOff":true}`).
- Só colaboradores ativos aparecem.

## Procedimentos frequentes
- **Novo colaborador:** registro no `team.json`, foto em `assets/img/team/`, linha nova na planilha do trimestre com as fórmulas do novo `PSYSTEM_xxxx`. A planilha do 4º tri 2026 **não tem mais linha vaga** — o próximo exige inserir linha (e ajustar TOTAL e os intervalos que o site lê).
- **Desligamento:** `status: "inactive"` + `terminationDate`. No mês seguinte, se o ramal passar para outra pessoa, trocar o rótulo na planilha.
- **Fechamento de mês:** o usuário cola a base, digita a coluna B, preenche comentários e salva no Excel; compare com a versão publicada, teste o site e abra o PR.

## Armadilhas conhecidas
1. Manifesto com JSON inválido → site cai no `dashboard-data.json` com aviso amarelo.
2. Cache do navegador → mude o `?v=`.
3. `localStorage` da Gestão da Equipe pode sobrepor cadastro (exceto desligamento) → teste em janela anônima.
4. KPI "vs anterior" compara período parcial com completo (ex.: novembro parcial × outubro inteiro). Pendente, só com pedido.
5. Importação manual de Excel deduplica por ano + trimestre.

## Pendências (não fazer sem pedido)
- Comparar "vs anterior" mês a mês.
- Remover arquivos legados e o README antigo (que já teve a senha) e trocar a senha do gestor.
- Concluir o Cloudflare Access (login por código no e-mail, um e-mail por colaborador) e só então tornar o repositório privado.

## Próximo projeto: sistema local com SQL Server (em planejamento, dez/2026)
Decisão em estudo: migrar os dados para um **banco SQL Server da empresa**, com um pequeno servidor (API + login com perfis gestor/equipe) e o mesmo visual do site, acessado pela rede interna. Desenvolver no computador do gestor (que tem SQL Server e faz backup) e publicar no **servidor da empresa**.
- Tabelas previstas: colaboradores, resultados mensais por pessoa (o que hoje vem de `Nps <mês>`), comentários, exceções de Day Off, regras/pesos versionados por data.
- Primeira etapa: importar todo o histórico de 2026 das planilhas e **conferir número a número** com o site atual antes de qualquer troca.
- Maior ganho possível: se os sistemas de telefonia e de atendimentos tiverem banco na rede, buscar os dados automaticamente (fim da coluna B digitada).
- O site atual no GitHub continua sendo mantido até o novo estar validado.
- Perguntas a fazer no início: versão do SQL Server e do Windows do servidor; quem acessa e de onde (VPN?); se telefonia e atendimentos têm banco legível; quem cuida de backup.
