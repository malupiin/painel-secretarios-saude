# Painel de rotatividade de secretários municipais de saúde — Sudeste

Painel público (sem login, sem instalação) que mostra quem ocupou o cargo de
**Secretário(a) Municipal de Saúde** em cada um dos **1.668 municípios do Sudeste**
(MG, ES, RJ, SP) **de 2023 até hoje**, do mais atual para o mais antigo, com data de
entrada, data de saída (ou **Em cargo**) e a fonte oficial de cada informação.

- **Painel:** GitHub Pages deste repositório (`https://<usuário>.github.io/painel-secretarios-saude/`)
- **Planilha completa:** `dados/secretarios_saude.xlsx` (também baixável no painel)
- **Busca:** município + UF, período com calendário; planilha do município filtrado em 1 clique.

## Fontes oficiais (todas públicas)

| Fonte | Órgão | O que fornece | Precisão das datas |
|---|---|---|---|
| **DigiSUS Gestor – Módulo Planejamento** (RDQA e RAG) — <https://digisusgmp.saude.gov.br/v1.5/transparencia/downloads> | Ministério da Saúde | Cada relatório quadrimestral/anual traz o quadro *"1.3 Informações da Gestão"* com o(a) **Secretário(a) de Saúde em Exercício** e o(a) Prefeito(a), copiado do SIOPS na data da consulta. São retratos históricos datados para **todos** os municípios. | Entre dois registros (a troca ocorreu entre o último registro de um e o primeiro do seguinte) |
| **SIOPS – Cadastro de gestores** — <http://siops.datasus.gov.br/consconselho.php> | Ministério da Saúde / DATASUS | Secretário(a) e Prefeito(a) **atualmente** cadastrados em cada município. Coletado a cada 6 h; toda troca é gravada em `dados/siops/historico.csv` com a data em que foi percebida. | Dia da coleta (o SIOPS só mostra o cadastro vigente) |
| **Diários Oficiais municipais** via Querido Diário — <https://queridodiario.org.br> | Prefeituras (agregado pela Open Knowledge Brasil) | Atos de nomeação, designação e exoneração e assinaturas "NOME – Secretário(a) Municipal de Saúde". Cobre 357 municípios do Sudeste. | Dia exato do ato |
| **Códigos IBGE** | IBGE | Identificação e lista dos municípios | — |

Prioridade na consolidação: Diário Oficial (dia exato) → DigiSUS (intervalo) → SIOPS (situação atual).
Cada linha da planilha informa as fontes usadas e os links dos documentos de origem.

**Regras de leitura do DigiSUS:** os relatórios trazem o nome em dois formatos —
"Secretário(a) de Saúde **em Exercício**" (vale para a data da consulta) e
"Secretário(a) de Saúde **cadastrado no período**" (vale para o período de referência do
relatório). Quando o município corrige o cadastro depois, prevalece a informação mais recente
sobre aquele período. Acentos perdidos no cadastro ("JOS¿") são restaurados pela tabela
`dados/correcoes_acentos.json`; palavras ambíguas ficam como no original.

**Limitações:** SIOPS/DigiSUS são preenchidos pelos próprios municípios (pode haver atraso
na atualização do cadastro); substitutos interinos curtos só aparecem quando há diário oficial.

**Privacidade:** o projeto guarda apenas nome, cargo e datas (informação pública de agentes
políticos). Telefones, e-mails e endereços do SIOPS não são armazenados; CPFs que aparecem
em trechos de diários são mascarados.

## Como funciona

```
siops.py      → dados/siops/cadastro_atual.csv + historico.csv   (cadastro atual, trocas)
digisus.py    → dados/digisus/<ibge6>.json                        (retratos históricos RDQA/RAG)
lote.py       → dados/<ibge7>.json + dados/extratos/              (diários oficiais; usa raspador.py)
consolidar.py → dados/secretarios_saude.{json,xlsx} + site/dados.json
gerar_painel.py → site/index.html (a partir de painel_template.html)
```

O workflow `.github/workflows/atualizar.yml` roda **a cada 6 horas** (ou manualmente em
*Actions → Raspagem e painel → Run workflow*): SIOPS, 8 fatias paralelas do DigiSUS e 8 do
Querido Diário, cada uma continuando de onde a anterior parou; depois consolida, salva os
dados no repositório e publica o painel no GitHub Pages.

## Rodar no VS Code

1. Abra a pasta no VS Code (extensões recomendadas aparecem automaticamente).
2. `Terminal → Run Task → Criar ambiente (.venv)`.
3. Aba *Run and Debug*: coletar SIOPS, histórico DigiSUS de um município, diário de um município, consolidar, ou abrir o app Streamlit.
4. `Run Task → Abrir painel local` e acesse <http://localhost:8000>.

Linha de comando:

```bash
python siops.py
python digisus.py --municipios 310620 330455     # BH e Rio
python raspador.py --municipio Campinas --uf SP
python consolidar.py && python gerar_painel.py
streamlit run app.py                             # versão alternativa em Streamlit
```

`app.py` também pode ser publicado no Streamlit Community Cloud (conta GitHub, *New app* → este repositório → `app.py`).
