# Painel de rotatividade de secretários municipais de saúde (Brasil)

Painel público (sem login, sem instalação) que mostra quem ocupou o cargo de
**Secretário(a) Municipal de Saúde** em **todos os 5.571 municípios do Brasil**
(27 UFs) **de 2023 até hoje**, do mais atual para o mais antigo, com data de
entrada, data de saída (ou **Em cargo**) e a fonte oficial de cada informação.

- **Painel:** <https://malupiin.github.io/painel-secretarios-saude/>
- **Planilha completa:** `dados/secretarios_saude.xlsx` (também baixável no painel)
- **Navegação:** três telas com endereço próprio, que funcionam com o botão Voltar e podem ser compartilhadas:
  **Início** (`#`), **Estado** (`#SP`) e **Município** (`#3509502`, código IBGE). A busca fica fixa no topo:
  digite o nome do município ou escolha o estado para ver a lista de cidades dele. Planilha do município em 1 clique.

## Situação da base (17/12/2026)

| | |
|---|---|
| Municípios com histórico | **5.569 de 5.571** (Brasília e Fernando de Noronha não têm secretaria municipal de saúde) |
| Períodos de secretários registrados | **13.822** |
| Municípios com dados do DigiSUS | 5.569 |
| Municípios com dados do SIOPS | 5.563 |
| Municípios com datas confirmadas em Diário Oficial | 76 (coleta em andamento) |

A base é atualizada automaticamente a cada 6 horas; os números acima mudam a cada execução.

## Fontes oficiais (todas públicas)

| Fonte | Órgão | O que fornece | Precisão das datas |
|---|---|---|---|
| **DigiSUS Gestor – Módulo Planejamento** (RDQA e RAG) — <https://digisusgmp.saude.gov.br/v1.5/transparencia/downloads> | Ministério da Saúde | Cada relatório quadrimestral/anual traz o quadro *"1.3 Informações da Gestão"* com o(a) **Secretário(a) de Saúde em Exercício** e o(a) Prefeito(a), copiado do SIOPS na data da consulta. São retratos históricos datados para **todos** os municípios. | Entre dois registros (a troca ocorreu entre o último registro de um e o primeiro do seguinte) |
| **SIOPS – Cadastro de gestores** — <http://siops.datasus.gov.br/consconselho.php> | Ministério da Saúde / DATASUS | Secretário(a) e Prefeito(a) **atualmente** cadastrados em cada município. Coletado a cada 6 h; toda troca é gravada em `dados/siops/historico.csv` com a data em que foi percebida. | Dia da coleta (o SIOPS só mostra o cadastro vigente) |
| **Diários Oficiais municipais** via Querido Diário — <https://queridodiario.org.br> | Prefeituras (agregado pela Open Knowledge Brasil) | Atos de nomeação, designação e exoneração e assinaturas "NOME – Secretário(a) Municipal de Saúde". Cobre cerca de 950 municípios do Brasil. | Dia exato do ato |
| **Códigos IBGE** — <https://servicodados.ibge.gov.br/api/v1/localidades/municipios> | IBGE | Lista oficial dos municípios, atualizada a cada execução (municípios novos entram sozinhos) | — |

Prioridade na consolidação: Diário Oficial (dia exato) → DigiSUS (intervalo) → SIOPS (situação atual).
Cada linha da planilha informa as fontes usadas e os links dos documentos de origem.

**Regras de leitura do DigiSUS:** os relatórios trazem o nome em dois formatos —
"Secretário(a) de Saúde **em Exercício**" (vale para a data da consulta) e
"Secretário(a) de Saúde **cadastrado no período**" (vale para o período de referência do
relatório). Quando o município corrige o cadastro depois, prevalece a informação mais recente
sobre aquele período. Acentos perdidos no cadastro ("JOS¿") são restaurados pela tabela
`dados/correcoes_acentos.json`; palavras ambíguas ficam como no original.

**Relatórios gerados com atraso:** quando a consulta ao cadastro é feita mais de 90 dias depois
do fim do período do relatório, o nome vale para o período (vários relatórios de anos diferentes
gerados no mesmo dia trazem nomes diferentes), e o retrato é datado no fim do período. Para um
mesmo período vale o relatório emitido por último. Retratos com consulta anterior ao início do
próprio período (cópias antigas feitas pelo sistema) são descartados. No SIOPS, município listado
duas vezes fica com a primeira linha da página.

**Limitações:** SIOPS/DigiSUS são preenchidos pelos próprios municípios (pode haver atraso
na atualização do cadastro); substitutos interinos curtos só aparecem quando há diário oficial.

**E-mails:** cada relatório do DigiSUS reproduz o quadro do SIOPS com "E-mail secretário(a)", e o
cadastro atual do SIOPS traz o do(a) secretário(a) em cargo. Assim, todo(a) secretário(a) da linha do
tempo tem o e-mail que declarou enquanto estava no cargo (vale o mais recente). `digisus.py` guarda
o e-mail de cada relatório lido; para relatórios lidos antes disso, `python digisus.py --emails` relê
só o relatório mais recente de cada pessoa. O e-mail é declarado pelo município e pode ser pessoal,
da secretaria ou estar desatualizado.

**Privacidade:** o projeto guarda nome, cargo, datas e o e-mail declarado no cadastro público
(informação de agentes políticos no exercício do cargo). Telefones e endereços do SIOPS não são
armazenados; CPFs que aparecem em trechos de diários são mascarados.

## Secretários há mais tempo no cargo

Destaque da tela inicial: lista dos(as) titulares em cargo do mais antigo para o mais recente, com
nome, município, UF, e-mail e tempo no cargo. Pode ser filtrada por estado e por tempo mínimo
(1 a 4 anos) e baixada em .xlsx; a planilha completa traz a mesma lista na aba
*Mais tempo no cargo*. Quando a troca caiu entre dois registros, conta a data do registro mais
recente (tempo mínimo garantido). O histórico do DigiSUS começa em 2022, então quem já estava no
cargo antes disso aparece como "antes de 2023", com a data do primeiro registro, e esses casos
empatam entre si. O ranking de municípios com mais trocas fica na aba ao lado.

## Aviso de trocas na tela inicial

A cada consolidação, `consolidar.py` compara quem está em cargo em cada município com o estado
da execução anterior (`dados/estado_em_cargo.json`). Toda troca nova (com data de entrada do novo nome nos últimos 120 dias, para não confundir releituras do histórico com trocas) vai para `dados/trocas.json`
(município, UF, secretário anterior e novo, data da troca e data em que foi detectada). O painel
mostra na tela inicial (só nela, não nas telas de estado e município) as trocas **detectadas nos últimos 5 dias**, com o município e a
data da troca; depois disso o aviso some sozinho (o filtro é feito no navegador). Brasília e
Fernando de Noronha não têm secretaria municipal de saúde e aparecem com um aviso explicando isso.

## Como funciona

```
municipios.py → dados/municipios.csv                              (IBGE + cobertura do Querido Diário)
siops.py      → dados/siops/cadastro_atual.csv + historico.csv   (cadastro atual, trocas)
digisus.py    → dados/digisus/<ibge6>.json                        (retratos históricos RDQA/RAG)
lote.py       → dados/<ibge7>.json + dados/extratos/              (diários oficiais; usa raspador.py)
consolidar.py → dados/secretarios_saude.{json,xlsx} + site/dados.json + dados/trocas.json
gerar_painel.py → site/index.html (a partir de painel_template.html)
```

O workflow `.github/workflows/atualizar.yml` roda **a cada 6 horas** (ou manualmente em
*Actions → Raspagem e painel → Run workflow*): SIOPS, 8 fatias paralelas do DigiSUS e 8 do
Querido Diário, cada uma continuando de onde a anterior parou; depois atualiza a lista de
municípios, consolida, registra as trocas, salva os dados no repositório e publica o painel no
GitHub Pages. Municípios já coletados são revisitados a cada 7 dias (DigiSUS e diários) e o SIOPS
de todos é conferido a cada 6 horas, então qualquer mudança entra sozinha.

O DigiSUS baixa só o início e o fim de cada PDF (onde ficam o quadro "1.3 Informações da Gestão"
e o índice do arquivo), cerca de 1/3 do tamanho; se o quadro não for encontrado, baixa o PDF
inteiro. Para acelerar uma coleta grande, dá para rodar fatias localmente pela outra ponta da fila:
`python digisus.py --shard 0 --shards 12 --reverso` (uma por fatia) e depois dar push em `dados/`.
O mesmo vale para os diários: `python lote.py --shard 0 --shards 8 --reverso`. Ao publicar, o
workflow sempre consolida com o código mais recente do `main`, então coletas locais e do Actions
se juntam sem conflito.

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
