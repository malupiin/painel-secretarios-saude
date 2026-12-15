"""
Raspador de rotatividade de Secretários(as) Municipais de Saúde.

Fonte: Diários Oficiais municipais indexados pelo projeto Querido Diário
(Open Knowledge Brasil) - https://queridodiario.org.br

Método
------
1. Localiza o município (nome + UF) e obtém o código IBGE.
2. Raspa todos os diários do período que citam "Secretário(a) Municipal de Saúde"
   e extrai os trechos onde aparece a ASSINATURA "NOME – Secretário Municipal de Saúde".
   Toda portaria, despacho ou edital da pasta é assinado pelo titular (ou por
   quem responde pela pasta), então as assinaturas formam uma linha do tempo
   diária de quem ocupa o cargo.
3. Agrupa variações do mesmo nome, monta os períodos de cada pessoa e marca
   interinos ("respondendo", "em exercício", "interino", "substituto").
4. Procura atos formais de nomeação/exoneração de cada pessoa para refinar
   as datas de entrada e saída.
5. Gera planilha Excel e um JSON usado pelo painel web.

Uso
---
    python raspador.py --municipio "Campinas" --uf SP
    python raspador.py --municipio "Campinas" --uf SP --inicio 2023-01-01 --fim 2026-12-15
    python raspador.py --teste        # roda os 3 municípios de teste
"""
from __future__ import annotations

import argparse
import gzip
import os
import json
import re
import sys
import time
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field, asdict
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher
from pathlib import Path

import requests

API = "https://api.queridodiario.org.br"
HEADERS = {"User-Agent": "painel-rotatividade-saude/1.0 (pesquisa acadêmica)"}
MUNICIPIOS_TESTE = [("Campinas", "SP"), ("Florianópolis", "SC"), ("Goiânia", "GO")]

CARGO_RE = r"(?<![A-Za-zÀ-ÿ])Secret(?:[áÁ]ri[oaOA]|ari[oO])\s+(?:Municipal\s+)?(?:de\s+)?Sa[úuÚU]de"  # não casa "Secretaria" (o órgão)
QUERY_ASSINATURA = (
    '"Secretário Municipal de Saúde" | "Secretária Municipal de Saúde" | '
    '"Secretário de Saúde" | "Secretária de Saúde"'
)
INTERINO_RE = re.compile(
    r"respondendo|em\s+exerc[íi]cio|interin[oa]|substitut[oa]|e\.\s*e\.|designad[oa]", re.I
)
CONECTORES = {"DE", "DA", "DO", "DAS", "DOS", "E", "D'", "DI", "DEL"}
NAO_NOME = {
    "SECRETARIA", "SECRETARIO", "SECRETARIA", "MUNICIPAL", "SAUDE", "PREFEITO", "PREFEITA",
    "PREFEITURA", "PUBLIQUE-SE", "PUBLIQUE", "CUMPRA-SE", "REGISTRE-SE", "ESTADO", "MUNICIPIO",
    "GABINETE", "DIRETOR", "DIRETORA", "COORDENADOR", "COORDENADORA", "ADJUNTO", "ADJUNTA",
    "PRESIDENTE", "CHEFE", "RESPONDENDO", "PELA", "PELO", "EXERCICIO", "INTERINO", "INTERINA",
    "ANEXO", "PORTARIA", "DECRETO", "EDITAL", "RESOLVE", "ART", "SR", "SRA", "SENHOR", "SENHORA",
    "EXMO", "EXMA", "O", "A", "AO", "PARA", "COM", "NO", "NA", "CARGO", "FUNDO", "CONSELHO",
    "GESTOR", "GESTORA", "SIGNATARIOS", "SIGNATARIO", "ANUENCIA", "COLABORACAO", "ELABORACAO", "APROVACAO", "REVISAO", "VISTO", "RESPONSAVEL", "RESPONSAVEIS", "ASSINATURA", "ASSINATURAS", "SUBSECRETARIA", "SUBSECRETARIO", "VICE-PREFEITO", "VICE-PREFEITA", "PROCURADORIA", "DEPARTAMENTO", "COORDENADORIA", "DIRETORIA", "LICITACOES", "CONTRATOS", "COMISSAO", "DIVISAO", "SETOR", "NUCLEO", "ASSESSORIA", "GERENCIA", "HOSPITAL", "UNIDADE", "JUSTICA", "GOVERNO", "EDUCACAO", "FINANCAS", "ADMINISTRACAO", "FAZENDA", "PLANEJAMENTO", "RECURSOS", "HUMANOS", "VIGILANCIA", "ATENCAO", "BASICA", "PUBLICA", "SEGURANCA", "ASSISTENCIA", "SOCIAL", "OBRAS", "TRANSPORTES", "CULTURA", "ESPORTES", "TURISMO", "MEIO", "AMBIENTE", "HABITACAO", "COMUNICACAO", "PROCURADOR", "PROCURADORA", "CONTROLADOR", "CONTROLADORIA", "OUVIDORIA", "TITULAR", "ASSINADO", "DIGITALMENTE", "ATENCIOSAMENTE", "SAÚDE",
    "SMS", "SUS", "CPF", "RG", "MATRICULA", "MAT", "NOMEAR", "EXONERAR", "SECRETÁRIA", "SECRETÁRIO",
}
TITULOS = {"DR", "DRA", "DR.", "DRA.", "PROF", "PROFA", "PROF.", "PROFA.", "ENF", "ENF."}


# ----------------------------------------------------------------------------- HTTP
PRAZO: float | None = None  # horário-limite (time.time()) definido pelo lote.py


class TempoEsgotado(Exception):
    """Limite de tempo da execução atingido no meio de um município (o progresso fica salvo)."""


def _get(path: str, params: dict, tentativas: int = 8) -> dict:
    for i in range(tentativas):
        if PRAZO and time.time() > PRAZO:
            raise TempoEsgotado("limite de tempo atingido aguardando a API do Querido Diário")
        try:
            r = requests.get(f"{API}{path}", params=params, headers=HEADERS, timeout=120)
            if r.status_code == 200:
                return r.json()
        except (requests.RequestException, ValueError):
            pass
        time.sleep(min(60, 3 * 2**i))
    raise RuntimeError(f"Falha ao acessar {path} {params}")


def log(*a):
    print(*a, file=sys.stderr, flush=True)


# ----------------------------------------------------------------------------- utilidades
def sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


TIT_RE = re.compile(r"^(?:(?:DR|DRA|PROF|PROFA|ENF|SR|SRA|DOUTOR|DOUTORA)\b\.?\s*)+", re.I)


def limpar_titulo(s: str) -> str:
    return TIT_RE.sub("", s.strip()).strip()


def chave_nome(s: str) -> str:
    s = re.sub(r"\s+", " ", sem_acento(s).upper().replace(".", ". ")).strip()
    return re.sub(r"\s+", " ", limpar_titulo(s).replace(".", " ")).strip()


def titulo(s: str) -> str:
    out = []
    for i, p in enumerate(s.lower().split()):
        out.append(p if (p in {"de", "da", "do", "das", "dos", "e"} and i) else p.capitalize())
    return " ".join(out)


CPF_RE = re.compile(r"\b[\d\*]{3}\.?[\d\*]{3}\.?[\d\*]{3}-?[\d\*]{2}\b")


def mascarar(s: str) -> str:
    """Oculta CPFs dos trechos copiados dos diários."""
    return CPF_RE.sub("***.***.***-**", s or "")


def para_data(s: str) -> date:
    return datetime.strptime(s[:10], "%Y-%m-%d").date()


# ----------------------------------------------------------------------------- município
def buscar_municipio(nome: str, uf: str) -> dict:
    arq = Path(__file__).with_name("cache") / "municipios.json"
    cache = json.loads(arq.read_text()) if arq.exists() else {}
    chave = f"{chave_nome(nome)}/{uf.upper()}"
    if chave in cache:
        return cache[chave]
    c = _buscar_municipio_api(nome, uf)
    arq.parent.mkdir(exist_ok=True)
    cache[chave] = c
    arq.write_text(json.dumps(cache, ensure_ascii=False, indent=1))
    return c


def _buscar_municipio_api(nome: str, uf: str) -> dict:
    cidades = _get("/cities", {"city_name": nome})["cities"]
    alvo = chave_nome(nome)
    for c in cidades:
        if c["state_code"].upper() == uf.upper() and chave_nome(c["territory_name"]) == alvo:
            return c
    for c in cidades:
        if c["state_code"].upper() == uf.upper():
            return c
    raise ValueError(f"Município {nome}/{uf} não encontrado no Querido Diário.")


# ----------------------------------------------------------------------------- raspagem
CACHE = Path(__file__).with_name("cache")


def listar_diarios(territorio: str, inicio: date, fim: date) -> list[dict]:
    """Lista todos os diários do município no período (janelas mensais, com cache)."""
    pasta = CACHE / territorio
    pasta.mkdir(parents=True, exist_ok=True)
    out = []
    ini = inicio.replace(day=1)
    hoje = date.today()
    while ini <= fim:
        prox = (ini + timedelta(days=32)).replace(day=1)
        jan_fim = min(fim, prox - timedelta(days=1))
        arq = pasta / f"lista_{ini:%Y-%m}.json"
        mes_fechado = prox <= hoje - timedelta(days=7)
        if arq.exists() and mes_fechado:
            gs = json.loads(arq.read_text())
        else:
            gs, offset = [], 0
            while True:
                d = _get("/gazettes", dict(territory_ids=territorio, published_since=ini.isoformat(),
                                           published_until=jan_fim.isoformat(), size=100, offset=offset,
                                           sort_by="ascending_date"))
                lote = d.get("gazettes", [])
                gs += [{k: g.get(k) for k in ("date", "txt_url", "url", "edition", "is_extra_edition")} for g in lote]
                offset += len(lote)
                if not lote or offset >= d.get("total_gazettes", 0):
                    break
            arq.write_text(json.dumps(gs))
        log(f"   {ini:%Y-%m}: {len(gs)} diários")
        out += [g for g in gs if inicio.isoformat() <= g["date"] <= fim.isoformat()]
        ini = prox
    return out


def baixar_texto(g: dict, territorio: str) -> str:
    url = g.get("txt_url")
    if not url:
        return ""
    arq = CACHE / territorio / "txt" / (g["date"] + "_" + url.rsplit("/", 1)[-1])
    if arq.exists():
        return arq.read_text(encoding="utf-8", errors="ignore")
    guardar = os.environ.get("CACHE_TEXTO") == "1"
    if guardar:
        arq.parent.mkdir(parents=True, exist_ok=True)
    for i in range(5):
        try:
            r = requests.get(url, headers=HEADERS, timeout=120)
            if r.status_code == 200:
                r.encoding = "utf-8"
                if guardar:
                    arq.write_text(r.text, encoding="utf-8")
                return r.text
            if r.status_code == 404:
                return ""
        except requests.RequestException:
            pass
        time.sleep(2 * (i + 1))
    return ""


EXTRATOS = Path(__file__).with_name("dados") / "extratos"


def coletar_extratos(territorio: str, cidade: str, inicio: date, fim: date) -> tuple[list[str], list[dict], list[dict]]:
    """Lista os diários, baixa só os que ainda não foram lidos e guarda apenas o que foi
    extraído deles (assinaturas e atos) em dados/extratos/<ibge>.json.gz. O texto integral
    não é armazenado, o que permite processar centenas de municípios."""
    from concurrent.futures import ThreadPoolExecutor
    EXTRATOS.mkdir(parents=True, exist_ok=True)
    arq = EXTRATOS / f"{territorio}.json.gz"
    store = json.loads(gzip.decompress(arq.read_bytes())) if arq.exists() else {"listas": {}, "extratos": {}}
    hoje = date.today()
    gs, ini = [], inicio.replace(day=1)
    while ini <= fim:
        prox = (ini + timedelta(days=32)).replace(day=1)
        ym = f"{ini:%Y-%m}"
        if ym in store["listas"] and prox <= hoje - timedelta(days=10):
            lote = store["listas"][ym]
        else:
            lote, offset = [], 0
            while True:
                try:
                    d = _get("/gazettes", dict(territory_ids=territorio, published_since=ini.isoformat(),
                                               published_until=(prox - timedelta(days=1)).isoformat(), size=100,
                                               offset=offset, sort_by="ascending_date"))
                except TempoEsgotado:
                    arq.write_bytes(gzip.compress(json.dumps(store, ensure_ascii=False).encode()))
                    raise
                pg = d.get("gazettes", [])
                lote += [{k: g.get(k) for k in ("date", "txt_url", "url")} for g in pg]
                offset += len(pg)
                if not pg or offset >= d.get("total_gazettes", 0):
                    break
            store["listas"][ym] = lote
        gs += [g for g in lote if inicio.isoformat() <= g["date"] <= fim.isoformat()]
        ini = prox
    novos = [g for g in gs if g.get("txt_url") and g["txt_url"] not in store["extratos"]]
    log(f"  {len(gs)} diários no período, {len(novos)} novos para ler")

    def ler(g):
        txt = baixar_texto(g, territorio)
        o, a = extrair_assinaturas([(g, txt)], cidade) if txt else ([], [])
        for x in o:
            x["trecho"] = x["trecho"][-180:]
        return g, bool(txt), o, a

    salvar = lambda: arq.write_bytes(gzip.compress(json.dumps(store, ensure_ascii=False).encode()))
    with ThreadPoolExecutor(6) as ex:
        for c in range(0, len(novos), 60):
            if PRAZO and time.time() > PRAZO:
                salvar()
                raise TempoEsgotado(f"{c}/{len(novos)} diários lidos; continua na próxima execução")
            for g, ok, o, a in ex.map(ler, novos[c:c + 60]):
                if ok:
                    store["extratos"][g["txt_url"]] = {"d": g["date"], "o": o, "a": a}
            if (c // 60) % 4 == 3:
                salvar()
                log(f"    {min(c + 60, len(novos))}/{len(novos)} lidos")
    salvar()
    no_periodo = [e for e in store["extratos"].values() if inicio.isoformat() <= e["d"] <= fim.isoformat()]
    datas = sorted(e["d"] for e in no_periodo)
    return datas, [o for e in no_periodo for o in e["o"]], [a for e in no_periodo for a in e["a"]]


def baixar_textos(gazettes: list[dict], territorio: str) -> list[tuple[dict, str]]:
    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(6) as ex:
        textos = list(ex.map(lambda g: baixar_texto(g, territorio), gazettes))
    return list(zip(gazettes, textos))


def _nome_antes(trecho_antes: str) -> str | None:
    """Pega a sequência de palavras capitalizadas imediatamente antes do cargo,
    mantendo o mesmo padrão de caixa (TUDO MAIÚSCULO ou Título)."""
    texto = re.sub(r"[–—\-,:|]+\s*$", "", trecho_antes.strip()).strip()
    tokens = texto.split()
    nome, caixa = [], None
    for tok in reversed(tokens):
        limpo = tok.strip(",;:()[]\"'“”")
        if not limpo:
            break
        base = sem_acento(limpo).upper().rstrip(".")
        if any(ch.isdigit() for ch in limpo) or "@" in limpo or "/" in limpo:
            break
        if base in CONECTORES and nome:
            nome.append(limpo)
            continue
        if not limpo[0].isupper():
            break
        if base in NAO_NOME or base in TITULOS or base + "." in TITULOS:
            break
        letras = [c for c in limpo if c.isalpha()]
        mai = len(letras) > 1 and all(c.isupper() for c in letras)
        if caixa is None:
            caixa = mai
        elif mai != caixa and len(letras) > 1:
            break
        nome.append(limpo)
        if len(nome) >= 7:
            break
    nome.reverse()
    while nome and sem_acento(nome[0]).upper() in CONECTORES:
        nome.pop(0)
    while nome and sem_acento(nome[-1]).upper() in CONECTORES:
        nome.pop()
    validos = [n for n in nome if sem_acento(n).upper() not in CONECTORES]
    if len(validos) < 2 or len(nome) > 7 or len(sem_acento(validos[0]).strip(".")) < 3:
        return None
    return " ".join(nome).strip(" .-–")


CARGO_C = re.compile(CARGO_RE + r"|Respondendo\s+pel[ao]\s+Secretaria\s+(?:Municipal\s+)?de\s+Sa[úu]de", re.I)
NOMEACAO_RE = re.compile(
    r"\b(?P<ato>nomear|nomeia|nomeio|nomeado|nomeada|designar|designa|exonerar|exonera|exonero|exonerado|exonerada)\b"
    r"(?P<meio>[^;]{0,260}?)"
    r"(?:cargo|fun[çc][ãa]o)[^;]{0,40}?" + CARGO_RE,
    re.I | re.S)
APARTIR_RE = re.compile(r"a\s+partir\s+de\s+(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})", re.I)
PERIODO_RE = re.compile(r"per[íi]odo\s+de\s+(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})\s+(?:a|até)\s+(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})", re.I)


def _data_br(d, m, a):
    a = int(a) + (2000 if len(a) == 2 else 0)
    try:
        return date(a, int(m), int(d)).isoformat()
    except ValueError:
        return None


def extrair_assinaturas(docs: list[tuple[dict, str]], cidade: str = "") -> tuple[list[dict], list[dict]]:
    """Retorna (assinaturas, atos). Lê o texto integral de cada diário."""
    obs, atos = [], []
    tok_cidade = set(chave_nome(cidade).split()) - CONECTORES
    for g, texto in docs:
        if not texto or not re.search(r"Sa[úu]de", texto):
            continue
        texto = texto.replace("\ufffd", "ti")  # ligadura "ti" perdida na extração do PDF ("a par�r")
        url = g.get("url") or g.get("txt_url")
        linhas_cont = Counter()
        exemplo = {}
        for m in CARGO_C.finditer(texto):
            ini_linha = texto.rfind("\n", 0, m.start()) + 1
            prefixo = texto[ini_linha:m.start()]
            if not prefixo.strip(" \t–—-,:"):
                # nome na linha anterior (bloco de assinatura)
                fim_ant = ini_linha - 1
                k = fim_ant
                while k > 0 and texto[k - 1] in " \t\r\n":
                    k -= 1
                ini_ant = texto.rfind("\n", 0, k) + 1
                prefixo = texto[ini_ant:k]
                if len(prefixo) > 90:
                    continue
            elif len(prefixo) > 140:
                prefixo = prefixo[-140:]
            depois = texto[m.end():m.end() + 60]
            if re.match(r"[ \t]*(Adjunt|da\s+Mulher|e\s+Assist|Ambiental|Animal|Indígena|do\s+Estado|Estadual)", depois, re.I):
                continue
            if re.search(r"(?i)\b(adjunt[oa]|estadual|do estado)\b", prefixo[-25:]):
                continue
            pref_limpo = re.split(r"(?i)\b(?:respondendo pel[ao]|em exerc[íi]cio|interin[oa]|substitut[oa])\b\s*$", prefixo.rstrip(" \t–—-,:"))[0]
            nome = _nome_antes(pref_limpo)
            if not nome and 0 < len(pref_limpo.split()) <= 2 and ini_linha > 0:
                # nome quebrado em duas linhas: "MARIA DA SILVA\nPAULUCI Secretária Municipal de Saúde"
                ini_ant = texto.rfind("\n", 0, ini_linha - 1) + 1
                ant = texto[ini_ant:ini_linha - 1].strip()
                if len(ant) <= 60:
                    nome = _nome_antes(ant + " " + pref_limpo)
            if not nome:
                continue
            # descarta o nome do prefeito em listas "Prefeito FULANO / Secretário de Saúde BELTRANO"
            antes_nome = pref_limpo[:max(0, pref_limpo.rfind(nome.split()[0]))]
            if re.search(r"(?i)prefeit[oa](?:\s+municipal)?\s*[:\-–]?\s*$", antes_nome):
                continue
            # tira o nome da cidade colado na frente ("Florianópolis, 03 de abril... FULANO")
            partes = nome.split()
            while len(partes) > 2 and chave_nome(partes[0]) in tok_cidade:
                partes.pop(0)
            nome = limpar_titulo(" ".join(partes))
            if len([p for p in nome.split() if sem_acento(p).upper() not in CONECTORES]) < 2:
                continue
            ctx = prefixo[-40:] + " " + m.group(0) + " " + depois.split("\n")[0] + " " + depois[:40]
            interino = bool(INTERINO_RE.search(ctx))
            kn = chave_nome(nome)
            linhas_cont[(kn, interino)] += 1
            exemplo.setdefault((kn, interino), (nome, re.sub(r"\s+", " ", texto[max(0, m.start() - 100):m.end() + 40])))
        for (kn, interino), n in linhas_cont.items():
            nome, trecho = exemplo[(kn, interino)]
            obs.append(dict(data=g["date"], nome=nome, interino=interino, n=n, trecho=mascarar(trecho), url=url))
        # atos de nomeação / exoneração
        plano = re.sub(r"\s+", " ", texto)
        for m in NOMEACAO_RE.finditer(plano):
            meio = m.group("meio")
            if re.search(r"(?i)adjunt|diretor|coordenador|assessor|chefe|gerente|conselho", meio):
                continue
            cands = re.findall(r"(?:[A-ZÀ-Ü][A-ZÀ-Ü'\.]+|[A-ZÀ-Ü][a-zà-ü'\.]+)(?:\s+(?:d[aeo]s?|e|D[AEO]S?|E|[A-ZÀ-Ü][\wÀ-ü'\.]+)){1,6}", meio)
            cands = [c for c in (_nome_antes(c) for c in cands) if c]
            if not cands:
                continue
            nome = max(cands, key=len)
            ap = APARTIR_RE.search(plano[m.start():m.end() + 160])
            efetivo = None
            if ap:
                dd, mm, aa = ap.groups()
                aa = int(aa) + (2000 if len(aa) == 2 else 0)
                try:
                    efetivo = date(aa, int(mm), int(dd)).isoformat()
                except ValueError:
                    pass
            ctx_ato = plano[max(0, m.start() - 160):m.end() + 200]
            fim_ef = None
            per = PERIODO_RE.search(plano[m.start():m.end() + 200])
            if per:
                efetivo, fim_ef = _data_br(*per.groups()[:3]), _data_br(*per.groups()[3:])
            ato = m.group("ato").lower()
            if re.search(r"(?i)cessa[rd]?\s+os\s+efeitos|tornar\s+sem\s+efeito|revoga", plano[max(0, m.start() - 160):m.start()]):
                tipo = "fim_designacao"
            elif ato.startswith("exoner"):
                tipo = "exoneracao"
            elif ato.startswith("design") or re.search(r"(?i)responder|no\s+per[íi]odo\s+de|substitu", m.group(0)):
                tipo = "designacao"
            else:
                tipo = "nomeacao"
            atos.append(dict(data=g["date"], efetivo=efetivo, efetivo_fim=fim_ef, tipo=tipo, nome=limpar_titulo(nome),
                             trecho=mascarar(plano[max(0, m.start() - 60):m.end() + 80]), url=url))
    return obs, atos


# ----------------------------------------------------------------------------- agrupamento de nomes
def _tokens(k: str) -> list[str]:
    return [t for t in k.split() if t not in CONECTORES]


def _parecidos(a: str, b: str) -> bool:
    a, b = chave_nome(a), chave_nome(b)
    if a == b:
        return True
    ta, tb = _tokens(a), _tokens(b)
    menor, maior = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    if len(menor) >= 2 and set(menor) <= set(maior):
        return True
    return SequenceMatcher(None, " ".join(ta), " ".join(tb)).ratio() >= 0.88


def agrupar_nomes(obs: list[dict]) -> dict[str, str]:
    """Mapeia chave normalizada -> nome canônico (a forma mais completa entre as frequentes)."""
    freq = Counter()
    formas = defaultdict(Counter)
    for o in obs:
        k = chave_nome(o["nome"])
        freq[k] += o.get("n", 1)
        formas[k][limpar_titulo(o["nome"])] += o.get("n", 1)
    grupos: list[list[str]] = []
    for k, _ in freq.most_common():
        for gr in grupos:
            if _parecidos(k, gr[0]):
                gr.append(k)
                break
        else:
            grupos.append([k])
    mapa = {}
    for gr in grupos:
        topo = max(freq[k] for k in gr)
        cand = [k for k in gr if freq[k] >= 0.1 * topo]
        canon_k = max(cand, key=lambda k: (len(_tokens(k)), freq[k]))
        canon = titulo(formas[canon_k].most_common(1)[0][0])
        for k in gr:
            mapa[k] = canon
    return mapa


# ----------------------------------------------------------------------------- períodos
@dataclass
class Periodo:
    nome: str
    tipo: str  # Titular | Interino(a)
    primeira_assinatura: date
    ultima_assinatura: date
    n_publicacoes: int
    dias_com_assinatura: int
    url_primeira: str = ""
    url_ultima: str = ""
    data_entrada: date | None = None
    data_saida: date | None = None
    fonte_entrada: str = "Primeira assinatura encontrada"
    fonte_saida: str = "Última assinatura encontrada"
    observacao: str = ""
    ato_nomeacao: str = ""
    ato_nomeacao_url: str = ""
    ato_exoneracao: str = ""
    ato_exoneracao_url: str = ""
    em_cargo: bool = False
    trechos: list = field(default_factory=list)


@dataclass
class _Run:
    nome: str
    ini: date
    fim: date
    datas: set
    obs: list

    def dur(self) -> int:
        return (self.fim - self.ini).days


def _runs_por_dominancia(obs: list[dict]) -> list[_Run]:
    """Para cada dia com diário, quem mais assina como secretário(a) 'domina' o dia.
    Dias consecutivos com o mesmo dominante formam um bloco (run)."""
    peso = defaultdict(Counter)
    por_dia = defaultdict(list)
    for o in obs:
        peso[o["data"]][o["canon"]] += o.get("n", 1) * (0.35 if o["interino"] else 1.0)
        por_dia[o["data"]].append(o)
    runs: list[_Run] = []
    for d in sorted(peso):
        dom = peso[d].most_common(1)[0][0]
        dd = para_data(d)
        os_ = [o for o in por_dia[d] if o["canon"] == dom]
        if runs and runs[-1].nome == dom:
            runs[-1].fim = dd
            runs[-1].datas.add(d)
            runs[-1].obs += os_
        else:
            runs.append(_Run(dom, dd, dd, {d}, os_))
    return runs


def _fundir(runs: list[_Run]) -> list[_Run]:
    out: list[_Run] = []
    for r in runs:
        if out and out[-1].nome == r.nome:
            out[-1].fim, out[-1].datas, out[-1].obs = r.fim, out[-1].datas | r.datas, out[-1].obs + r.obs
        else:
            out.append(r)
    return out


def _periodo_de(r: _Run, tipo: str, obs_txt: str = "") -> Periodo:
    os_ = sorted(r.obs, key=lambda o: o["data"])
    return Periodo(nome=r.nome, tipo=tipo, primeira_assinatura=r.ini, ultima_assinatura=r.fim,
                   n_publicacoes=sum(o.get("n", 1) for o in os_), dias_com_assinatura=len(r.datas),
                   url_primeira=os_[0]["url"], url_ultima=os_[-1]["url"], data_entrada=r.ini, data_saida=r.fim,
                   observacao=obs_txt,
                   trechos=[{"data": o["data"], "trecho": o["trecho"], "url": o["url"]} for o in (os_[:1] + os_[-1:])])


def montar_periodos(obs: list[dict], mapa: dict[str, str], atos: list[dict], ultima_data_diario: date,
                    max_subst: int = 75) -> list[Periodo]:
    for o in obs:
        o["canon"] = mapa[chave_nome(o["nome"])]
    # descarta nomes que aparecem em menos de 3 diários (ruído de OCR / citações)
    dias_por_nome = defaultdict(set)
    for o in obs:
        dias_por_nome[o["canon"]].add(o["data"])
    obs = [o for o in obs if len(dias_por_nome[o["canon"]]) >= 3]
    if not obs:
        return []
    runs = _runs_por_dominancia(obs)

    # 1) blocos de 1 dia isolados entre outros nomes = ruído
    runs = _fundir([r for i, r in enumerate(runs) if len(r.datas) > 1 or
                    (0 < i < len(runs) - 1 and runs[i - 1].nome == runs[i + 1].nome == r.nome)] or runs)

    # 2) substituições: bloco curto de B entre dois blocos de A => B foi interino(a) durante A
    substituicoes: list[_Run] = []
    mudou = True
    while mudou:
        mudou = False
        for i in range(1, len(runs) - 1):
            a, b, c = runs[i - 1], runs[i], runs[i + 1]
            if a.nome == c.nome != b.nome and b.dur() <= max_subst:
                substituicoes.append(b)
                runs = runs[:i - 1] + [_Run(a.nome, a.ini, c.fim, a.datas | c.datas, a.obs + c.obs)] + runs[i + 2:]
                mudou = True
                break

    designados = defaultdict(list)
    for at in atos:
        if at["tipo"] in ("designacao", "fim_designacao"):
            designados[mapa.get(chave_nome(at["nome"])) or at["nome"]].append(at)
    nomeados = {mapa.get(chave_nome(at["nome"])) or at["nome"] for at in atos if at["tipo"] == "nomeacao"}

    periodos: list[Periodo] = []
    for r in runs:
        if len(r.datas) < 3 and r.dur() < 7:
            continue
        frac_int = sum(o["interino"] for o in r.obs) / len(r.obs)
        designado = any(r.ini - timedelta(days=30) <= para_data(at["data"]) <= r.fim for at in designados.get(r.nome, []))
        if frac_int >= 0.5 or (designado and r.nome not in nomeados and r.dur() <= 180):
            periodos.append(_periodo_de(r, "Interino(a)", "Designado(a) para responder pela pasta"))
        else:
            periodos.append(_periodo_de(r, "Titular"))
    titulares = [p for p in periodos if p.tipo == "Titular"]
    for b in substituicoes:
        if len(b.datas) < 2 and not designados.get(b.nome):
            continue
        dono = next((p.nome for p in titulares if p.primeira_assinatura <= b.ini <= p.ultima_assinatura), "")
        periodos.append(_periodo_de(b, "Interino(a)", f"Substituição temporária (férias/licença) de {dono}" if dono else "Substituição temporária"))

    aplicar_atos(periodos, atos, mapa)

    periodos.sort(key=lambda p: (p.data_entrada, p.tipo != "Titular"))
    tit = [p for p in periodos if p.tipo == "Titular"]
    recentes = [p for p in tit if not p.ato_exoneracao and (ultima_data_diario - p.ultima_assinatura).days <= 60]
    if recentes:
        max(recentes, key=lambda p: p.primeira_assinatura).em_cargo = True
    elif periodos and (ultima_data_diario - periodos[-1].ultima_assinatura).days <= 30 and not periodos[-1].ato_exoneracao:
        periodos[-1].em_cargo = True
    for p in periodos:
        if p.data_entrada <= date(2023, 1, 15) and p.fonte_entrada.startswith("Primeira"):
            p.observacao = (p.observacao + "; " if p.observacao else "") + "Já ocupava o cargo antes de 2023 (início da coleta)"
    return periodos


# ----------------------------------------------------------------------------- atos formais
def aplicar_atos(periodos: list[Periodo], atos: list[dict], mapa: dict[str, str] | None = None) -> None:
    """Refina datas com atos de nomeação, designação e exoneração publicados no diário."""
    for p in periodos:
        meus = sorted((a for a in atos if _parecidos(a["nome"], p.nome)), key=lambda a: a["data"])
        for a in meus:
            pub = para_data(a["data"])
            ef = para_data(a["efetivo"]) if a.get("efetivo") else pub
            fim_ef = para_data(a["efetivo_fim"]) if a.get("efetivo_fim") else None
            quando = pub.strftime("%d/%m/%Y")
            if p.tipo == "Titular" and a["tipo"] == "nomeacao" and not p.ato_nomeacao and \
                    p.primeira_assinatura - timedelta(days=120) <= pub <= p.primeira_assinatura + timedelta(days=45):
                p.ato_nomeacao, p.ato_nomeacao_url = a["trecho"], a["url"]
                p.data_entrada = min(ef, p.primeira_assinatura)
                p.fonte_entrada = f"Ato de nomeação no Diário Oficial ({quando})"
            elif p.tipo != "Titular" and a["tipo"] == "designacao" and not p.ato_nomeacao and \
                    p.primeira_assinatura - timedelta(days=30) <= pub <= p.ultima_assinatura:
                p.ato_nomeacao, p.ato_nomeacao_url = a["trecho"], a["url"]
                p.data_entrada = min(ef, p.primeira_assinatura)
                p.fonte_entrada = f"Ato de designação no Diário Oficial ({quando})"
                if fim_ef and fim_ef >= p.ultima_assinatura - timedelta(days=3):
                    p.data_saida, p.fonte_saida = fim_ef, f"Fim do período fixado no ato de designação ({quando})"
            elif a["tipo"] in ("exoneracao", "fim_designacao") and not p.ato_exoneracao and \
                    p.ultima_assinatura - timedelta(days=30) <= pub <= p.ultima_assinatura + timedelta(days=120) and \
                    pub >= p.primeira_assinatura:
                p.ato_exoneracao, p.ato_exoneracao_url = a["trecho"], a["url"]
                p.data_saida = max(min(ef, pub), p.data_entrada)
                rot = "exoneração" if a["tipo"] == "exoneracao" else "encerramento da designação"
                p.fonte_saida = f"Ato de {rot} no Diário Oficial ({quando})"


# ----------------------------------------------------------------------------- pipeline
def processar(nome: str, uf: str, inicio: date, fim: date, atos: bool = True, cid: dict | None = None) -> dict:
    cid = cid or buscar_municipio(nome, uf)
    terr = cid["territory_id"]
    log(f"> {cid['territory_name']}/{cid['state_code']} (IBGE {terr}) — diários de {inicio} a {fim}")
    datas, obs, lista_atos = coletar_extratos(terr, cid["territory_name"], inicio, fim)
    log(f"  {len(datas)} diários com texto, {len(obs)} assinaturas, {len(lista_atos)} atos de nomeação/exoneração")
    base = dict(municipio=cid["territory_name"], uf=cid["state_code"], ibge=terr, diarios=len(datas),
                primeiro_diario=datas[0] if datas else None, ultimo_diario=datas[-1] if datas else None)
    if not obs:
        return {**base, "periodos": [], "atos": lista_atos}

    mapa = agrupar_nomes(obs)
    periodos = montar_periodos(obs, mapa, lista_atos if atos else [], para_data(datas[-1]))
    periodos.sort(key=lambda p: (p.em_cargo, p.data_entrada, p.tipo == "Titular"), reverse=True)  # mais atual primeiro
    return {**base, "periodos": [_periodo_json(p) for p in periodos], "atos": lista_atos}


def _periodo_json(p: Periodo) -> dict:
    d = asdict(p)
    for k, v in list(d.items()):
        if isinstance(v, date):
            d[k] = v.isoformat()
    d["trechos"] = d["trechos"][:1] + d["trechos"][-1:] if len(d["trechos"]) > 1 else d["trechos"]
    return d


# ----------------------------------------------------------------------------- Excel
def gerar_excel(resultados: list[dict], caminho: Path, data_ref: date) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Secretários"
    cab = ["Município", "UF", "Código IBGE", "Nome", "Tipo", "Data de entrada", "Data de saída",
           "Situação", "Tempo no cargo (dias)", "Observação", "Fonte da data de entrada", "Fonte da data de saída",
           "Publicações assinadas", "Primeira assinatura", "Última assinatura",
           "Ato de nomeação (link)", "Ato de exoneração (link)", "Diário da 1ª assinatura", "Diário da última assinatura"]
    ws.append(cab)
    for r in resultados:
        for p in r["periodos"]:
            ent = para_data(p["data_entrada"])
            sai = para_data(p["data_saida"]) if p["data_saida"] else None
            tempo = ((data_ref if p["em_cargo"] else sai) - ent).days
            ws.append([r["municipio"], r["uf"], r["ibge"], p["nome"], p["tipo"], ent,
                       "Em cargo" if p["em_cargo"] else sai,
                       "Em cargo" if p["em_cargo"] else "Saiu", tempo, p.get("observacao", ""),
                       p["fonte_entrada"], "—" if p["em_cargo"] else p["fonte_saida"],
                       p["n_publicacoes"], para_data(p["primeira_assinatura"]), para_data(p["ultima_assinatura"]),
                       p["ato_nomeacao_url"], p["ato_exoneracao_url"], p["url_primeira"], p["url_ultima"]])
    verde = PatternFill("solid", fgColor="D8F0DF")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0A5C63")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "DD/MM/YYYY"
        if row[7].value == "Em cargo":
            for c in row[:9]:
                c.fill = verde
    larg = [16, 5, 11, 32, 12, 13, 13, 11, 11, 40, 30, 30, 11, 13, 13, 40, 40, 40, 40]
    for i, w in enumerate(larg, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions

    rs = wb.create_sheet("Resumo por município")
    rs.append(["Município", "UF", "Titulares no período", "Interinos no período", "Trocas de titular",
               "Tempo médio de permanência dos titulares (dias)", "Secretário(a) atual", "No cargo desde",
               "Diários analisados", "Primeiro diário", "Último diário"])
    for r in resultados:
        tit = [p for p in r["periodos"] if p["tipo"] == "Titular"]
        inter = [p for p in r["periodos"] if p["tipo"] != "Titular"]
        dur = [((data_ref if p["em_cargo"] else para_data(p["data_saida"])) - para_data(p["data_entrada"])).days for p in tit]
        atual = next((p for p in r["periodos"] if p["em_cargo"]), None)
        rs.append([r["municipio"], r["uf"], len(tit), len(inter), max(0, len(tit) - 1),
                   round(sum(dur) / len(dur)) if dur else None,
                   atual["nome"] if atual else "Não identificado",
                   para_data(atual["data_entrada"]) if atual else None,
                   r["diarios"], para_data(r["primeiro_diario"]) if r.get("primeiro_diario") else None,
                   para_data(r["ultimo_diario"]) if r.get("ultimo_diario") else None])
    for c in rs[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="0A5C63")
        c.alignment = Alignment(wrap_text=True)
    for i, w in enumerate([16, 5, 12, 12, 12, 18, 30, 14, 11, 13, 13], 1):
        rs.column_dimensions[get_column_letter(i)].width = w
    for row in rs.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "DD/MM/YYYY"

    ev = wb.create_sheet("Evidências")
    ev.append(["Município", "UF", "Nome", "Data do diário", "Trecho", "Link do diário"])
    for r in resultados:
        for p in r["periodos"]:
            for t in p["trechos"]:
                ev.append([r["municipio"], r["uf"], p["nome"], para_data(t["data"]), t["trecho"], t["url"]])
            if p["ato_nomeacao"]:
                ev.append([r["municipio"], r["uf"], p["nome"], para_data(p["data_entrada"]), "NOMEAÇÃO: " + p["ato_nomeacao"], p["ato_nomeacao_url"]])
            if p["ato_exoneracao"]:
                ev.append([r["municipio"], r["uf"], p["nome"], para_data(p["data_saida"]), "EXONERAÇÃO: " + p["ato_exoneracao"], p["ato_exoneracao_url"]])
    for c in ev[1]:
        c.font = Font(bold=True)
    for i, w in enumerate([16, 5, 30, 13, 100, 50], 1):
        ev.column_dimensions[get_column_letter(i)].width = w
    for row in ev.iter_rows(min_row=2):
        row[3].number_format = "DD/MM/YYYY"

    mt = wb.create_sheet("Metodologia")
    for linha in [
        "Fonte: Diários Oficiais municipais indexados pelo Querido Diário (Open Knowledge Brasil) — https://queridodiario.org.br",
        f"Período consultado: a partir de 01/01/2023 até {data_ref:%d/%m/%Y}. Planilha gerada em {datetime.now():%d/%m/%Y %H:%M}.",
        "Data de entrada: data do ato de nomeação quando encontrado; senão, data da primeira publicação assinada como Secretário(a) Municipal de Saúde.",
        "Data de saída: data do ato de exoneração quando encontrado; senão, data da última publicação assinada.",
        "'Em cargo': titular cuja assinatura aparece nos 60 dias anteriores ao diário mais recente disponível.",
        "Interino(a): quem assina 'respondendo pela', 'em exercício', 'interino(a)' ou 'substituto(a)', ou titular com poucas assinaturas dentro do período de outro titular.",
        "Quem já ocupava o cargo antes de 2023 aparece com entrada na primeira publicação de 2023 (início da janela de coleta).",
        "Limitações: depende da cobertura do Querido Diário e da qualidade do texto extraído dos PDFs; recomenda-se conferir os links de evidência.",
    ]:
        mt.append([linha])
    mt.column_dimensions["A"].width = 160
    wb.save(caminho)


# ----------------------------------------------------------------------------- CLI
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--municipio")
    ap.add_argument("--uf")
    ap.add_argument("--inicio", default="2023-01-01")
    ap.add_argument("--fim", default=date.today().isoformat())
    ap.add_argument("--teste", action="store_true", help="roda os 3 municípios de teste")
    ap.add_argument("--sem-atos", action="store_true", help="não busca atos de nomeação/exoneração")
    ap.add_argument("--saida", default="dados")
    ap.add_argument("--combinar", action="store_true",
                    help="só junta os JSON por município já gerados na pasta de saída em uma planilha única")
    a = ap.parse_args()
    ini, fim = para_data(a.inicio), para_data(a.fim)
    if a.combinar:
        out = Path(a.saida)
        resultados = [json.loads(p.read_text(encoding="utf-8")) for p in sorted(out.glob("[0-9]*.json"))]
        (out / "secretarios_saude.json").write_text(json.dumps(resultados, ensure_ascii=False, indent=1), encoding="utf-8")
        gerar_excel(resultados, out / "secretarios_saude.xlsx", fim)
        log(f"Combinados {len(resultados)} municípios em {out.resolve()}")
        return
    alvos = MUNICIPIOS_TESTE if a.teste or not a.municipio else [(a.municipio, a.uf)]
    out = Path(a.saida)
    out.mkdir(exist_ok=True)
    resultados = []
    for nome, uf in alvos:
        r = processar(nome, uf, ini, fim, atos=not a.sem_atos)
        r["consulta"] = {"inicio": ini.isoformat(), "fim": fim.isoformat(), "gerado_em": datetime.now().isoformat(timespec="minutes")}
        resultados.append(r)
        (out / f"{r['ibge']}.json").write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
    nome_base = "secretarios_saude" if len(resultados) > 1 else f"secretarios_saude_{resultados[0]['ibge']}"
    gerar_excel(resultados, out / f"{nome_base}.xlsx", fim)
    for r in resultados:
        log(f"\n{r['municipio']}/{r['uf']}:")
        for p in r["periodos"]:
            log(f"  {p['tipo']:12} {p['nome']:36} {p['data_entrada']} -> {'EM CARGO' if p['em_cargo'] else p['data_saida']}  ({p['n_publicacoes']} pub.) {p['fonte_entrada'][:22]} | {p['fonte_saida'][:24]} | {p['observacao'][:60]}")
    log(f"\nArquivos em {out.resolve()}")


if __name__ == "__main__":
    main()
