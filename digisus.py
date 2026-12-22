"""
Coletor histórico do DigiSUS Gestor — Módulo Planejamento (Ministério da Saúde).

Fonte oficial e pública: https://digisusgmp.saude.gov.br/v1.5/transparencia/downloads
Todo município é obrigado a publicar no DigiSUS os Relatórios Detalhados do Quadrimestre
Anterior (RDQA, 3 por ano) e o Relatório Anual de Gestão (RAG). Cada PDF gerado pelo sistema
traz a seção "1.3. Informações da Gestão" com o(a) "Secretário(a) de Saúde em Exercício" e a
"Data da consulta" ao cadastro do SIOPS — um retrato congelado de quem ocupava o cargo
naquela data. Juntando os relatórios de 2023 em diante, reconstrói-se a linha do tempo.

Guardamos apenas: data da consulta, nome do(a) secretário(a), nome do(a) prefeito(a),
documento, link e o e-mail do(a) secretário(a) declarado no quadro ("E-mail secretário(a)").
Telefones NÃO são armazenados.

Uso:
    python digisus.py --ufs MG ES RJ SP                     # tudo (retoma de onde parou)
    python digisus.py --ufs SP --shard 0 --shards 8 --max-minutos 300
    python digisus.py --municipios 330455 350950            # códigos IBGE de 6 dígitos
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import logging
import re
import unicodedata
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import requests
from pypdf import PdfReader

logging.disable(logging.WARNING)  # pypdf avisa muito sobre o miolo zerado dos PDFs parciais
TODAS_UFS = ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"]

API = "https://digisusgmp.saude.gov.br/v1.5/transparencia/downloads/list"
FASES = (2, 9)  # ciclos municipais de gestão 2022–2025 e 2026–2029 (a fase 7 é o ciclo dos estados)
DESDE = "2023-01-01"
SAIDA = Path(__file__).with_name("dados") / "digisus"
HEAD = {"User-Agent": "painel-rotatividade-saude/1.0 (pesquisa)", "Accept": "application/json"}
SESS = requests.Session()


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def _get(url: str, params: dict | None = None, tentativas: int = 5, binario: bool = False):
    for i in range(tentativas):
        try:
            r = SESS.get(url, params=params, headers=HEAD, timeout=120)
            if r.status_code == 200:
                if binario:
                    return r.content
                return r.json() if r.text.strip() else None
            if r.status_code == 404:
                return None
        except (requests.RequestException, ValueError):
            pass
        time.sleep(3 * (i + 1))
    raise RuntimeError(f"DigiSUS não respondeu: {url} {params}")


def listar_relatorios(uf: str, ibge6: str, falhas: list | None = None) -> list[dict]:
    """Relatórios do município desde 2023. Se a lista de um ciclo falhar (o servidor devolve
    erro 500 para alguns municípios), segue com os outros ciclos e anota a falha em `falhas`."""
    docs = {}
    for fase in FASES:
        try:
            d = _get(API, {"co_fase": fase, "sg_uf": uf, "co_municipio_ibge": ibge6})
        except RuntimeError:
            if falhas is None:
                raise
            falhas.append(fase)
            continue
        for p in (d or {}).get("projetos") or []:
            tipo = p["tipo"]["ds_projeto_tipo"]
            if "RDQA" not in tipo and tipo != "RAG":
                continue
            for doc in p.get("documentos") or []:
                url = doc.get("ds_url_download_documento") or ""
                emis = (doc.get("dt_emissao") or "")[:10]
                if ("/relatorio/rdaq/" in url or "/relatorio/rag/" in url) and emis >= DESDE:
                    docs[url] = {"documento": f"{tipo} {p['nu_ano_exercicio']}", "emissao": emis, "url": url}
    return sorted(docs.values(), key=lambda d: d["emissao"])


# Dois formatos do quadro "1.3 Informações da Gestão":
#   "Secretário(a) de Saúde em Exercício NOME"          → quem estava no cargo na data da consulta
#   "Secretário(a) de Saúde cadastrado no período NOME" → quem estava cadastrado no período de referência
SEC_RE = re.compile(r"Secret[áa]rio\(a\)\s+de\s+Sa[úu]de\s+(em\s+Exerc[íi]cio|cadastrad[oa]\s+no\s+per[íi]odo)\s+([^\n]+)")
REF_RE = re.compile(r"Per[íi]odo de refer[êe]ncia:\s*(\d{2})/(\d{2})/(\d{4})\s*-\s*(\d{2})/(\d{2})/(\d{4})")
VERSAO_LEITOR = 2
PREF_RE = re.compile(r"Prefeito\(a\)\s+(.+)")
EMAIL_RE = re.compile(r"E-mail\s+secret[áa]rio\(a\)\s+([\w.+-]+@[\w-]+(?:\.[\w-]+)+)", re.I)
DATA_RE = re.compile(r"Data da consulta:\s*(\d{2})/(\d{2})/(\d{4})")


CABECA, CAUDA = 393_216, 196_608  # bytes baixados do início e do fim de cada PDF


def _parcial(url: str) -> bytes | None:
    """Baixa só o início (páginas 1–8, onde fica o quadro 1.3) e o fim (xref, catálogo, fontes)
    do PDF e preenche o meio com zeros, mantendo os offsets. Os relatórios têm ~1,5 MB e o
    quadro aparece nas primeiras páginas: isso reduz o download em ~70%."""
    for i in range(4):
        try:
            r = SESS.get(url, headers={**HEAD, "Range": f"bytes=0-{CABECA - 1}"}, timeout=120)
            if r.status_code == 200:
                return r.content  # servidor ignorou o Range: veio o arquivo inteiro
            if r.status_code == 404:
                return None
            if r.status_code != 206:
                raise requests.RequestException(r.status_code)
            total = int(r.headers["Content-Range"].rsplit("/", 1)[1])
            if total <= CABECA + CAUDA:
                return _get(url, binario=True)
            c = SESS.get(url, headers={**HEAD, "Range": f"bytes=-{CAUDA}"}, timeout=120)
            if c.status_code != 206:
                raise requests.RequestException(c.status_code)
            return r.content + b"\0" * (total - CABECA - CAUDA) + c.content
        except (requests.RequestException, KeyError, ValueError):
            time.sleep(3 * (i + 1))
    return None


def ler_pdf(doc: dict) -> dict | None:
    pdf = _parcial(doc["url"])
    r = _interpretar(pdf, doc) if pdf else None
    if r is None:  # quadro não encontrado no pedaço baixado: baixa o PDF inteiro
        pdf = _get(doc["url"], binario=True)
        r = _interpretar(pdf, doc) if pdf else None
    return r


def _interpretar(pdf: bytes, doc: dict) -> dict | None:
    try:
        leitor = PdfReader(io.BytesIO(pdf), strict=False)
        capa = leitor.pages[0].extract_text() or ""
        if "MUNICÍPIO:" not in capa.upper():  # relatório estadual: ignora
            return None
        for pg in leitor.pages[:8]:
            t = pg.extract_text() or ""
            sec = SEC_RE.search(t)
            if not sec:
                continue
            bloco = t[max(0, sec.start() - 300): sec.end() + 900]
            pref = PREF_RE.search(bloco)
            dat = DATA_RE.search(t, sec.end())
            ref = REF_RE.search(t[sec.end(): sec.end() + 900])
            nome = sec.group(2).strip()
            if not nome or nome.lower().startswith(("informação indisponível", "e-mail")):
                nome = ""
            consulta = f"{dat.group(3)}-{dat.group(2)}-{dat.group(1)}" if dat else doc["emissao"]
            em = EMAIL_RE.search(t[sec.end(): sec.end() + 400])
            r = {**doc, "secretario": nome, "prefeito": pref.group(1).strip() if pref else "",
                 "email": em.group(1).lower().rstrip(".") if em else "",
                 "data_consulta": consulta, "formato": "exercicio" if "xerc" in sec.group(1) else "periodo",
                 "data_registro": consulta}
            if ref:
                r["periodo_ref"] = [f"{ref.group(3)}-{ref.group(2)}-{ref.group(1)}", f"{ref.group(6)}-{ref.group(5)}-{ref.group(4)}"]
                if r["formato"] == "periodo":  # nome vale para o período, não para a data (tardia) da consulta
                    r["data_registro"] = min(r["periodo_ref"][1], consulta)
            return r
    except Exception:  # noqa: BLE001 — PDF corrompido não interrompe a coleta
        return None
    return None


def _chave(nome: str) -> str:
    return re.sub(r"[^A-Z]", "", unicodedata.normalize("NFD", nome.upper()).encode("ascii", "ignore").decode())


def completar_emails(ibge6: str, por_nome: int = 2) -> int:
    """Relatórios lidos antes de o leitor guardar e-mails: para cada secretário(a) sem e-mail,
    relê o relatório mais recente dele(a) (até `por_nome` tentativas). Basta um por pessoa."""
    arq = SAIDA / f"{ibge6}.json"
    if not arq.exists():
        return 0
    d = json.loads(arq.read_text(encoding="utf-8"))
    grupos = {}
    for r in d["retratos"]:
        grupos.setdefault(_chave(r["secretario"]), []).append(r)
    lidos = 0
    for rs in grupos.values():
        if any(r.get("email") for r in rs):
            continue
        for r in sorted((r for r in rs if "email" not in r), key=lambda r: r.get("data_registro", r["data_consulta"]), reverse=True)[:por_nome]:
            novo = ler_pdf(r)
            lidos += 1
            r["email"] = (novo or {}).get("email", "")
            if r["email"]:
                break
    if lidos:
        arq.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    return lidos


def coletar_municipio(uf: str, ibge6: str) -> int:
    SAIDA.mkdir(parents=True, exist_ok=True)
    arq = SAIDA / f"{ibge6}.json"
    atual = json.loads(arq.read_text(encoding="utf-8")) if arq.exists() else {"retratos": [], "lidos": []}
    lidos = set(atual["lidos"])
    if atual.get("versao_leitor", 1) < VERSAO_LEITOR:  # relê PDFs que a versão anterior não entendeu
        lidos &= {r["url"] for r in atual["retratos"]}
        atual["versao_leitor"] = VERSAO_LEITOR
    falhas = []
    novos = [d for d in listar_relatorios(uf, ibge6, falhas) if d["url"] not in lidos]
    if len(falhas) == len(FASES):
        raise RuntimeError("DigiSUS não devolveu a lista de relatórios de nenhum ciclo")
    atual["ciclos_com_erro"] = falhas  # município volta para o início da fila na próxima execução
    with ThreadPoolExecutor(4) as ex:
        for doc, ret in zip(novos, ex.map(ler_pdf, novos)):
            lidos.add(doc["url"])
            if ret and ret["secretario"]:
                atual["retratos"].append(ret)
    atual["retratos"].sort(key=lambda r: (r.get("data_registro", r["data_consulta"]), r["emissao"]))
    atual["lidos"] = sorted(lidos)
    atual["atualizado_em"] = datetime.now().isoformat(timespec="minutes")
    arq.write_text(json.dumps(atual, ensure_ascii=False, indent=1), encoding="utf-8")
    completar_emails(ibge6)
    return len(novos)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ufs", nargs="+", default=TODAS_UFS)
    ap.add_argument("--municipios", nargs="*", help="códigos IBGE de 6 dígitos")
    ap.add_argument("--shard", type=int, default=0)
    ap.add_argument("--shards", type=int, default=1)
    ap.add_argument("--max-minutos", type=float, default=10_000)
    ap.add_argument("--dias-atualizacao", type=int, default=7)
    ap.add_argument("--reverso", action="store_true", help="começa pelo fim da fila (coleta local em paralelo ao Actions)")
    ap.add_argument("--emails", action="store_true", help="só completa os e-mails dos secretários já coletados")
    a = ap.parse_args()
    with (Path(__file__).with_name("dados") / "municipios.csv").open(encoding="utf-8") as f:
        ms = [m for m in csv.DictReader(f) if m["uf"] in [u.upper() for u in a.ufs]]
    if a.municipios:
        ms = [m for m in ms if m["ibge6"] in a.municipios]
    ms = [m for i, m in enumerate(sorted(ms, key=lambda m: m["ibge6"])) if i % a.shards == a.shard]

    def prioridade(m):
        arq = SAIDA / f"{m['ibge6']}.json"
        if not arq.exists():
            return (0, "")
        d = json.loads(arq.read_text(encoding="utf-8"))
        if d.get("versao_leitor", 1) < VERSAO_LEITOR or d.get("ciclos_com_erro"):  # refazer
            return (0, "")
        return (1, d.get("atualizado_em", ""))

    if a.emails:
        t0, total = time.time(), 0
        with ThreadPoolExecutor(6) as ex:
            for m, n in zip(ms, ex.map(lambda m: completar_emails(m["ibge6"]), ms)):
                total += n
                if n:
                    log(f"  {m['municipio']}/{m['uf']}: {n} relatórios relidos para e-mail")
        log(f"E-mails: {total} relatórios relidos em {(time.time() - t0) / 60:.0f} min")
        return

    fila = sorted(ms, key=prioridade)
    if a.reverso:
        fila = sorted(ms, key=lambda m: (prioridade(m)[0], m['ibge6']), reverse=False)
        fila = [m for m in fila if prioridade(m)[0] == 0][::-1] + [m for m in fila if prioridade(m)[0] == 1]
    t0, feitos = time.time(), 0
    log(f"DigiSUS: {len(fila)} municípios na fila (fatia {a.shard + 1}/{a.shards})")
    for m in fila:
        if (time.time() - t0) / 60 > a.max_minutos:
            log("Limite de tempo atingido; o restante fica para a próxima execução.")
            break
        p = prioridade(m)
        if p[0] == 1 and (datetime.now() - datetime.fromisoformat(p[1])).days < a.dias_atualizacao:
            continue
        try:
            n = coletar_municipio(m["uf"], m["ibge6"])
            feitos += 1
            r = json.loads((SAIDA / f"{m['ibge6']}.json").read_text(encoding="utf-8"))["retratos"]
            nomes = list(dict.fromkeys(x["secretario"] for x in r))
            log(f"  {m['municipio']}/{m['uf']}: {n} relatórios novos; secretários: {' → '.join(nomes)}")
        except Exception as e:  # noqa: BLE001
            log(f"  ERRO {m['municipio']}/{m['uf']}: {e}")
    log(f"{feitos} municípios atualizados em {(time.time() - t0) / 60:.0f} min")


if __name__ == "__main__":
    main()
