"""
Consolida as fontes oficiais em uma única base de secretários(as) municipais de saúde.

Fontes (em ordem de precisão das datas):
  1. Diários Oficiais municipais (via Querido Diário) — data exata do ato de nomeação/exoneração
     ou da primeira/última assinatura. Arquivos: dados/<ibge7>.json (raspador.py / lote.py).
  2. DigiSUS Gestor (RDQA/RAG) — retratos datados do(a) secretário(a) em exercício desde 2023,
     para todos os municípios. Arquivos: dados/digisus/<ibge6>.json (digisus.py).
  3. SIOPS — cadastro atual (quem está em cargo) e histórico de mudanças a partir da 1ª coleta.
     Arquivos: dados/siops/cadastro_atual.csv e historico.csv (siops.py).

Saídas:
  dados/secretarios_saude.json   base completa (um registro por município)
  dados/secretarios_saude.xlsx   planilha (Secretários, Resumo por município, Fontes, Metodologia)
  site/dados.json                dados do painel web
  site/secretarios_saude.xlsx    planilha para download no painel

Uso:  python consolidar.py
"""
from __future__ import annotations

import csv
import json
import re
import shutil
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from raspador import _parecidos, chave_nome, para_data, titulo

BASE = Path(__file__).parent
DADOS = BASE / "dados"
SITE = BASE / "site"
HOJE = date.today()
INICIO = date(2023, 1, 1)

FONTES = [
    {"id": "digisus", "nome": "DigiSUS Gestor — Módulo Planejamento (Ministério da Saúde): RDQA e RAG",
     "url": "https://digisusgmp.saude.gov.br/v1.5/transparencia/downloads",
     "o_que_fornece": "Cada relatório quadrimestral (RDQA) e anual (RAG) registra o(a) 'Secretário(a) de Saúde em "
                      "Exercício' e a data da consulta ao cadastro — retratos datados desde 2023 para todos os municípios.",
     "precisao": "Intervalo entre dois relatórios (em geral 1 a 4 meses)."},
    {"id": "siops", "nome": "SIOPS — cadastro de prefeitos e secretários de saúde (Ministério da Saúde)",
     "url": "http://siops.datasus.gov.br/consconselho.php",
     "o_que_fornece": "Secretário(a) de saúde atualmente declarado(a) por cada município. Coletado a cada 6 horas pelo "
                      "GitHub Actions; cada mudança fica registrada com a data da coleta.",
     "precisao": "Data da coleta em que a mudança apareceu (monitoramento contínuo)."},
    {"id": "diarios", "nome": "Diários Oficiais municipais — acervo Querido Diário (Open Knowledge Brasil)",
     "url": "https://queridodiario.org.br",
     "o_que_fornece": "Atos de nomeação, designação e exoneração; assinaturas diárias; interinos e substituições.",
     "precisao": "Dia exato (data do ato ou da publicação)."},
    {"id": "ibge", "nome": "Códigos de municípios (IBGE)", "url": "https://servicodados.ibge.gov.br/api/v1/localidades/municipios",
     "o_que_fornece": "Código, nome e UF de todos os municípios do Brasil (lista atualizada automaticamente).", "precisao": "—"},
]


SEM_SECRETARIA_MUNICIPAL = {
    "5300108": "Brasília não tem secretaria municipal de saúde: a gestão é da Secretaria de Estado de Saúde do Distrito Federal.",
    "2607604": "Fernando de Noronha é distrito estadual administrado por Pernambuco e não tem secretaria municipal de saúde.",
}

_ACENTOS = json.loads((Path(__file__).with_name("dados") / "correcoes_acentos.json").read_text(encoding="utf-8"))


def corrigir(nome: str) -> str:
    """Restaura acentos que o cadastro do SIOPS perdeu ('JOS¿' → 'JOSÉ'), palavra a palavra."""
    return re.sub(r"[^\s]*¿[^\s]*", lambda m: _ACENTOS.get(m.group(0).upper(), m.group(0)), (nome or "").strip())


# ----------------------------------------------------------------------------- DigiSUS + SIOPS
def depurar_retratos(rs: list[dict]) -> list[dict]:
    """O município pode corrigir o cadastro do SIOPS depois. Para cada data, vale a informação
    mais recente sobre ela: um relatório com período de referência consultado depois
    prevalece sobre retratos (do mesmo período) consultados antes, e vice-versa."""
    refs = [r for r in rs if r.get("periodo_ref") and r.get("formato") == "periodo"]

    def cobertura(d):
        return [x for x in refs if x["periodo_ref"][0] <= d <= x["periodo_ref"][1]]

    saida = []
    for r in rs:
        d = r.get("data_registro", r["data_consulta"])
        if any(x["data_consulta"] > r["data_consulta"] and chave_nome(x["secretario"]) != chave_nome(r["secretario"])
               for x in cobertura(d)):
            continue  # superado por informação posterior sobre o mesmo período
        saida.append(r)
    return saida


_FIM_QUAD = {"1": "04-30", "2": "08-31", "3": "12-31"}


def fim_referencia(r: dict) -> str | None:
    """Último dia do período a que o relatório se refere (RDQA: quadrimestre; RAG: ano)."""
    if r.get("periodo_ref"):
        return r["periodo_ref"][1]
    m = re.search(r"(\d)º RDQA (\d{4})", r["documento"])
    if m:
        return f"{m.group(2)}-{_FIM_QUAD[m.group(1)]}"
    m = re.search(r"RAG (\d{4})", r["documento"])
    return f"{m.group(1)}-12-31" if m else None


_INI_QUAD = {"1": "01-01", "2": "05-01", "3": "09-01"}


def inicio_referencia(r: dict) -> str | None:
    if r.get("periodo_ref"):
        return r["periodo_ref"][0]
    m = re.search(r"(\d)º RDQA (\d{4})", r["documento"])
    if m:
        return f"{m.group(2)}-{_INI_QUAD[m.group(1)]}"
    m = re.search(r"RAG (\d{4})", r["documento"])
    return f"{m.group(1)}-01-01" if m else None


def datar_retratos(rs: list[dict]) -> list[dict]:
    """Define a data a que cada retrato se refere. Relatórios gerados com atraso (consulta mais
    de 90 dias depois do fim do período) trazem quem estava cadastrado NO PERÍODO — vários
    relatórios de anos diferentes gerados no mesmo dia mostram nomes diferentes. Nesses casos o
    retrato vale para o fim do período. Para um mesmo período, vale o relatório emitido por último."""
    saida = {}
    for r in rs:
        ini = inicio_referencia(r)
        if ini and r["data_consulta"] < ini:
            continue  # consulta anterior ao próprio período do relatório: retrato velho copiado pelo sistema
        data = r.get("data_registro", r["data_consulta"])
        fim = fim_referencia(r)
        if fim and r["data_consulta"] > (para_data(fim) + timedelta(days=90)).isoformat():
            data = fim
        r = dict(r, data_registro=data)
        chave = (data, fim or data)
        if chave not in saida or (r["emissao"], r["data_consulta"]) >= (saida[chave]["emissao"], saida[chave]["data_consulta"]):
            saida[chave] = r
    return sorted(saida.values(), key=lambda r: (r["data_registro"], r["emissao"]))


def carregar_retratos() -> dict[str, list[dict]]:
    """Retratos datados de quem era o(a) secretário(a): relatórios do DigiSUS (histórico)
    + histórico de coletas do cadastro do SIOPS (monitoramento a partir da 1ª coleta)."""
    por_mun = defaultdict(list)
    for arq in (DADOS / "digisus").glob("*.json"):
        brutos = json.loads(arq.read_text(encoding="utf-8"))["retratos"]
        # e-mail de cada pessoa: o mais recente declarado nos relatórios em que ela aparece
        emails = {}
        for r in sorted(brutos, key=lambda r: r.get("data_registro", r["data_consulta"])):
            if r.get("email"):
                emails[chave_nome(r["secretario"])] = r["email"]
        for r in datar_retratos(depurar_retratos(brutos)):
            ref = r.get("periodo_ref")
            doc = (f"{r['documento']} (cadastro do período {br(ref[0])} a {br(ref[1])}, consultado em {br(r['data_consulta'])})"
                   if ref and r.get("formato") == "periodo" else
                   f"{r['documento']} (cadastro do período, consultado em {br(r['data_consulta'])})"
                   if r["data_registro"] != r.get("data_consulta") else
                   f"{r['documento']} (consulta ao cadastro em {br(r['data_consulta'])})")
            por_mun[arq.stem].append({"data": r.get("data_registro", r["data_consulta"]), "nome": corrigir(r["secretario"]),
                                      "prefeito": corrigir(r["prefeito"]), "fonte": "digisus", "doc": doc, "url": r["url"],
                                      "email": emails.get(chave_nome(r["secretario"]), "")})
    hist = DADOS / "siops" / "historico.csv"
    if hist.exists():
        with hist.open(encoding="utf-8") as f:
            for l in csv.DictReader(f):
                if l["secretario_saude"]:
                    por_mun[l["ibge6"]].append({"data": l["data_coleta"], "nome": corrigir(l["secretario_saude"]),
                                                "prefeito": corrigir(l["prefeito"]), "fonte": "siops",
                                                "doc": f"Cadastro SIOPS coletado em {br(l['data_coleta'])}",
                                                "url": "http://siops.datasus.gov.br/consconselho.php"})
    for v in por_mun.values():
        v.sort(key=lambda r: (r["data"], r["fonte"] != "digisus"))
    return por_mun


def carregar_siops_atual() -> dict[str, dict]:
    arq = DADOS / "siops" / "cadastro_atual.csv"
    if not arq.exists():
        return {}
    with arq.open(encoding="utf-8") as f:
        return {l["ibge6"]: l for l in csv.DictReader(f)}


def br(s: str) -> str:
    return "/".join(reversed(s[:10].split("-"))) if s else ""


def periodos_retratos(retratos: list[dict], atual: dict | None) -> list[dict]:
    """Retratos consecutivos com o mesmo nome formam um período. A troca aconteceu
    entre o último retrato de uma pessoa e o primeiro da seguinte."""
    rs = [r for r in retratos if r["nome"]]
    if atual and atual.get("secretario_saude"):
        rs.append({"data": atual["data_coleta"], "nome": corrigir(atual["secretario_saude"]),
                   "prefeito": corrigir(atual["prefeito"]), "fonte": "siops",
                   "doc": f"Cadastro SIOPS atual (coletado em {br(atual['data_coleta'])})",
                   "url": "http://siops.datasus.gov.br/consconselho.php", "email": atual.get("email_secretario", "")})
    rs.sort(key=lambda r: r["data"])
    blocos = []
    for r in rs:
        if blocos and _parecidos(r["nome"], blocos[-1]["nomes"].most_common(1)[0][0]):
            b = blocos[-1]
            b["nomes"][r["nome"]] += 1
            b["ult"] = r
            b["n"] += 1
            b["fontes"].add(r["fonte"])
            b["email"] = r.get("email") or b["email"]
        else:
            blocos.append({"nomes": Counter({r["nome"]: 1}), "pri": r, "ult": r, "n": 1, "fontes": {r["fonte"]}, "email": r.get("email", "")})
    out = []
    for i, b in enumerate(blocos):
        ant = blocos[i - 1]["ult"] if i else None
        prox = blocos[i + 1]["pri"] if i + 1 < len(blocos) else None
        em_cargo = prox is None and atual is not None and \
            _parecidos(b["nomes"].most_common(1)[0][0], corrigir(atual.get("secretario_saude", "")))
        fim = None if em_cargo else b["ult"]["data"]          # último registro confirmado
        if (prox["data"] if prox else fim or "9999") < INICIO.isoformat():
            continue  # saiu antes de 2023
        entrada = b["pri"]["data"]
        if ant:
            fonte_ent = f"Troca entre {br(ant['data'])} e {br(entrada)}: 1º registro em {b['pri']['doc']}"
        else:
            fonte_ent = f"Já no cargo no 1º registro disponível: {b['pri']['doc']}"
        if em_cargo:
            fonte_sai = ""
        elif prox:
            fonte_sai = f"Último registro em {br(b['ult']['data'])}; sucessor(a) registrado(a) em {br(prox['data'])}"
        else:
            fonte_sai = f"Último registro: {b['ult']['doc']}"
        out.append({
            "nome": titulo(b["nomes"].most_common(1)[0][0]), "tipo": "Titular",
            "data_entrada": entrada, "data_saida": fim, "em_cargo": em_cargo,
            "entrada_desde": ant["data"] if ant else None,      # troca ocorreu entre entrada_desde e data_entrada
            "saida_ate": prox["data"] if prox else None,         # saída ocorreu entre data_saida e saida_ate
            "precisao": "intervalo", "fonte_entrada": fonte_ent, "fonte_saida": fonte_sai,
            "registros": b["n"], "prefeito": titulo(b["pri"]["prefeito"]),
            "observacao": "Já ocupava o cargo no início de 2023" if not ant and entrada <= "2023-06-30" else "",
            "fontes": sorted(b["fontes"]), "n_publicacoes": None,
            "ato_nomeacao_url": "", "ato_exoneracao_url": "",
            "url_primeira": b["pri"]["url"], "url_ultima": b["ult"]["url"], "email": b["email"],
        })
    return out


# ----------------------------------------------------------------------------- Diários
def carregar_diarios() -> dict[str, dict]:
    out = {}
    for arq in DADOS.glob("[0-9]" * 7 + ".json"):
        r = json.loads(arq.read_text(encoding="utf-8"))
        out[str(r["ibge"])] = r
    return out


def periodos_diario(r: dict) -> list[dict]:
    out = []
    for p in r["periodos"]:
        out.append({
            "nome": p["nome"], "tipo": p["tipo"], "data_entrada": p["data_entrada"],
            "data_saida": None if p["em_cargo"] else p["data_saida"], "em_cargo": p["em_cargo"],
            "precisao": "dia", "fonte_entrada": "Diário Oficial — " + p["fonte_entrada"],
            "fonte_saida": "" if p["em_cargo"] else "Diário Oficial — " + p["fonte_saida"],
            "registros": None, "entrada_desde": None, "saida_ate": None, "prefeito": "", "observacao": p.get("observacao", ""),
            "fontes": ["diarios"], "n_publicacoes": p["n_publicacoes"],
            "ato_nomeacao_url": p.get("ato_nomeacao_url", ""), "ato_exoneracao_url": p.get("ato_exoneracao_url", ""),
            "url_primeira": p.get("url_primeira", ""), "url_ultima": p.get("url_ultima", ""), "email": "",
        })
    return out


def fundir(diario: list[dict], siops: list[dict]) -> list[dict]:
    """Diário dá a data exata; o SIOPS confirma o nome e cobre quem o diário não capturou."""
    usados = set()
    for p in diario:
        for i, s in enumerate(siops):
            if i not in usados and _parecidos(p["nome"], s["nome"]):
                usados.add(i)
                p["fontes"] = sorted({"diarios", *s["fontes"]})
                p["registros"] = s["registros"]
                p["prefeito"] = s["prefeito"]
                p["email"] = s.get("email", "")
                break
    tit_d = [p for p in diario if p["tipo"] == "Titular"]
    for i, s in enumerate(siops):
        if i in usados:
            continue
        ini, fim = para_data(s["data_entrada"]), para_data(s["data_saida"]) if s["data_saida"] else HOJE
        # só acrescenta se não estiver coberto por um titular já identificado no diário
        coberto = any(para_data(t["data_entrada"]) <= ini and fim <= (para_data(t["data_saida"]) if t["data_saida"] else HOJE)
                      for t in tit_d)
        if not coberto:
            s = dict(s, observacao=(s["observacao"] + "; " if s["observacao"] else "") +
                     "Encontrado só nos registros do Ministério da Saúde (não identificado nos diários)")
            diario.append(s)
    # se o diário não marcou ninguém em cargo, vale o SIOPS
    if not any(p["em_cargo"] for p in diario):
        for s in siops:
            if s["em_cargo"]:
                for p in diario:
                    if _parecidos(p["nome"], s["nome"]) and p["tipo"] == "Titular":
                        p["em_cargo"], p["data_saida"], p["fonte_saida"] = True, None, ""
    return diario


def ordenar(periodos: list[dict]) -> list[dict]:
    """Do mais atual ao mais antigo (quem está em cargo primeiro)."""
    return sorted(periodos, key=lambda p: (p["em_cargo"], p["data_entrada"], p["tipo"] == "Titular"), reverse=True)


# ----------------------------------------------------------------------------- pipeline
def consolidar() -> list[dict]:
    with (DADOS / "municipios.csv").open(encoding="utf-8") as f:
        municipios = list(csv.DictReader(f))
    retratos = carregar_retratos()
    siops_atual = carregar_siops_atual()
    diarios = carregar_diarios()
    base = []
    for m in municipios:
        atual = siops_atual.get(m["ibge6"])
        ps = periodos_retratos(retratos.get(m["ibge6"], []), atual)
        r = diarios.get(m["ibge7"])
        pd_ = periodos_diario(r) if r and r.get("periodos") else []
        periodos = fundir(pd_, ps) if pd_ else ps
        fontes = sorted({f for p in periodos for f in p["fontes"]})
        aviso = ""
        if not (DADOS / "digisus" / f"{m['ibge6']}.json").exists():
            aviso = "Histórico do DigiSUS ainda não coletado para este município (coleta em andamento)."
        if m["ibge7"] in SEM_SECRETARIA_MUNICIPAL:
            aviso = SEM_SECRETARIA_MUNICIPAL[m["ibge7"]]
        # e-mail do cadastro do SIOPS, só quando o nome do SIOPS é o(a) titular em cargo
        em_cargo = next((p for p in periodos if p["em_cargo"] and p["tipo"] == "Titular"), None)
        email = em_cargo.get("email", "") if em_cargo else ""
        base.append({
            "ibge": m["ibge7"], "municipio": m["municipio"], "uf": m["uf"],
            "status": "ok" if periodos else "sem_dados", "fontes": fontes, "aviso": aviso,
            "siops_coletado_em": (atual or {}).get("data_coleta", ""),
            "email_secretario": email,
            "diarios": (r or {}).get("diarios", 0), "ultimo_diario": (r or {}).get("ultimo_diario"),
            "periodos": ordenar(periodos),
        })
    return base


def tempo_dias(p: dict) -> int:
    fim = HOJE if p["em_cargo"] else para_data(p["data_saida"])
    return (fim - para_data(p["data_entrada"])).days


def mais_tempo_no_cargo(base: list[dict]) -> list[tuple[dict, dict]]:
    """Titulares em cargo ordenados pela data de entrada (a mais antiga primeiro). Quando a troca
    caiu entre dois registros, vale a data do registro mais recente: o tempo é o mínimo garantido."""
    lista = [(m, p) for m in base for p in m["periodos"] if p["em_cargo"] and p["tipo"] == "Titular"]
    return sorted(lista, key=lambda x: (x[1]["data_entrada"], x[0]["uf"], x[0]["municipio"]))


def gerar_excel(base: list[dict], caminho: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    cab_fill = PatternFill("solid", fgColor="0A6C8C")
    verde = PatternFill("solid", fgColor="D8F0DF")

    def cabecalho(ws, larguras):
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = cab_fill
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, w in enumerate(larguras, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    wb = Workbook()
    ws = wb.active
    ws.title = "Secretários"
    ws.append(["Município", "UF", "Código IBGE", "Ordem (1 = mais atual)", "Nome", "E-mail (cadastro do Ministério da Saúde)", "Tipo", "Data de entrada",
               "Data de saída", "Situação", "Tempo no cargo (dias)", "Precisão das datas", "Entrada ocorreu a partir de", "Saída ocorreu até", "Prefeito(a) no período",
               "Observação", "Fonte da data de entrada", "Fonte da data de saída", "Fontes que confirmam",
               "Registros no Ministério da Saúde", "Publicações assinadas no diário",
               "Ato de nomeação (link)", "Ato de exoneração (link)", "Diário 1ª assinatura", "Diário última assinatura"])
    nomes_fonte = {"siops": "SIOPS", "diarios": "Diário Oficial", "digisus": "DigiSUS"}
    for m in sorted(base, key=lambda m: (m["uf"], m["municipio"])):
        if not m["periodos"]:
            ws.append([m["municipio"], m["uf"], m["ibge"], None, "Sem dados nas fontes oficiais consultadas"])
            continue
        for i, p in enumerate(m["periodos"], 1):
            ws.append([m["municipio"], m["uf"], m["ibge"], i, p["nome"], p.get("email") or None, p["tipo"], para_data(p["data_entrada"]),
                       "Em cargo" if p["em_cargo"] else para_data(p["data_saida"]),
                       "Em cargo" if p["em_cargo"] else "Saiu", tempo_dias(p),
                       "Dia exato" if p["precisao"] == "dia" else "Entre dois registros",
                       para_data(p["entrada_desde"]) if p.get("entrada_desde") else None,
                       para_data(p["saida_ate"]) if p.get("saida_ate") else None, p["prefeito"],
                       p["observacao"], p["fonte_entrada"], "—" if p["em_cargo"] else p["fonte_saida"],
                       " + ".join(nomes_fonte[f] for f in p["fontes"]), p.get("registros"), p["n_publicacoes"],
                       p["ato_nomeacao_url"], p["ato_exoneracao_url"], p["url_primeira"], p["url_ultima"]])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "DD/MM/YYYY"
        if row[9].value == "Em cargo":  # coluna Situação
            for c in row[:11]:
                c.fill = verde
    cabecalho(ws, [22, 5, 10, 9, 34, 34, 11, 12, 12, 10, 10, 16, 13, 13, 28, 40, 50, 50, 22, 11, 11, 30, 30, 30, 30])

    rs = wb.create_sheet("Resumo por município")
    rs.append(["Município", "UF", "Código IBGE", "Secretário(a) atual", "E-mail (cadastro SIOPS)", "No cargo desde", "Titulares desde 2023",
               "Trocas de titular", "Interinos", "Permanência média dos titulares (dias)", "Fontes",
               "Cadastro SIOPS coletado em", "Diários analisados", "Aviso"])
    for m in sorted(base, key=lambda m: (m["uf"], m["municipio"])):
        tit = [p for p in m["periodos"] if p["tipo"] == "Titular"]
        atual = next((p for p in m["periodos"] if p["em_cargo"]), None)
        rs.append([m["municipio"], m["uf"], m["ibge"], atual["nome"] if atual else "Não identificado",
                   m["email_secretario"] or None, para_data(atual["data_entrada"]) if atual else None, len(tit), max(0, len(tit) - 1),
                   len(m["periodos"]) - len(tit),
                   round(sum(map(tempo_dias, tit)) / len(tit)) if tit else None,
                   " + ".join(nomes_fonte[f] for f in m["fontes"]) or "—", para_data(m["siops_coletado_em"]) if m["siops_coletado_em"] else None,
                   m["diarios"] or None, m["aviso"]])
    for row in rs.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, date):
                c.number_format = "DD/MM/YYYY"
    cabecalho(rs, [26, 5, 10, 34, 34, 13, 11, 10, 10, 14, 22, 14, 11, 40])

    # secretários(as) titulares em cargo, de quem está há mais tempo para quem chegou agora
    lt = wb.create_sheet("Mais tempo no cargo", 1)
    lt.append(["Posição", "Secretário(a)", "Município", "UF", "E-mail (cadastro SIOPS)", "No cargo desde (pelo menos)",
               "Tempo no cargo (meses)", "Já estava no cargo antes de 2023?", "Precisão da data", "Código IBGE"])
    for i, (m, p) in enumerate(mais_tempo_no_cargo(base), 1):
        lt.append([i, p["nome"], m["municipio"], m["uf"], m["email_secretario"] or None, para_data(p["data_entrada"]),
                   round(tempo_dias(p) / 30.44), "Sim" if p["data_entrada"] < INICIO.isoformat() else "Não",
                   "Dia exato" if p["precisao"] == "dia" else "Entre dois registros", m["ibge"]])
    for row in lt.iter_rows(min_row=2):
        row[5].number_format = "DD/MM/YYYY"
    cabecalho(lt, [9, 34, 26, 5, 36, 14, 12, 14, 18, 11])

    fs = wb.create_sheet("Fontes")
    fs.append(["Fonte", "Endereço", "O que fornece", "Precisão"])
    for f in FONTES:
        fs.append([f["nome"], f["url"], f["o_que_fornece"], f["precisao"]])
    cabecalho(fs, [60, 50, 70, 50])

    mt = wb.create_sheet("Metodologia")
    for linha in [
        f"Base gerada em {datetime.now():%d/%m/%Y %H:%M}. Período: 01/01/2023 até {HOJE:%d/%m/%Y}. Todos os municípios do Brasil.",
        "Ordem: dentro de cada município, a lista vai do(a) secretário(a) mais atual (ordem 1) ao mais antigo.",
        "DigiSUS: cada RDQA/RAG traz o(a) 'Secretário(a) de Saúde em Exercício' e a data da consulta ao cadastro. Registros "
        "seguidos com o mesmo nome formam um período; a troca ocorreu entre o último registro de uma pessoa e o primeiro da seguinte "
        "(colunas 'Troca ocorreu a partir de' e 'Data de entrada').",
        "SIOPS: cadastro atual coletado a cada 6 horas; define quem está 'Em cargo' e registra novas trocas com a data da coleta.",
        "Diários Oficiais: onde há diário digitalizado, a data vem do ato de nomeação/exoneração ou da primeira/última assinatura "
        "(precisão diária) e aparecem interinos e substituições em férias.",
        "Limitações: os cadastros do Ministério da Saúde são autodeclarados pelos municípios e podem atrasar a atualização do nome.",
        "Mais tempo no cargo: titulares em cargo ordenados pela data de entrada; quando a troca caiu entre dois registros, "
        "conta a data do registro mais recente (tempo mínimo garantido). Quem já estava no cargo antes de 2023 aparece com "
        "a data do primeiro registro encontrado.",
        "E-mail: contato que o próprio município declarou no cadastro do SIOPS, reproduzido em cada relatório do DigiSUS "
        "(quadro 'E-mail secretário(a)') e no cadastro atual. Para cada secretário(a) vale o mais recente declarado enquanto "
        "ele(a) estava no cargo. Pode ser pessoal, da secretaria ou estar desatualizado.",
        "Privacidade: endereços e telefones dos cadastros não são armazenados; CPFs dos diários são mascarados.",
    ]:
        mt.append([linha])
    mt.column_dimensions["A"].width = 170
    wb.save(caminho)


# ----------------------------------------------------------------------------- trocas recentes
JANELA_TROCA = 120  # dias: o cadastro do município pode demorar alguns meses para ser atualizado

def registrar_trocas(base: list[dict]) -> list[dict]:
    """Compara quem está em cargo agora com o estado salvo na execução anterior e acrescenta
    cada troca nova em dados/trocas.json (com a data em que foi detectada). Municípios que
    entram na base pela primeira vez não geram aviso (não há com quem comparar)."""
    arq_estado, arq_trocas = DADOS / "estado_em_cargo.json", DADOS / "trocas.json"
    estado = json.loads(arq_estado.read_text(encoding="utf-8")) if arq_estado.exists() else {}
    trocas = json.loads(arq_trocas.read_text(encoding="utf-8")) if arq_trocas.exists() else []
    agora = datetime.now().isoformat(timespec="minutes")
    novo_estado = {}
    for m in base:
        p = next((x for x in m["periodos"] if x["em_cargo"] and x["tipo"] == "Titular"), None)
        if not p:
            if m["ibge"] in estado:
                novo_estado[m["ibge"]] = estado[m["ibge"]]  # sem informação hoje: mantém o último conhecido
            continue
        novo_estado[m["ibge"]] = {"nome": p["nome"], "desde": p["data_entrada"]}
        ant = estado.get(m["ibge"])
        # só é troca nova se a entrada do novo nome for recente: mudanças com data antiga são
        # releituras do histórico (ex.: um diário ou relatório antigo lido agora), não trocas
        recente = (p.get("entrada_desde") or p["data_entrada"]) >= (HOJE - timedelta(days=JANELA_TROCA)).isoformat()
        if ant and ant.get("nome") and recente and not _parecidos(ant["nome"], p["nome"]):
            trocas.append({"ibge": m["ibge"], "municipio": m["municipio"], "uf": m["uf"],
                           "anterior": ant["nome"], "novo": p["nome"], "data_troca": p["data_entrada"],
                           "troca_desde": p.get("entrada_desde"), "precisao": p["precisao"],
                           "fonte": p["fonte_entrada"], "detectado_em": agora})
    arq_estado.write_text(json.dumps(novo_estado, ensure_ascii=False, indent=0, sort_keys=True), encoding="utf-8")
    limite = (HOJE - timedelta(days=365)).isoformat()  # guarda um ano de avisos
    trocas = [t for t in trocas if t["detectado_em"] >= limite]
    arq_trocas.write_text(json.dumps(trocas, ensure_ascii=False, indent=1), encoding="utf-8")
    return trocas


def main():
    base = consolidar()
    trocas = registrar_trocas(base)
    (DADOS / "secretarios_saude.json").write_text(json.dumps(base, ensure_ascii=False, indent=1), encoding="utf-8")
    gerar_excel(base, DADOS / "secretarios_saude.xlsx")
    SITE.mkdir(exist_ok=True)
    painel = {"gerado_em": datetime.now().isoformat(timespec="minutes"), "fontes": FONTES, "municipios": base,
              "trocas": [t for t in trocas if t["detectado_em"] >= (HOJE - timedelta(days=30)).isoformat()]}
    (SITE / "dados.json").write_text(json.dumps(painel, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    shutil.copy(DADOS / "secretarios_saude.xlsx", SITE / "secretarios_saude.xlsx")
    com = sum(1 for m in base if m["periodos"])
    por_fonte = Counter("+".join(m["fontes"]) or "nenhuma" for m in base)
    print(f"{len(base)} municípios; {com} com dados; por fonte: {dict(por_fonte)}")


if __name__ == "__main__":
    main()
