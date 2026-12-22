"""
Coletor do SIOPS (Sistema de Informações sobre Orçamentos Públicos em Saúde — Ministério da Saúde).

Fonte oficial: "Consultar cadastro de prefeitos, contadores, secretários de saúde"
    http://siops.datasus.gov.br/consconselho.php
Os dados são declarados pelo próprio município ao Ministério da Saúde e ficam disponíveis
para consulta pública.

ATENÇÃO: a página sempre devolve o CADASTRO ATUAL (o filtro de ano/bimestre só muda quais
municípios aparecem). Por isso este coletor registra o cadastro do dia em
dados/siops/cadastro_atual.csv e acrescenta em dados/siops/historico.csv cada mudança de
nome detectada entre uma coleta e outra (monitoramento contínuo pelo GitHub Actions).
O histórico de 2023 em diante vem dos relatórios do DigiSUS (digisus.py).

Para cada UF, a página traz TODOS os municípios em uma tabela.
Guardamos apenas: município, código IBGE, nome e e-mail do(a) secretário(a) de saúde e nome do(a)
prefeito(a). O e-mail é o contato que o próprio município declara no cadastro público e fica só no
cadastro atual (não vai para o histórico). Endereços, telefones e dados do(a) prefeito(a) além do
nome NÃO são armazenados.

Uso:
    python siops.py                       # cadastro atual de todas as UFs
    python siops.py --ufs SP RJ
"""
from __future__ import annotations

import argparse
import csv
import html
import re
import sys
import time
from datetime import date
from pathlib import Path

import requests
from bs4 import BeautifulSoup

URL = "http://siops.datasus.gov.br/consconselho.php"
FONTE = "SIOPS/Ministério da Saúde — cadastro de secretários de saúde (consconselho.php)"
UF_COD = {"RO": 11, "AC": 12, "AM": 13, "RR": 14, "PA": 15, "AP": 16, "TO": 17, "MA": 21, "PI": 22, "CE": 23,
          "RN": 24, "PB": 25, "PE": 26, "AL": 27, "SE": 28, "BA": 29, "MG": 31, "ES": 32, "RJ": 33, "SP": 35,
          "PR": 41, "SC": 42, "RS": 43, "MS": 50, "MT": 51, "GO": 52, "DF": 53}
SUDESTE = ["MG", "ES", "RJ", "SP"]
# código do bimestre usado pelo formulário do SIOPS -> número do bimestre
BIMESTRES = {"12": 1, "14": 2, "1": 3, "18": 4, "20": 5, "2": 6}
# último dia de cada bimestre (mês, dia)
FIM_BIM = {1: (2, 28), 2: (4, 30), 3: (6, 30), 4: (8, 31), 5: (10, 31), 6: (12, 31)}
CAMPOS = ["uf", "ano", "bimestre", "data_referencia", "ibge6", "municipio", "secretario_saude", "prefeito", "fonte"]


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def consultar(uf: str, ano: int, cod_periodo: str, tentativas: int = 5) -> str:
    dados = {"cmbANO": str(ano), "cmbPERIODO": cod_periodo, "cmbUF": str(UF_COD[uf]),
             "cmbMunicipio": "-1", "BtAtualizar": "Consultar"}
    for i in range(tentativas):
        try:
            r = requests.post(URL, data=dados, timeout=180,
                              headers={"User-Agent": "painel-rotatividade-saude/1.0 (pesquisa)"})
            if r.status_code == 200:
                return r.content.decode("latin-1", errors="replace")
        except requests.RequestException:
            pass
        time.sleep(5 * (i + 1))
    raise RuntimeError(f"SIOPS não respondeu: {uf} {ano} {cod_periodo}")


def _primeira_linha(td) -> str:
    """O nome é o primeiro texto da célula; o resto (endereço, telefone, e-mail) é descartado."""
    for s in td.stripped_strings:
        s = html.unescape(s).strip()
        if s:
            return re.sub(r"\s+", " ", s)
    return ""


EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")


def _email(td) -> str:
    """E-mail declarado na célula ("e-mail: fulano@x.gov.br"); vazio se não houver um válido."""
    for s in td.stripped_strings:
        if s.lower().startswith("e-mail"):
            m = EMAIL.search(s)
            return m.group(0).lower().rstrip(".") if m else ""
    return ""


def interpretar(pagina: str, uf: str, ano: int, bim: int) -> list[dict]:
    sopa = BeautifulSoup(pagina, "lxml")
    linhas = []
    m, d = FIM_BIM[bim]
    if bim == 1 and ano % 4 == 0:
        d = 29
    ref = date(ano, m, d).isoformat()
    for tr in sopa.find_all("tr"):
        tds = tr.find_all("td", recursive=False)
        if len(tds) < 4:
            continue
        cod = tds[1].get_text(strip=True)
        if not re.fullmatch(r"\d{6}", cod):
            continue
        sec = _primeira_linha(tds[3])
        linhas.append({
            "uf": uf, "ano": ano, "bimestre": bim, "data_referencia": ref, "ibge6": cod,
            "municipio": tds[0].get_text(" ", strip=True),
            "secretario_saude": "" if re.match(r"(?i)rua|av|bairro|cep|telefone|e-mail|crc\b", sec) else sec,
            "prefeito": _primeira_linha(tds[2]), "fonte": FONTE, "email_secretario": _email(tds[3]) if sec else "",
        })
    return linhas


def coletar_atual(ufs: list[str], saida: Path) -> list[dict]:
    """Cadastro atual de cada UF (consulta o bimestre mais recente com dados)."""
    saida.mkdir(parents=True, exist_ok=True)
    hoje = date.today()
    linhas = []
    for uf in ufs:
        obtidas = []
        for ano in (hoje.year, hoje.year - 1):
            for cod, bim in sorted(BIMESTRES.items(), key=lambda x: -x[1]):
                if date(ano, FIM_BIM[bim][0], 1) > hoje:
                    continue
                obtidas = interpretar(consultar(uf, ano, cod), uf, ano, bim)
                if len(obtidas) > 10:
                    break
            if obtidas:
                break
        # completa com o ano anterior quem não declarou no bimestre mais recente
        vistos = {l["ibge6"] for l in obtidas}
        extra = [l for l in interpretar(consultar(uf, hoje.year - 1, "2"), uf, hoje.year - 1, 6) if l["ibge6"] not in vistos]
        obtidas += extra
        log(f"  {uf}: {len(obtidas)} municípios, {sum(1 for l in obtidas if l['secretario_saude'])} com secretário")
        linhas += obtidas
    # alguns municípios aparecem duas vezes no SIOPS com nomes diferentes (ex.: Lindóia/SP):
    # fica a primeira linha, na ordem da página, para o histórico não alternar a cada coleta
    unicas = {}
    for l in linhas:
        unicas.setdefault(l["ibge6"], l)
    linhas = list(unicas.values())
    for l in linhas:
        l["data_coleta"] = hoje.isoformat()
    campos = CAMPOS + ["data_coleta"]
    with (saida / "cadastro_atual.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=CAMPOS + ["email_secretario", "data_coleta"])
        w.writeheader()
        w.writerows(sorted(linhas, key=lambda l: l["ibge6"]))
    # histórico: acrescenta só quando o nome muda em relação ao último registro do município
    hist = saida / "historico.csv"
    ultimo = {}
    if hist.exists():
        with hist.open(encoding="utf-8") as f:
            for l in csv.DictReader(f):
                ultimo[l["ibge6"]] = l["secretario_saude"]
    novos = [l for l in linhas if l["secretario_saude"] and ultimo.get(l["ibge6"]) != l["secretario_saude"]]
    with hist.open("a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=campos, extrasaction="ignore")
        if not ultimo:
            w.writeheader()
        w.writerows(novos)
    log(f"Histórico: {len(novos)} mudanças registradas hoje")
    return linhas


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ufs", nargs="+", default=sorted(UF_COD))
    ap.add_argument("--saida", default="dados/siops")
    a = ap.parse_args()
    todas = coletar_atual([u.upper() for u in a.ufs], Path(a.saida))
    log(f"Total: {len(todas)} municípios no cadastro atual")


if __name__ == "__main__":
    main()
