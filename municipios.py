"""
Lista oficial de municípios do Brasil (IBGE) com o nível de cobertura do Querido Diário.

Gera dados/municipios.csv (ibge7, ibge6, municipio, uf, querido_diario_nivel).
- IBGE: https://servicodados.ibge.gov.br/api/v1/localidades/municipios
- Querido Diário: https://api.queridodiario.org.br/cities (nível 1–3 = diário digitalizado)

Se uma das APIs estiver fora do ar, mantém o que já estava no arquivo (o workflow tenta de novo
a cada execução), de modo que municípios novos criados pelo IBGE entram automaticamente.

Uso:  python municipios.py
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

import requests

ARQ = Path(__file__).with_name("dados") / "municipios.csv"
IBGE = "https://servicodados.ibge.gov.br/api/v1/localidades/municipios?view=nivelado"
QD = "https://api.queridodiario.org.br/cities"
HEAD = {"User-Agent": "painel-rotatividade-saude/1.0 (pesquisa)"}
CAMPOS = ["ibge7", "ibge6", "municipio", "uf", "querido_diario_nivel"]


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def carregar() -> dict[str, dict]:
    if not ARQ.exists():
        return {}
    with ARQ.open(encoding="utf-8") as f:
        return {m["ibge7"]: m for m in csv.DictReader(f)}


def main():
    atual = carregar()
    try:
        r = requests.get(IBGE, headers=HEAD, timeout=120)
        r.raise_for_status()
        for m in r.json():
            cod = str(m["municipio-id"])
            ant = atual.get(cod, {})
            atual[cod] = {"ibge7": cod, "ibge6": cod[:6], "municipio": m["municipio-nome"], "uf": m["UF-sigla"],
                          "querido_diario_nivel": ant.get("querido_diario_nivel", "0")}
        log(f"IBGE: {len(atual)} municípios")
    except Exception as e:  # noqa: BLE001
        log(f"IBGE indisponível ({e}); mantendo lista anterior ({len(atual)})")
    try:
        r = requests.get(QD, params={"levels": [1, 2, 3]}, headers=HEAD, timeout=120)
        r.raise_for_status()
        n = 0
        for c in r.json()["cities"]:
            cod = str(c["territory_id"])
            if cod in atual:
                atual[cod]["querido_diario_nivel"] = str(c.get("level") or 1)
                n += 1
        log(f"Querido Diário: {n} municípios com diário digitalizado")
    except Exception as e:  # noqa: BLE001
        log(f"Querido Diário indisponível ({e}); mantendo cobertura anterior")
    if not atual:
        sys.exit("Nenhuma lista de municípios disponível")
    ARQ.parent.mkdir(exist_ok=True)
    with ARQ.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=CAMPOS)
        w.writeheader()
        w.writerows(sorted(atual.values(), key=lambda m: m["ibge7"]))


if __name__ == "__main__":
    main()
