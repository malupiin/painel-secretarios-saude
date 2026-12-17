"""
Raspagem em lote dos diários oficiais (Querido Diário) de todos os municípios com cobertura
numa região, dividida em fatias (shards) para rodar em paralelo no GitHub Actions.

Retoma de onde parou: municípios sem resultado vêm primeiro; os já processados só são
refeitos depois de --dias-atualizacao dias. Para antes de --max-minutos para dar tempo de salvar.

Uso:
    python lote.py --ufs MG ES RJ SP --shard 0 --shards 8 --max-minutos 320
"""
from __future__ import annotations

import argparse
import csv
import json
import time
import traceback
from datetime import date, datetime
from pathlib import Path

import raspador as R

TODAS_UFS = ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"]

DADOS = Path(__file__).with_name("dados")


def alvos(ufs: list[str], shard: int, shards: int, dias_atualizacao: int) -> list[dict]:
    with (DADOS / "municipios.csv").open(encoding="utf-8") as f:
        ms = [m for m in csv.DictReader(f) if m["uf"] in ufs and m["querido_diario_nivel"] not in ("", "0")]
    ms = [m for i, m in enumerate(sorted(ms, key=lambda m: m["ibge7"])) if i % shards == shard]
    fila = []
    for m in ms:
        arq = DADOS / f"{m['ibge7']}.json"
        if arq.exists():
            gerado = json.loads(arq.read_text(encoding="utf-8")).get("consulta", {}).get("gerado_em", "2000-01-01")
            idade = (datetime.now() - datetime.fromisoformat(gerado)).days
            if idade < dias_atualizacao:
                continue
            fila.append((1, gerado, m))
        else:
            fila.append((0, "", m))
    return [m for *_, m in sorted(fila, key=lambda x: (x[0], x[1]))]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--ufs", nargs="+", default=TODAS_UFS)
    ap.add_argument("--shard", type=int, default=0)
    ap.add_argument("--shards", type=int, default=1)
    ap.add_argument("--max-minutos", type=float, default=320)
    ap.add_argument("--dias-atualizacao", type=int, default=7)
    ap.add_argument("--inicio", default="2023-01-01")
    ap.add_argument("--reverso", action="store_true", help="começa pelo fim da fila (coleta local em paralelo ao Actions)")
    a = ap.parse_args()
    t0 = time.time()
    fila = alvos([u.upper() for u in a.ufs], a.shard, a.shards, a.dias_atualizacao)
    if a.reverso:
        fila = [m for m in fila if not (DADOS / f"{m['ibge7']}.json").exists()][::-1]
    R.log(f"Fatia {a.shard + 1}/{a.shards}: {len(fila)} municípios na fila")
    feitos = 0
    R.PRAZO = t0 + a.max_minutos * 60
    for m in fila:
        if (time.time() - t0) / 60 > a.max_minutos:
            R.log("Limite de tempo atingido; o restante fica para a próxima execução.")
            break
        cid = {"territory_id": m["ibge7"], "territory_name": m["municipio"], "state_code": m["uf"]}
        try:
            ini, fim = R.para_data(a.inicio), date.today()
            r = R.processar(m["municipio"], m["uf"], ini, fim, cid=cid)
            r["consulta"] = {"inicio": ini.isoformat(), "fim": fim.isoformat(),
                             "gerado_em": datetime.now().isoformat(timespec="minutes")}
            (DADOS / f"{m['ibge7']}.json").write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
            feitos += 1
            tit = [p["nome"] for p in r["periodos"] if p["tipo"] == "Titular"]
            R.log(f"  ok: {m['municipio']}/{m['uf']} — {len(tit)} titulares ({', '.join(tit[:4])})")
        except R.TempoEsgotado as e:
            R.log(f"  pausa em {m['municipio']}/{m['uf']}: {e}")
            break
        except Exception:  # noqa: BLE001 — um município com problema não derruba a fatia
            R.log(f"  ERRO em {m['municipio']}/{m['uf']}:\n{traceback.format_exc(limit=3)}")
    R.log(f"Fatia {a.shard + 1}: {feitos} municípios processados em {(time.time() - t0) / 60:.0f} min")


if __name__ == "__main__":
    main()
