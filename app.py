"""
Painel de rotatividade de Secretários(as) Municipais de Saúde — versão Streamlit.
Lê a base consolidada (dados/secretarios_saude.json) gerada por consolidar.py.

Rodar localmente:   streamlit run app.py
Publicar de graça:  share.streamlit.io → "New app" → este repositório → app.py
"""
from __future__ import annotations

import io
import json
from datetime import date
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

BASE = Path(__file__).with_name("dados") / "secretarios_saude.json"
st.set_page_config(page_title="Rotatividade de secretários de saúde", layout="wide")
HOJE = date.today()


@st.cache_data(show_spinner=False)
def carregar() -> list[dict]:
    return json.loads(BASE.read_text(encoding="utf-8"))


def tabela(m: dict, ini: date, fim: date) -> pd.DataFrame:
    linhas = []
    for p in m["periodos"]:  # já vem do mais atual ao mais antigo
        ent = date.fromisoformat(p["data_entrada"])
        sai = HOJE if p["em_cargo"] else date.fromisoformat(p["data_saida"])
        if ent > fim or sai < ini:
            continue
        linhas.append({
            "Nome": p["nome"], "Tipo": p["tipo"], "Data de entrada": ent,
            "Data de saída": "Em cargo" if p["em_cargo"] else sai.strftime("%d/%m/%Y"),
            "Tempo no cargo (dias)": (sai - ent).days,
            "Precisão": "Dia exato" if p["precisao"] == "dia" else "Bimestre (±2 meses)",
            "Prefeito(a)": p["prefeito"], "Observação": p["observacao"],
            "Fonte da entrada": p["fonte_entrada"], "Fonte da saída": p["fonte_saida"] or "—",
            "Fontes": " + ".join("SIOPS" if f == "siops" else "Diário Oficial" for f in p["fontes"]),
            "Ato de nomeação": p["ato_nomeacao_url"] or None, "Ato de exoneração": p["ato_exoneracao_url"] or None,
            "_fim": sai,
        })
    df = pd.DataFrame(linhas)
    if not df.empty:
        df.insert(0, "Ordem", range(1, len(df) + 1))
    return df


st.title("Rotatividade de secretários municipais de saúde — Brasil")
st.caption("Fontes oficiais: SIOPS (Ministério da Saúde) e Diários Oficiais municipais (Querido Diário). Desde 01/01/2023.")

base = carregar()
c1, c2, c3 = st.columns([1, 3, 3])
with c1:
    uf = st.selectbox("UF", ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"], index=25)
with c2:
    nomes = sorted(m["municipio"] for m in base if m["uf"] == uf)
    municipio = st.selectbox("Município", nomes, index=None, placeholder="Digite para buscar…")
with c3:
    periodo = st.date_input("Período", value=(date(2023, 1, 1), HOJE), min_value=date(2023, 1, 1),
                            max_value=HOJE, format="DD/MM/YYYY")
ini, fim = periodo if isinstance(periodo, tuple) and len(periodo) == 2 else (date(2023, 1, 1), HOJE)

if not municipio:
    st.info("Escolha um município.")
    st.stop()
m = next(x for x in base if x["uf"] == uf and x["municipio"] == municipio)
df = tabela(m, ini, fim)
if df.empty:
    st.warning("Sem secretário(a) identificado(a) nas fontes oficiais para este período.")
    st.stop()
if m.get("aviso"):
    st.warning(m["aviso"])

tit = df[df["Tipo"] == "Titular"]
k1, k2, k3, k4 = st.columns(4)
k1.metric("Titulares no período", len(tit))
k2.metric("Trocas de titular", max(0, len(tit) - 1))
k3.metric("Permanência média (dias)", int(tit["Tempo no cargo (dias)"].mean()) if len(tit) else 0)
atual = df[df["Data de saída"] == "Em cargo"]
k4.metric("Em cargo", atual.iloc[0]["Nome"] if len(atual) else "Não identificado")

graf = alt.Chart(df).mark_bar(cornerRadius=3).encode(
    x=alt.X("Data de entrada:T", title=None), x2="_fim:T",
    y=alt.Y("Nome:N", sort=alt.EncodingSortField("Ordem"), title=None),
    color=alt.Color("Precisão:N"), tooltip=["Nome", "Tipo", "Data de saída", "Precisão", "Fontes"],
).properties(height=60 + 34 * len(df))
st.altair_chart(graf, use_container_width=True)

vis = df.drop(columns=["_fim"])
st.dataframe(vis, hide_index=True, use_container_width=True, column_config={
    "Data de entrada": st.column_config.DateColumn(format="DD/MM/YYYY"),
    "Ato de nomeação": st.column_config.LinkColumn(display_text="abrir"),
    "Ato de exoneração": st.column_config.LinkColumn(display_text="abrir"),
})
buf = io.BytesIO()
with pd.ExcelWriter(buf, engine="openpyxl") as xw:
    vis.to_excel(xw, index=False, sheet_name="Secretários")
st.download_button("Baixar planilha (.xlsx)", buf.getvalue(), file_name=f"secretarios_saude_{municipio}_{uf}.xlsx",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
