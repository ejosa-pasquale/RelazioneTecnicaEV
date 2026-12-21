"""App Streamlit – Emissione di Relazioni Tecniche di Progetto per impianti elettrici BT.

Avvio:  streamlit run app_progetti.py
"""
from __future__ import annotations

from dataclasses import asdict
from datetime import date, datetime

import pandas as pd
import streamlit as st

from relazione_progetto import cavi, testi
from relazione_progetto.calcoli_bt import TIPI_DIFFERENZIALE, Linea
from relazione_progetto.documento import (
    CAMPI_LINEA, calcola, carica_json, costruisci_documento, nuovo_progetto, salva_json,
)
from relazione_progetto.pdf import genera_pdf

st.set_page_config(page_title="Relazioni Tecniche di Progetto", layout="wide")

if "progetto" not in st.session_state:
    st.session_state.progetto = nuovo_progetto()
    st.session_state.ver = 0

P = st.session_state.progetto
V = st.session_state.ver  # versione: cambia al caricamento di un progetto e reinizializza i widget


def k(nome: str) -> str:
    return f"{nome}_{V}"


def sorgente(nome: str, costruttore):
    """DataFrame di partenza di un data_editor, fisso per tutta la versione del progetto.

    st.data_editor applica le modifiche come differenze rispetto ai dati iniziali: se a ogni rerun
    gli si passasse il DataFrame già modificato, le righe aggiunte verrebbero duplicate.
    """
    chiave = f"_src_{nome}_{V}"
    if chiave not in st.session_state:
        st.session_state[chiave] = costruttore()
    return st.session_state[chiave]


# ---------------------------------------------------------------------------
# Sidebar: gestione progetto
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Progetto")
    up = st.file_uploader("Apri progetto (.json)", type=["json"], key=k("upload"))
    if up is not None and st.button("Carica progetto", width="stretch"):
        try:
            st.session_state.progetto = carica_json(up.getvalue())
            st.session_state.ver += 1
            st.rerun()
        except Exception as e:  # noqa: BLE001
            st.error(f"File non valido: {e}")
    if st.button("Nuovo progetto vuoto", width="stretch"):
        st.session_state.progetto = nuovo_progetto()
        st.session_state.ver += 1
        st.rerun()
    nome_file = (P["documento"].get("cod_progetto") or "progetto").replace(" ", "_")
    st.download_button("Salva progetto (.json)", data=salva_json(P), file_name=f"{nome_file}.json",
                       mime="application/json", width="stretch")
    st.divider()
    st.header("Parametri di verifica")
    P["parametri"]["dv_max_perc"] = st.number_input("ΔV massima ammessa (%)", 1.0, 10.0, float(P["parametri"]["dv_max_perc"]), 0.5, key=k("dv"))
    P["parametri"]["ul_v"] = st.selectbox("Tensione di contatto limite UL (V)", [50.0, 25.0],
                                          index=0 if float(P["parametri"]["ul_v"]) == 50.0 else 1, key=k("ul"),
                                          help="25 V per cantieri, ambienti agricoli/zootecnici e locali medici")
    P["parametri"]["kc"] = st.number_input("Coefficiente di contemporaneità Kc", 0.1, 1.0, float(P["parametri"]["kc"]), 0.05, key=k("kc"))
    st.caption("Le portate sono da CEI UNEL 35024/1 – IEC 60364-5-52. I risultati vanno sempre validati dal progettista.")

st.title("Relazione Tecnica di Progetto – Impianti elettrici BT")
st.caption("Compilazione guidata, dimensionamento e verifica delle linee secondo CEI 64-8, emissione PDF.")

tab_doc, tab_forn, tab_descr, tab_linee, tab_ver, tab_pdf = st.tabs(
    ["1 · Documento", "2 · Fornitura e impianto", "3 · Descrizione e quadri", "4 · Linee", "5 · Verifiche", "6 · Emissione PDF"]
)

# ---------------------------------------------------------------------------
with tab_doc:
    d = P["documento"]
    c1, c2, c3 = st.columns(3)
    with c1:
        d["nome_progetto"] = st.text_input("Nome progetto", d["nome_progetto"], key=k("nome"))
        d["oggetto"] = st.text_area("Oggetto dell'intervento", d["oggetto"], height=90, key=k("ogg"))
        d["tipologia"] = st.selectbox("Destinazione d'uso", testi.TIPOLOGIE,
                                      index=testi.TIPOLOGIE.index(d["tipologia"]) if d["tipologia"] in testi.TIPOLOGIE else 0, key=k("tip"))
        tipi_int = ["Nuovo impianto", "Ampliamento", "Trasformazione", "Manutenzione straordinaria"]
        d["tipo_intervento"] = st.selectbox("Tipo di intervento", tipi_int,
                                            index=tipi_int.index(d["tipo_intervento"]) if d["tipo_intervento"] in tipi_int else 0, key=k("tint"))
    with c2:
        d["committente"] = st.text_input("Committente", d["committente"], key=k("comm"))
        d["indirizzo"] = st.text_input("Ubicazione dell'impianto", d["indirizzo"], key=k("ind"))
        P["soggetti"]["progettista_blocco"] = st.text_area(
            "Progettista (prima riga = nome; poi albo, recapiti)", P["soggetti"]["progettista_blocco"], height=110, key=k("prog"))
        P["soggetti"]["impresa"] = st.text_input("Impresa installatrice (se nota)", P["soggetti"]["impresa"], key=k("imp"))
    with c3:
        d["cod_progetto"] = st.text_input("Codice progetto", d["cod_progetto"], key=k("cod"))
        d["n_doc"] = st.text_input("N. elaborato", d["n_doc"], key=k("ndoc"))
        d["revisione"] = st.text_input("Revisione", d["revisione"], key=k("rev"))
        try:
            data_val = datetime.strptime(d["data"], "%d/%m/%Y").date()
        except (ValueError, TypeError):
            data_val = date.today()
        d["data"] = st.date_input("Data", data_val, format="DD/MM/YYYY", key=k("data")).strftime("%d/%m/%Y")
        d["luogo_firma"] = st.text_input("Luogo di firma", d["luogo_firma"], key=k("lf"))

    st.subheader("Elenco revisioni")
    rev_df = st.data_editor(sorgente("revs", lambda: pd.DataFrame(P["revisioni"], columns=["Rev", "Data", "Descrizione", "Redatto", "Approvato"])),
                            num_rows="dynamic", width="stretch", key=k("revs"))
    P["revisioni"] = rev_df.fillna("").to_dict("records")

# ---------------------------------------------------------------------------
with tab_forn:
    f = P["fornitura"]
    c1, c2, c3 = st.columns(3)
    with c1:
        f["distributore"] = st.text_input("Distributore", f["distributore"], key=k("distr"))
        f["pod"] = st.text_input("POD", f["pod"], key=k("pod"))
        f["ubicazione_contatore"] = st.text_input("Ubicazione punto di consegna/contatore", f["ubicazione_contatore"], key=k("cont"))
        alim = ["Monofase 230 V", "Trifase 400 V"]
        f["alimentazione"] = st.selectbox("Alimentazione", alim, index=alim.index(f["alimentazione"]) if f["alimentazione"] in alim else 0, key=k("alim"))
    with c2:
        sist = ["TT", "TN-S", "TN-C-S"]
        f["sistema"] = st.selectbox("Sistema di distribuzione", sist, index=sist.index(f["sistema"]) if f["sistema"] in sist else 0, key=k("sist"))
        f["potenza_impegnata_kw"] = st.number_input("Potenza impegnata (kW)", 0.5, 10000.0, float(f["potenza_impegnata_kw"]), 0.5, key=k("pimp"))
        f["potenza_disponibile_kw"] = st.number_input("Potenza disponibile (kW)", 0.5, 11000.0, float(f["potenza_disponibile_kw"]), 0.5, key=k("pdisp"))
        P["parametri"]["ra_ohm"] = st.number_input("Resistenza di terra Ra di progetto (Ω) – sistemi TT", 0.1, 2000.0,
                                                   float(P["parametri"]["ra_ohm"]), 1.0, key=k("ra"))
    with c3:
        f["icc_trifase_ka"] = st.number_input("Icc trifase al punto di consegna (kA)", 0.5, 100.0, float(f["icc_trifase_ka"]), 0.5, key=k("icc3"),
                                              help="CEI 0-21: in assenza di dati del distributore 10 kA (forniture trifase ≤ 33 kW), 15 kA oltre")
        f["icc_monofase_ka"] = st.number_input("Icc fase-neutro al punto di consegna (kA)", 0.5, 100.0, float(f["icc_monofase_ka"]), 0.5, key=k("icc1"),
                                               help="CEI 0-21: 6 kA in assenza di dati del distributore")
        f["superficie_m2"] = st.number_input("Superficie servita (m²)", 0.0, 1_000_000.0, float(f["superficie_m2"]), 10.0, key=k("sup"))
        f["condominiale"] = st.checkbox("Utenza condominiale", bool(f["condominiale"]), key=k("cond"))
        f["media_tensione"] = st.checkbox("Utenza alimentata in MT (> 1000 V)", bool(f["media_tensione"]), key=k("mt"))

    P["ambienti"] = st.multiselect("Ambienti e applicazioni particolari", list(testi.AMBIENTI_PARTICOLARI),
                                   default=[a for a in P["ambienti"] if a in testi.AMBIENTI_PARTICOLARI], key=k("amb"))

    doc_prev = costruisci_documento(P)
    obbligo, motivo = doc_prev["obbligo_progetto"]
    (st.warning if obbligo else st.info)(
        f"**Progetto da professionista iscritto all'albo (D.M. 37/2008 art. 5): {'OBBLIGATORIO' if obbligo else 'non obbligatorio'}** – {motivo}")

# ---------------------------------------------------------------------------
with tab_descr:
    P["descrizione"] = st.text_area(
        "Descrizione dell'impianto (distribuzione, condutture, utilizzatori, comandi, illuminazione, ecc.)",
        P["descrizione"], height=200, key=k("descr"))
    st.subheader("Quadri elettrici")
    q_df = st.data_editor(sorgente("quadri", lambda: pd.DataFrame(P["quadri"], columns=["Quadro", "Ubicazione", "Norma", "IP", "Interruttore generale", "Icc [kA]"])),
                          num_rows="dynamic", width="stretch", key=k("quadri"),
                          column_config={"Norma": st.column_config.SelectboxColumn(
                              options=["CEI EN 61439-1/-2", "CEI EN 61439-3", "CEI EN 61439-4 (ASC)", "CEI 23-51"])})
    P["quadri"] = q_df.fillna("").to_dict("records")
    c1, c2 = st.columns(2)
    with c1:
        P["terra"]["dispersore"] = st.text_area("Impianto di terra – dispersore", P["terra"]["dispersore"], height=90, key=k("disp"))
        P["terra"]["equipotenziali"] = st.text_area("Collegamenti equipotenziali", P["terra"]["equipotenziali"], height=90, key=k("eq"))
    with c2:
        P["spd"] = st.text_area("Protezione contro le sovratensioni (SPD)", P["spd"], height=90, key=k("spd"))
        P["norme_extra"] = st.text_area("Norme aggiuntive (una per riga)", P["norme_extra"], height=90, key=k("nx"))
    P["note"] = st.text_area("Note e prescrizioni aggiuntive", P["note"], height=90, key=k("note"))
    all_df = st.data_editor(sorgente("all", lambda: pd.DataFrame({"Allegato": P["allegati"]})), num_rows="dynamic", width="stretch", key=k("all"))
    P["allegati"] = [a for a in all_df["Allegato"].fillna("").tolist() if str(a).strip()]

# ---------------------------------------------------------------------------
with tab_linee:
    st.markdown(
        "Una riga per circuito. **Posa**: " + " · ".join(f"`{m}`" for m in cavi.METODI_POSA) +
        " (A1/A2 in parete isolante, B1/B2 in tubo/canale, C a parete, E in aria/passerella, D1 interrato). "
        "Per D1 la temperatura di riferimento è quella del terreno (tipicamente 20 °C). "
        "**Iz manuale** > 0 sostituisce il valore tabellare (es. dati costruttore)."
    )
    df = sorgente("linee", lambda: pd.DataFrame(P["linee"], columns=CAMPI_LINEA))
    sezioni = [float(s) for s in cavi.SEZIONI_MM2]
    cfg = {
        "sigla": st.column_config.TextColumn("Linea", required=True),
        "descrizione": st.column_config.TextColumn("Descrizione"),
        "quadro": st.column_config.TextColumn("Quadro"),
        "fasi": st.column_config.SelectboxColumn("Fasi", options=["1F+N", "3F+N", "3F"], required=True),
        "potenza_kw": st.column_config.NumberColumn("P [kW]", min_value=0.0, step=0.1),
        "ku": st.column_config.NumberColumn("Ku", min_value=0.0, max_value=1.0, step=0.05),
        "cosphi": st.column_config.NumberColumn("cosφ", min_value=0.1, max_value=1.0, step=0.01),
        "lunghezza_m": st.column_config.NumberColumn("L [m]", min_value=0.0, step=1.0),
        "tipo_cavo": st.column_config.SelectboxColumn("Cavo", options=list(cavi.TIPI_CAVO), required=True),
        "posa": st.column_config.SelectboxColumn("Posa", options=list(cavi.METODI_POSA), required=True),
        "sezione_mm2": st.column_config.SelectboxColumn("Sez. [mm²]", options=sezioni, required=True),
        "sezione_pe_mm2": st.column_config.SelectboxColumn("PE [mm²]", options=sezioni, required=True),
        "temp_ambiente_c": st.column_config.NumberColumn("T amb. [°C]", min_value=10, max_value=60, step=5),
        "circuiti_raggruppati": st.column_config.NumberColumn("N. circuiti raggr.", min_value=1, max_value=20, step=1),
        "k_aggiuntivo": st.column_config.NumberColumn("k agg.", min_value=0.1, max_value=1.5, step=0.05),
        "iz_manuale_a": st.column_config.NumberColumn("Iz manuale [A]", min_value=0.0, step=1.0),
        "protezione": st.column_config.SelectboxColumn("Interruttore", options=["MCB CEI EN 60898-1", "MCCB CEI EN 60947-2"]),
        "curva": st.column_config.SelectboxColumn("Curva", options=["B", "C", "D", "K", "Z"]),
        "in_a": st.column_config.NumberColumn("In [A]", min_value=0.5, step=1.0),
        "im_a": st.column_config.NumberColumn("Im [A] (MCCB)", min_value=0.0, step=10.0),
        "pdi_ka": st.column_config.NumberColumn("PdI [kA]", min_value=1.0, step=0.5),
        "i2t_a2s": st.column_config.NumberColumn("I²t passante [A²s]", min_value=0.0, step=1000.0),
        "diff_tipo": st.column_config.SelectboxColumn("Diff. tipo", options=TIPI_DIFFERENZIALE),
        "idn_ma": st.column_config.NumberColumn("Idn [mA]", min_value=0.0, step=10.0),
        "dv_monte_perc": st.column_config.NumberColumn("ΔV a monte [%]", min_value=0.0, step=0.1),
        "ricarica_ve": st.column_config.CheckboxColumn("Ricarica VE"),
    }
    edited = st.data_editor(df, num_rows="dynamic", width="stretch", column_config=cfg, key=k("linee"), hide_index=True)
    righe = []
    default = asdict(Linea())
    for r in edited.to_dict("records"):
        righe.append({c: (default[c] if (r.get(c) is None or r.get(c) != r.get(c)) else r.get(c)) for c in CAMPI_LINEA})
    P["linee"] = righe

# ---------------------------------------------------------------------------
par, linee, risultati, bil = calcola(P)

with tab_ver:
    n_ko = sum(1 for r in risultati if not r.conforme)
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Linee verificate", len(risultati))
    m2.metric("Linee non conformi", n_ko)
    m3.metric("Potenza contemporanea", f"{bil['p_contemporanea_kw']:.1f} kW")
    m4.metric("Potenza impegnata", f"{bil['potenza_impegnata_kw']:.1f} kW")
    if not bil["esito"]:
        st.error("La potenza contemporanea supera la potenza impegnata: valutare aumento di potenza o gestione carichi.")
    tab_ris = pd.DataFrame([{
        "Linea": r.sigla, "Ib [A]": round(r.ib_a, 1), "Iz [A]": round(r.iz_a, 1), "ΔV tot [%]": round(r.dv_tot_perc, 2),
        "Icc min [A]": round(r.icc_min_a), "Im [A]": round(r.im_a), "Zs [Ω]": round(r.zs_ohm, 3),
        "Esito": r.errore or r.esito_sintetico,
    } for r in risultati])
    st.dataframe(tab_ris, width="stretch", hide_index=True)
    for r in risultati:
        with st.expander(f"{'✅' if r.conforme else '❌'} {r.sigla} – dettaglio verifiche"):
            if r.errore:
                st.error(r.errore)
            for v in r.verifiche:
                st.markdown(f"{'✅' if v.esito else '❌'} **{v.nome}** – {v.dettaglio}")
            for a in r.avvisi:
                st.caption(f"ℹ️ {a}")

# ---------------------------------------------------------------------------
with tab_pdf:
    mancanti = [n for n, v in [("Committente", P["documento"]["committente"]), ("Ubicazione", P["documento"]["indirizzo"]),
                               ("Oggetto", P["documento"]["oggetto"]), ("Progettista", P["soggetti"]["progettista_blocco"])]
                if not str(v).strip()]
    if mancanti:
        st.warning("Campi da completare: " + ", ".join(mancanti))
    if any(not r.conforme for r in risultati):
        st.warning("Alcune linee non superano le verifiche: il PDF le riporterà come NON OK.")
    timbro = st.file_uploader("Timbro/firma per la copertina (PNG, opzionale)", type=["png"], key=k("timbro"))
    if st.button("Genera relazione PDF", type="primary"):
        documento = costruisci_documento(P, timbro.getvalue() if timbro else None)
        st.session_state.pdf = genera_pdf(documento)
    if st.session_state.get("pdf"):
        nome = f"Relazione_Tecnica_{P['documento'].get('cod_progetto') or 'progetto'}_rev{P['documento'].get('revisione', '00')}.pdf"
        st.download_button("Scarica PDF", st.session_state.pdf, file_name=nome.replace(" ", "_"), mime="application/pdf")
