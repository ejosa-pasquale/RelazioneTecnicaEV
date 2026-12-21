"""Modello dati del progetto e composizione dei capitoli della relazione."""
from __future__ import annotations

import copy
import json
from dataclasses import asdict, fields
from datetime import date
from typing import Any, Dict, List

from . import testi
from .calcoli_bt import Linea, ParametriImpianto, bilancio_potenze, obbligo_progetto_professionista, verifica_linea

VERSIONE_SCHEMA = 1

PROGETTO_DEFAULT: Dict[str, Any] = {
    "schema": VERSIONE_SCHEMA,
    "documento": {
        "nome_progetto": "",
        "oggetto": "",
        "cod_progetto": "",
        "n_doc": "RT-01",
        "revisione": "00",
        "data": date.today().strftime("%d/%m/%Y"),
        "committente": "",
        "indirizzo": "",
        "tipologia": testi.TIPOLOGIE[0],
        "tipo_intervento": "Nuovo impianto",
        "luogo_firma": "",
    },
    "revisioni": [{"Rev": "00", "Data": date.today().strftime("%d/%m/%Y"), "Descrizione": "Prima emissione", "Redatto": "", "Approvato": ""}],
    "soggetti": {
        "progettista_blocco": "",
        "impresa": "",
    },
    "fornitura": {
        "distributore": "",
        "pod": "",
        "alimentazione": "Monofase 230 V",
        "sistema": "TT",
        "potenza_impegnata_kw": 6.0,
        "potenza_disponibile_kw": 6.6,
        "icc_trifase_ka": 10.0,
        "icc_monofase_ka": 6.0,
        "ubicazione_contatore": "",
        "superficie_m2": 100.0,
        "condominiale": False,
        "media_tensione": False,
    },
    "parametri": {"dv_max_perc": 4.0, "ul_v": 50.0, "ra_ohm": 30.0, "kc": 1.0},
    "ambienti": [],
    "descrizione": "",
    "terra": {
        "dispersore": "Dispersore esistente/da realizzare costituito da picchetti in acciaio zincato collegati al collettore principale di terra.",
        "equipotenziali": "Collegamenti equipotenziali principali delle masse estranee entranti nell'edificio al collettore di terra.",
    },
    "spd": "Valutazione del rischio da sovratensioni secondo CEI 64-8 art. 443: installazione di SPD di tipo 2 sul quadro generale.",
    "quadri": [
        {"Quadro": "QG", "Ubicazione": "", "Norma": "CEI EN 61439-3", "IP": "IP40", "Interruttore generale": "", "Icc [kA]": 6.0},
    ],
    "linee": [asdict(Linea())],
    "norme_extra": "",
    "allegati": list(testi.ALLEGATI_DEFAULT),
    "note": "",
}

CAMPI_LINEA = [f.name for f in fields(Linea)]


def nuovo_progetto() -> Dict[str, Any]:
    return copy.deepcopy(PROGETTO_DEFAULT)


def _merge(base: Dict[str, Any], dati: Dict[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(base)
    for k, v in (dati or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = v
    return out


def carica_json(testo: str | bytes) -> Dict[str, Any]:
    dati = json.loads(testo)
    if not isinstance(dati, dict):
        raise ValueError("File di progetto non valido")
    return _merge(PROGETTO_DEFAULT, dati)


def salva_json(progetto: Dict[str, Any]) -> str:
    return json.dumps(progetto, ensure_ascii=False, indent=2, default=str)


def linea_da_dict(d: Dict[str, Any]) -> Linea:
    base = asdict(Linea())
    for k in CAMPI_LINEA:
        if k in d and d[k] is not None and d[k] == d[k]:  # scarta NaN
            base[k] = d[k]
    for k, default in asdict(Linea()).items():
        try:
            if isinstance(default, bool):
                base[k] = bool(base[k])
            elif isinstance(default, int):
                base[k] = int(float(base[k]))
            elif isinstance(default, float):
                base[k] = float(str(base[k]).replace(",", "."))
            else:
                base[k] = str(base[k])
        except (TypeError, ValueError):
            base[k] = default
    return Linea(**base)


def parametri(progetto: Dict[str, Any]) -> ParametriImpianto:
    f, p = progetto["fornitura"], progetto["parametri"]
    return ParametriImpianto(
        sistema=f["sistema"],
        icc_trifase_ka=float(f["icc_trifase_ka"]),
        icc_monofase_ka=float(f["icc_monofase_ka"]),
        ra_ohm=float(p["ra_ohm"]),
        ul_v=float(p["ul_v"]),
        dv_max_perc=float(p["dv_max_perc"]),
        kc_contemporaneita=float(p["kc"]),
        potenza_impegnata_kw=float(f["potenza_impegnata_kw"]),
    )


def calcola(progetto: Dict[str, Any]):
    par = parametri(progetto)
    linee = [linea_da_dict(l) for l in progetto.get("linee", []) if str(l.get("sigla", "")).strip()]
    risultati = [verifica_linea(l, par) for l in linee]
    bil = bilancio_potenze(linee, par)
    return par, linee, risultati, bil


def costruisci_documento(progetto: Dict[str, Any], timbro_bytes: bytes | None = None) -> Dict[str, Any]:
    doc, f, sog = progetto["documento"], progetto["fornitura"], progetto["soggetti"]
    par, linee, risultati, bil = calcola(progetto)

    ambienti_speciali = any(("751" in a) or ("710" in a) for a in progetto.get("ambienti", []))
    obbligo, motivo = obbligo_progetto_professionista(
        "Residenziale" if doc["tipologia"] == "Residenziale" else "Altro",
        float(f["potenza_impegnata_kw"]), float(f["superficie_m2"]), ambienti_speciali,
        bool(f.get("condominiale")), bool(f.get("media_tensione")),
    )

    capitoli: List[tuple] = []

    # 1. Premessa
    premessa = testi.testo_premessa(doc)
    premessa += ("\n\nObbligo di progetto da parte di professionista iscritto all'albo (D.M. 37/2008 art. 5 c. 2): "
                 + ("SÌ – " if obbligo else "NO – ") + motivo + ".")
    capitoli.append(("Premessa e oggetto", [
        {"tipo": "testo", "testo": premessa},
        {"tipo": "kv", "righe": [
            ["Committente", doc["committente"]],
            ["Ubicazione impianto", doc["indirizzo"]],
            ["Oggetto", doc["oggetto"]],
            ["Destinazione d'uso", doc["tipologia"]],
            ["Tipo di intervento", doc["tipo_intervento"]],
            ["Progettista", sog["progettista_blocco"]],
            ["Impresa installatrice", sog["impresa"] or "Da individuare"],
        ]},
    ]))

    # 2. Norme
    capitoli.append(("Riferimenti legislativi e normativi", [
        {"tipo": "testo", "testo": "L'impianto è progettato in conformità alle seguenti disposizioni legislative e norme tecniche, "
                                   "nell'edizione vigente alla data del presente documento, comprese varianti e aggiornamenti:"},
        {"tipo": "elenco", "voci": testi.elenco_norme(doc["tipologia"], progetto.get("norme_extra", ""))},
    ]))

    # 3. Dati di progetto
    capitoli.append(("Dati di progetto", [
        {"tipo": "kv", "righe": [
            ["Distributore / POD", " – ".join(x for x in [f["distributore"], f"POD {f['pod']}" if f["pod"] else ""] if x) or "Da definire"],
            ["Ubicazione punto di consegna", f["ubicazione_contatore"]],
            ["Alimentazione", f"{f['alimentazione']} – 50 Hz"],
            ["Sistema di distribuzione", f["sistema"]],
            ["Potenza impegnata / disponibile", f"{float(f['potenza_impegnata_kw']):.1f} kW / {float(f['potenza_disponibile_kw']):.1f} kW"],
            ["Icc presunta al punto di consegna", f"trifase {float(f['icc_trifase_ka']):.1f} kA – fase-neutro {float(f['icc_monofase_ka']):.1f} kA (CEI 0-21)"],
            ["Superficie servita", f"{float(f['superficie_m2']):.0f} m²"],
            ["Caduta di tensione massima ammessa", f"{par.dv_max_perc:.1f} %"],
            ["Tensione di contatto limite UL", f"{par.ul_v:.0f} V"],
            ["Resistenza di terra di progetto (TT)", f"{par.ra_ohm:.1f} Ω" if par.sistema == "TT" else "—"],
            ["Ambienti particolari", ", ".join(progetto.get("ambienti", [])) or "Nessuno"],
        ]},
    ]))

    # 4. Descrizione
    blocchi_descr: List[Dict[str, Any]] = []
    if progetto.get("descrizione", "").strip():
        blocchi_descr.append({"tipo": "testo", "testo": progetto["descrizione"]})
    quadri = progetto.get("quadri", [])
    if quadri:
        blocchi_descr.append({"tipo": "titolo", "testo": "Quadri elettrici"})
        righe = [["Quadro", "Ubicazione", "Norma", "IP", "Interruttore generale", "Icc [kA]"]]
        for q in quadri:
            righe.append([q.get("Quadro", ""), q.get("Ubicazione", ""), q.get("Norma", ""), q.get("IP", ""),
                          q.get("Interruttore generale", ""), q.get("Icc [kA]", "")])
        blocchi_descr.append({"tipo": "tabella", "righe": righe, "larghezze": [16, 40, 32, 14, 52, 20]})
    capitoli.append(("Descrizione dell'impianto", blocchi_descr or [{"tipo": "testo", "testo": "—"}]))

    # 5. Criteri
    capitoli.append(("Criteri di progetto e metodi di calcolo", [
        {"tipo": "testo", "testo": testi.testo_criteri({"dv_max_perc": par.dv_max_perc, "ul_v": par.ul_v})},
    ]))

    # 6. Bilancio potenze
    righe = [["Linea", "Descrizione", "P inst. [kW]", "Ku", "P utilizzata [kW]"]]
    for l in linee:
        righe.append([l.sigla, l.descrizione, f"{l.potenza_kw:.2f}", f"{l.ku:.2f}", f"{l.potenza_kw * l.ku:.2f}"])
    righe.append(["", "TOTALE", f"{bil['p_installata_kw']:.2f}", "", f"{bil['p_utilizzata_kw']:.2f}"])
    capitoli.append(("Bilancio delle potenze", [
        {"tipo": "tabella", "righe": righe, "larghezze": [20, 80, 25, 20, 29]},
        {"tipo": "testo", "testo": (
            f"Applicando il coefficiente di contemporaneità Kc = {par.kc_contemporaneita:.2f} la potenza contemporanea "
            f"risulta {bil['p_contemporanea_kw']:.2f} kW, a fronte di una potenza impegnata di "
            f"{bil['potenza_impegnata_kw']:.1f} kW (disponibile {float(f['potenza_disponibile_kw']):.1f} kW). "
            + ("La fornitura risulta adeguata." if bil["esito"] else
               "ATTENZIONE: la potenza contemporanea supera la potenza impegnata: valutare un aumento di potenza "
               "o un sistema di gestione dei carichi."))},
    ]))

    # 7. Sicurezza
    sic = [
        {"tipo": "titolo", "testo": "Protezione contro i contatti diretti"},
        {"tipo": "testo", "testo": testi.testo_contatti_diretti()},
        {"tipo": "titolo", "testo": "Protezione contro i contatti indiretti e impianto di terra"},
        {"tipo": "testo", "testo": (
            f"Il sistema di distribuzione è di tipo {par.sistema}. La protezione è realizzata mediante interruzione "
            f"automatica dell'alimentazione coordinata con l'impianto di terra; le verifiche per singola linea sono "
            f"riportate nelle tabelle di calcolo.\n\nDispersore: {progetto['terra']['dispersore']}\n\n"
            f"Collegamenti equipotenziali: {progetto['terra']['equipotenziali']}")},
        {"tipo": "titolo", "testo": "Protezione contro le sovratensioni"},
        {"tipo": "testo", "testo": progetto.get("spd", "")},
    ]
    capitoli.append(("Sicurezza elettrica", sic))

    # 8. Ambienti particolari
    amb = progetto.get("ambienti", [])
    if amb:
        blocchi = []
        for a in amb:
            blocchi.append({"tipo": "titolo", "testo": a})
            blocchi.append({"tipo": "testo", "testo": testi.AMBIENTI_PARTICOLARI.get(a, "")})
        capitoli.append(("Prescrizioni per ambienti e applicazioni particolari", blocchi))

    # 9. Esito verifiche
    n_ok = sum(1 for r in risultati if r.conforme)
    sintesi = (f"Sono state verificate {len(risultati)} linee: {n_ok} risultano conformi a tutte le verifiche"
               + ("." if n_ok == len(risultati) else f", {len(risultati) - n_ok} richiedono una revisione del dimensionamento (vedi tabelle)."))
    capitoli.append(("Sintesi dei risultati di calcolo", [{"tipo": "testo", "testo": sintesi}]))

    # 10. Verifiche iniziali
    capitoli.append(("Verifiche iniziali e documentazione", [{"tipo": "testo", "testo": testi.testo_verifiche_iniziali()}]))

    if progetto.get("note", "").strip():
        capitoli.append(("Note e prescrizioni aggiuntive", [{"tipo": "testo", "testo": progetto["note"]}]))

    progettista_nome = (sog["progettista_blocco"].strip().splitlines() or [""])[0]
    return {
        **doc,
        "progettista_blocco": sog["progettista_blocco"],
        "progettista_nome": progettista_nome,
        "revisioni": progetto.get("revisioni", []),
        "capitoli": capitoli,
        "linee": [asdict(l) for l in linee],
        "risultati": [r.as_dict() for r in risultati],
        "allegati": progetto.get("allegati", []),
        "timbro_bytes": timbro_bytes,
        "obbligo_progetto": (obbligo, motivo),
        "bilancio": bil,
    }
