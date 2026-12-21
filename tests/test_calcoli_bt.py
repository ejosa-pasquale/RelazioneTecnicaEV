import math

import pytest

from relazione_progetto import cavi
from relazione_progetto.calcoli_bt import (
    Linea, ParametriImpianto, bilancio_potenze, caduta_tensione_perc, corrente_impiego,
    obbligo_progetto_professionista, verifica_linea,
)
from relazione_progetto.documento import carica_json, costruisci_documento, nuovo_progetto, salva_json
from relazione_progetto.pdf import genera_pdf


def test_corrente_impiego_monofase_e_trifase():
    assert corrente_impiego(2.3, "1F+N", 1.0) == pytest.approx(10.0)
    assert corrente_impiego(22, "3F+N", 1.0) == pytest.approx(22000 / (math.sqrt(3) * 400))
    assert corrente_impiego(4, "1F+N", 1.0, ku=0.5) == pytest.approx(2000 / 230)


def test_portate_tabellari_note():
    # Valori di riferimento IEC 60364-5-52 / CEI UNEL 35024/1
    assert cavi.portata_iz0("PVC", 2, "B1", 2.5) == 24
    assert cavi.portata_iz0("PVC", 3, "C", 6) == 41
    assert cavi.portata_iz0("EPR", 2, "C", 4) == 45
    assert cavi.portata_iz0("EPR", 3, "E", 16) == 100
    with pytest.raises(ValueError):
        cavi.portata_iz0("PVC", 2, "B1", 185)  # non tabellata
    with pytest.raises(ValueError):
        cavi.portata_iz0("PVC", 2, "C", 3)  # sezione non unificata


def test_fattori_correzione():
    assert cavi.k_temperatura("PVC", 40, interrato=False) == pytest.approx(0.87)
    assert cavi.k_temperatura("EPR", 30, interrato=False) == 1.0
    assert cavi.k_temperatura("EPR", 20, interrato=True) == 1.0
    assert cavi.k_temperatura("PVC", 32.5, interrato=False) == pytest.approx(0.97)
    assert cavi.k_raggruppamento(3, "B2") == 0.70
    assert cavi.k_raggruppamento(10, "B2") == 0.45  # cautelativo: valore per 12 circuiti
    assert cavi.k_raggruppamento(3, "E") == 0.82


def test_resistenza_a_temperatura():
    assert cavi.resistenza_ohm_km(2.5, 20) == pytest.approx(7.98)
    assert cavi.resistenza_ohm_km(2.5, 90) == pytest.approx(7.98 * (1 + 0.00393 * 70))


def test_caduta_tensione_calcolo_manuale():
    ib, l, s = 16.0, 30.0, 2.5
    r = 7.98 * (1 + 0.00393 * 70)
    x = cavi.reattanza_ohm_km(2.5)
    atteso = 2 * ib * l / 1000 * (r * 1.0 + x * 0.0) / 230 * 100
    assert caduta_tensione_perc(ib, l, s, "1F+N", 1.0, 90) == pytest.approx(atteso)


def test_sezione_pe_tab_54f():
    assert cavi.sezione_pe_minima(10) == 10
    assert cavi.sezione_pe_minima(25) == 16
    assert cavi.sezione_pe_minima(70) == 35


def test_linea_conforme_tt():
    par = ParametriImpianto(sistema="TT", ra_ohm=30)
    r = verifica_linea(Linea(potenza_kw=2.0, lunghezza_m=20, sezione_mm2=2.5, sezione_pe_mm2=2.5, in_a=16), par)
    assert r.conforme, r.esito_sintetico
    assert r.iz_a == pytest.approx(30.0)  # EPR, B2, 2 conduttori caricati, 30 °C


def test_linea_non_conforme_rileva_tutti_i_problemi():
    par = ParametriImpianto(sistema="TT", ra_ohm=30, icc_monofase_ka=6)
    l = Linea(potenza_kw=4.0, lunghezza_m=80, sezione_mm2=2.5, sezione_pe_mm2=1.5, in_a=32, pdi_ka=4.5)
    r = verifica_linea(l, par)
    ko = {v.nome for v in r.verifiche if not v.esito}
    assert {"Sovraccarico", "ΔV", "PdI", "Cortocircuito", "Sezione PE"} <= ko


def test_tt_senza_differenziale_non_verifica():
    par = ParametriImpianto(sistema="TT", ra_ohm=30)
    r = verifica_linea(Linea(diff_tipo="Nessuno", idn_ma=0), par)
    assert not next(v for v in r.verifiche if v.nome == "Contatti indiretti").esito


def test_tn_con_magnetotermico():
    par = ParametriImpianto(sistema="TN-S", icc_monofase_ka=6)
    r = verifica_linea(Linea(lunghezza_m=15, diff_tipo="Nessuno", idn_ma=0, in_a=16), par)
    v = next(v for v in r.verifiche if v.nome == "Contatti indiretti")
    assert v.esito
    assert r.zs_ohm * r.im_a <= 230


def test_ricarica_ve_richiede_rcd_adeguato():
    par = ParametriImpianto()
    base = dict(fasi="3F+N", potenza_kw=11, lunghezza_m=25, sezione_mm2=6, sezione_pe_mm2=6, in_a=20,
                pdi_ka=10, ricarica_ve=True)
    ko = verifica_linea(Linea(diff_tipo="A", **base), par)
    ok = verifica_linea(Linea(diff_tipo="B", **base), par)
    assert not next(v for v in ko.verifiche if v.nome == "Ricarica VE (722)").esito
    assert ok.conforme, ok.esito_sintetico


def test_iz_manuale_e_dati_errati():
    par = ParametriImpianto()
    r = verifica_linea(Linea(iz_manuale_a=50, sezione_mm2=10, sezione_pe_mm2=10, in_a=40), par)
    assert r.iz_a == 50
    r = verifica_linea(Linea(tipo_cavo="XYZ"), par)
    assert r.errore and not r.conforme


def test_bilancio_potenze():
    par = ParametriImpianto(kc_contemporaneita=0.8, potenza_impegnata_kw=6)
    b = bilancio_potenze([Linea(potenza_kw=4, ku=1), Linea(potenza_kw=4, ku=0.5)], par)
    assert b["p_contemporanea_kw"] == pytest.approx(4.8)
    assert b["esito"]


@pytest.mark.parametrize("dest,p,s,atteso", [
    ("Residenziale", 3, 100, False),
    ("Residenziale", 6.5, 100, True),
    ("Residenziale", 3, 450, True),
    ("Altro", 3, 150, False),
    ("Altro", 3, 250, True),
    ("Altro", 10, 50, True),
])
def test_obbligo_progetto_dm37(dest, p, s, atteso):
    assert obbligo_progetto_professionista(dest, p, s, False)[0] is atteso


def test_salvataggio_e_pdf():
    p = nuovo_progetto()
    p["documento"]["committente"] = "Prova S.r.l."
    p2 = carica_json(salva_json(p))
    assert p2["documento"]["committente"] == "Prova S.r.l."
    pdf = genera_pdf(costruisci_documento(p2))
    assert pdf[:4] == b"%PDF" and len(pdf) > 5000
