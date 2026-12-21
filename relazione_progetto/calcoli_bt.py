"""Motore di calcolo e verifica delle linee BT (CEI 64-8).

Verifiche eseguite per ogni linea:
1. Corrente d'impiego Ib (con coefficiente di utilizzo Ku).
2. Portata Iz = Iz0 · k_temp · k_gruppo · k_agg (o valore imposto dall'utente).
3. Sovraccarico (CEI 64-8 art. 433.2): Ib ≤ In ≤ Iz. La seconda condizione If ≤ 1,45·Iz
   è automaticamente soddisfatta per interruttori CEI EN 60898-1 (If = 1,45·In) e
   CEI EN 60947-2 (If = 1,30·In) quando In ≤ Iz.
4. Caduta di tensione con R alla temperatura massima di esercizio del cavo (cautelativo).
5. Potere di interruzione: PdI ≥ Icc massima presunta all'origine della linea (art. 434.3.1).
6. Corto circuito a fondo linea: Icc_min ≥ Im (intervento magnetico istantaneo) e
   energia specifica: tempo ammissibile (K·S/Icc_min)² ≥ 0,1 s; se disponibile
   l'I²t passante del costruttore, verifica I²t ≤ K²S² (art. 434.3.2).
7. Contatti indiretti (art. 413.1): TT → Ra·Idn ≤ UL; TN → Zs·Ia ≤ U0.
8. Sezione del conduttore di protezione (tab. 54F).
9. Prescrizioni specifiche per circuiti di ricarica veicoli elettrici (sez. 722).
"""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from math import sqrt
from typing import List, Optional

from . import cavi

U0 = 230.0
UN = 400.0
SOGLIA_T_CTO_S = 0.1  # tempo massimo di intervento magnetico assunto per la verifica termica

MOLTIPLICATORI_CURVA = {"B": 5.0, "C": 10.0, "D": 20.0, "K": 14.0, "Z": 3.0}

TIPI_DIFFERENZIALE = ["Nessuno", "AC", "A", "F", "A + RDC-DD 6 mA", "B"]


@dataclass
class ParametriImpianto:
    sistema: str = "TT"                 # "TT", "TN-S", "TN-C-S"
    icc_trifase_ka: float = 10.0       # Icc presunta al punto di consegna (CEI 0-21)
    icc_monofase_ka: float = 6.0
    ra_ohm: float = 30.0                # resistenza di terra (TT)
    ul_v: float = 50.0                  # tensione di contatto limite
    dv_max_perc: float = 4.0
    kc_contemporaneita: float = 1.0
    potenza_impegnata_kw: float = 6.0


@dataclass
class Linea:
    sigla: str = "L1"
    descrizione: str = "Prese"
    quadro: str = "QG"
    fasi: str = "1F+N"                   # "1F+N", "3F", "3F+N"
    potenza_kw: float = 2.0
    ku: float = 1.0
    cosphi: float = 0.95
    lunghezza_m: float = 20.0
    tipo_cavo: str = "FG16OM16"
    posa: str = "B2"
    sezione_mm2: float = 2.5
    sezione_pe_mm2: float = 2.5
    temp_ambiente_c: float = 30.0
    circuiti_raggruppati: int = 1
    k_aggiuntivo: float = 1.0
    iz_manuale_a: float = 0.0           # >0 per imporre Iz (dato costruttore / calcolo specifico)
    protezione: str = "MCB CEI EN 60898-1"  # oppure "MCCB CEI EN 60947-2"
    curva: str = "C"
    in_a: float = 16.0
    im_a: float = 0.0                   # soglia magnetica (MCCB); 0 → da curva
    pdi_ka: float = 6.0
    i2t_a2s: float = 0.0                # I²t passante dichiarato dal costruttore (opzionale)
    diff_tipo: str = "A"
    idn_ma: float = 30.0
    dv_monte_perc: float = 0.0
    ricarica_ve: bool = False


@dataclass
class Verifica:
    nome: str
    esito: bool
    dettaglio: str


@dataclass
class RisultatoLinea:
    sigla: str
    ib_a: float = 0.0
    iz_a: float = 0.0
    iz0_a: float = 0.0
    k_temp: float = 1.0
    k_gruppo: float = 1.0
    dv_perc: float = 0.0
    dv_tot_perc: float = 0.0
    icc_max_ka: float = 0.0
    icc_min_a: float = 0.0
    im_a: float = 0.0
    zs_ohm: float = 0.0
    t_amm_s: float = 0.0
    verifiche: List[Verifica] = field(default_factory=list)
    avvisi: List[str] = field(default_factory=list)
    errore: str = ""

    @property
    def conforme(self) -> bool:
        return not self.errore and all(v.esito for v in self.verifiche)

    @property
    def esito_sintetico(self) -> str:
        if self.errore:
            return "DATI"
        ko = [v.nome for v in self.verifiche if not v.esito]
        return "OK" if not ko else "NO: " + ", ".join(ko)

    def as_dict(self) -> dict:
        d = asdict(self)
        d["conforme"] = self.conforme
        d["esito_sintetico"] = self.esito_sintetico
        return d


def is_trifase(fasi: str) -> bool:
    return str(fasi).upper().startswith("3")


def corrente_impiego(p_kw: float, fasi: str, cosphi: float, ku: float = 1.0) -> float:
    """Ib = Ku·P / (k·V·cosφ), k=1 e V=230 V in monofase, k=√3 e V=400 V in trifase."""
    p_w = max(0.0, p_kw) * 1000.0 * max(0.0, ku)
    cos = min(max(cosphi, 0.1), 1.0)
    if is_trifase(fasi):
        return p_w / (sqrt(3) * UN * cos)
    return p_w / (U0 * cos)


def caduta_tensione_perc(ib: float, l_m: float, sezione: float, fasi: str, cosphi: float, theta: float, classe: int = 5) -> float:
    """ΔV% = k·Ib·L·(R·cosφ + X·sinφ)/Vn·100; k=2 (monofase, Vn=230) o √3 (trifase, Vn=400)."""
    r = cavi.resistenza_ohm_km(sezione, theta, classe)
    x = cavi.reattanza_ohm_km(sezione)
    cos = min(max(cosphi, 0.1), 1.0)
    sin = sqrt(max(0.0, 1.0 - cos ** 2))
    l_km = l_m / 1000.0
    if is_trifase(fasi):
        return sqrt(3) * ib * l_km * (r * cos + x * sin) / UN * 100.0
    return 2.0 * ib * l_km * (r * cos + x * sin) / U0 * 100.0


def soglia_magnetica(linea: Linea) -> float:
    if linea.im_a and linea.im_a > 0:
        return float(linea.im_a)
    mult = MOLTIPLICATORI_CURVA.get(str(linea.curva).strip().upper(), 10.0)
    return mult * max(linea.in_a, 0.1)


def icc_minima_fondo_linea(linea: Linea, par: ParametriImpianto, tipo: cavi.TipoCavo) -> tuple[float, float]:
    """Corrente di guasto minima a fondo linea e impedenza dell'anello di guasto Zs.

    Anello: impedenza a monte (U0/Icc monofase al punto di consegna) + conduttore di fase + ritorno
    (neutro nei TT / PE nei TN), con resistenza a θ_max e fattore di tensione c_min = 0,95 (CEI EN 60909-0).
    Per linee 3F senza neutro in TT si considera il guasto fase-fase a 400 V.
    """
    theta = tipo.theta_max
    l_km = linea.lunghezza_m / 1000.0
    z_monte = U0 / (max(par.icc_monofase_ka, 0.1) * 1000.0)
    rf = cavi.resistenza_ohm_km(linea.sezione_mm2, theta, tipo.classe_conduttore)
    xf = cavi.reattanza_ohm_km(linea.sezione_mm2)
    tn = par.sistema.upper().startswith("TN")
    s_ritorno = linea.sezione_pe_mm2 if tn else linea.sezione_mm2
    rr = cavi.resistenza_ohm_km(s_ritorno, theta, tipo.classe_conduttore)
    xr = cavi.reattanza_ohm_km(s_ritorno)
    z_linea = l_km * sqrt((rf + rr) ** 2 + (xf + xr) ** 2)
    zs = z_monte + z_linea
    if is_trifase(linea.fasi) and linea.fasi.upper() == "3F" and not tn:
        z_monte_ff = UN / (sqrt(3) * max(par.icc_trifase_ka, 0.1) * 1000.0) * 2.0
        icc = 0.95 * UN / (z_monte_ff + 2.0 * l_km * sqrt(rf ** 2 + xf ** 2))
        return icc, zs
    return 0.95 * U0 / zs, zs


def verifica_linea(linea: Linea, par: ParametriImpianto) -> RisultatoLinea:
    res = RisultatoLinea(sigla=linea.sigla)
    tipo = cavi.TIPI_CAVO.get(linea.tipo_cavo)
    if tipo is None:
        res.errore = f"Tipo cavo '{linea.tipo_cavo}' non in archivio"
        return res
    try:
        cavi._idx(linea.sezione_mm2)
        cavi._idx(linea.sezione_pe_mm2)
    except ValueError as e:
        res.errore = str(e)
        return res

    trifase = is_trifase(linea.fasi)
    interrato = linea.posa == "D1"

    # 1) Ib
    res.ib_a = corrente_impiego(linea.potenza_kw, linea.fasi, linea.cosphi, linea.ku)

    # 2) Iz
    if linea.iz_manuale_a and linea.iz_manuale_a > 0:
        res.iz_a = float(linea.iz_manuale_a)
        res.avvisi.append("Iz imposta manualmente dall'utente")
    else:
        try:
            caricati = 3 if trifase else 2
            res.iz0_a = cavi.portata_iz0(tipo.isolante, caricati, linea.posa, linea.sezione_mm2)
        except ValueError as e:
            res.errore = str(e)
            return res
        res.k_temp = cavi.k_temperatura(tipo.isolante, linea.temp_ambiente_c, interrato)
        res.k_gruppo = cavi.k_raggruppamento(linea.circuiti_raggruppati, linea.posa)
        res.iz_a = res.iz0_a * res.k_temp * res.k_gruppo * max(linea.k_aggiuntivo, 0.0)
        if interrato and linea.circuiti_raggruppati > 1 and linea.k_aggiuntivo >= 1.0:
            res.avvisi.append("Posa interrata con più circuiti: inserire k aggiuntivo (tab. B.52.18/19)")

    # 3) Sovraccarico
    ok_ol = res.ib_a <= linea.in_a <= res.iz_a + 1e-9
    res.verifiche.append(Verifica(
        "Sovraccarico",
        ok_ol,
        f"Ib={res.ib_a:.1f} A ≤ In={linea.in_a:.0f} A ≤ Iz={res.iz_a:.1f} A",
    ))

    # 4) Caduta di tensione
    res.dv_perc = caduta_tensione_perc(res.ib_a, linea.lunghezza_m, linea.sezione_mm2, linea.fasi,
                                       linea.cosphi, tipo.theta_max, tipo.classe_conduttore)
    res.dv_tot_perc = res.dv_perc + max(linea.dv_monte_perc, 0.0)
    res.verifiche.append(Verifica(
        "ΔV",
        res.dv_tot_perc <= par.dv_max_perc + 1e-9,
        f"ΔV linea {res.dv_perc:.2f}% + monte {linea.dv_monte_perc:.2f}% = {res.dv_tot_perc:.2f}% ≤ {par.dv_max_perc:.1f}%",
    ))

    # 5) Potere di interruzione
    res.icc_max_ka = par.icc_trifase_ka if trifase else par.icc_monofase_ka
    res.verifiche.append(Verifica(
        "PdI",
        linea.pdi_ka >= res.icc_max_ka,
        f"PdI {linea.pdi_ka:.1f} kA ≥ Icc max {res.icc_max_ka:.1f} kA",
    ))

    # 6) Corto circuito a fondo linea
    res.icc_min_a, res.zs_ohm = icc_minima_fondo_linea(linea, par, tipo)
    res.im_a = soglia_magnetica(linea)
    ok_mag = res.icc_min_a >= res.im_a
    k = tipo.k_cto
    s = linea.sezione_mm2
    res.t_amm_s = (k * s / res.icc_min_a) ** 2 if res.icc_min_a > 0 else 0.0
    ok_term = ok_mag and res.t_amm_s >= SOGLIA_T_CTO_S
    dett = (f"Icc min fondo linea {res.icc_min_a:.0f} A ≥ Im {res.im_a:.0f} A; "
            f"t amm. (KS/I)² = {res.t_amm_s:.2f} s (K={k:.0f})")
    if linea.i2t_a2s and linea.i2t_a2s > 0:
        k2s2 = (k * s) ** 2
        ok_i2t = linea.i2t_a2s <= k2s2
        ok_term = ok_term and ok_i2t
        dett += f"; I²t {linea.i2t_a2s:,.0f} ≤ K²S² {k2s2:,.0f} A²s".replace(",", ".")
    else:
        res.avvisi.append("I²t passante a Icc max da verificare su curve del costruttore")
    res.verifiche.append(Verifica("Cortocircuito", ok_term, dett))

    # 7) Contatti indiretti
    idn_a = max(linea.idn_ma, 0.0) / 1000.0
    ha_diff = linea.diff_tipo != "Nessuno" and idn_a > 0
    if par.sistema.upper() == "TT":
        ia = idn_a if ha_diff else res.im_a
        ok_ind = par.ra_ohm * ia <= par.ul_v
        res.verifiche.append(Verifica(
            "Contatti indiretti",
            ok_ind,
            f"TT: Ra·Ia = {par.ra_ohm:.1f}·{ia:.3f} = {par.ra_ohm * ia:.1f} V ≤ UL {par.ul_v:.0f} V",
        ))
    else:
        ia = idn_a if ha_diff else res.im_a
        ok_ind = res.zs_ohm * ia <= U0
        res.verifiche.append(Verifica(
            "Contatti indiretti",
            ok_ind,
            f"TN: Zs·Ia = {res.zs_ohm:.3f}·{ia:.1f} = {res.zs_ohm * ia:.0f} V ≤ U0 230 V",
        ))

    # 8) Conduttore di protezione
    spe_min = cavi.sezione_pe_minima(linea.sezione_mm2)
    res.verifiche.append(Verifica(
        "Sezione PE",
        linea.sezione_pe_mm2 + 1e-9 >= spe_min,
        f"S_PE {linea.sezione_pe_mm2:g} mm² ≥ {spe_min:g} mm² (tab. 54F)",
    ))

    # 9) Avvisi tecnici
    if linea.diff_tipo == "AC":
        res.avvisi.append("Differenziale tipo AC: verificare che i carichi non abbiano componenti continue/elettroniche (preferire tipo A/F)")
    if tipo.sigla == "H07V-K":
        res.avvisi.append("H07V-K non conforme CPR: ammesso solo per tratti preesistenti")
    if linea.ricarica_ve:
        ok_ve = ha_diff and linea.idn_ma <= 30 and linea.diff_tipo in ("A + RDC-DD 6 mA", "B")
        res.verifiche.append(Verifica(
            "Ricarica VE (722)",
            ok_ve,
            "Circuito dedicato con RCD Idn ≤ 30 mA tipo B, oppure tipo A con RDC-DD 6 mA c.c. "
            "(salvo dispositivo già integrato nella stazione: in tal caso indicare 'A + RDC-DD 6 mA')",
        ))
        if linea.ku < 1.0:
            res.avvisi.append("Circuito di ricarica VE: Ku < 1 ammesso solo con sistema di gestione del carico (722.311)")

    return res


def bilancio_potenze(linee: List[Linea], par: ParametriImpianto) -> dict:
    p_inst = sum(max(l.potenza_kw, 0.0) for l in linee)
    p_util = sum(max(l.potenza_kw, 0.0) * max(l.ku, 0.0) for l in linee)
    p_cont = p_util * max(par.kc_contemporaneita, 0.0)
    return {
        "p_installata_kw": p_inst,
        "p_utilizzata_kw": p_util,
        "p_contemporanea_kw": p_cont,
        "potenza_impegnata_kw": par.potenza_impegnata_kw,
        "esito": p_cont <= par.potenza_impegnata_kw * 1.1 + 1e-9,  # tolleranza contrattuale +10%
    }


def obbligo_progetto_professionista(destinazione: str, potenza_kw: float, superficie_m2: float,
                                    ambienti_speciali: bool, condominiale: bool = False,
                                    media_tensione: bool = False) -> tuple[bool, str]:
    """Obbligo di progetto redatto da professionista iscritto all'albo – D.M. 37/2008 art. 5 c. 2."""
    if media_tensione:
        return True, "Utenza alimentata a tensione > 1000 V (art. 5 c. 2 lett. c)"
    if ambienti_speciali:
        return True, "Presenza di ambienti soggetti a normativa CEI specifica: uso medico, pericolo di esplosione o maggior rischio in caso d'incendio (art. 5 c. 2 lett. d)"
    if destinazione == "Residenziale":
        if condominiale:
            return True, "Utenze condominiali (art. 5 c. 2 lett. a)"
        if potenza_kw > 6.0:
            return True, "Unità abitativa con potenza impegnata > 6 kW (art. 5 c. 2 lett. a)"
        if superficie_m2 > 400.0:
            return True, "Unità abitativa con superficie > 400 m² (art. 5 c. 2 lett. a)"
        return False, "Sotto le soglie dell'art. 5 c. 2 lett. a: progetto redigibile dal responsabile tecnico dell'impresa installatrice"
    if potenza_kw > 6.0:
        return True, "Attività produttive, commercio, terziario o altri usi con potenza impegnata > 6 kW (art. 5 c. 2 lett. c)"
    if superficie_m2 > 200.0:
        return True, "Attività produttive, commercio, terziario o altri usi con superficie > 200 m² (art. 5 c. 2 lett. c)"
    return False, "Sotto le soglie dell'art. 5 c. 2 lett. c: progetto redigibile dal responsabile tecnico dell'impresa installatrice"
