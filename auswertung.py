#!/usr/bin/env python3
"""Referenzauswertung Kalorimetrie (Maturarbeit R. Sinemus).

Aufruf: python3 auswertung.py <ordner_mit_den_4_xlsx>
Liest je Stoff 3 Runs (Zeit/Temperatur) + Start-/Endgewicht des Brenners
und rechnet Q, q, Mittelwert, Standardabweichung, Verhaeltnis zu Ethanol, eta.
"""
import sys, glob, math, statistics as st
import openpyxl

# ---------------------------------------------------------------- Eingaben
C_W, C_D = 4.182, 0.896        # J/(g K)  Wasser, Aluminium  (Quelle [23])
RHO_W = 0.998                  # g/mL
M_D = 10.13                    # g, leere Dose
V_W = {"Ethanol": [50, 100, 100]}          # mL, sonst 3 x 100
V_DEFAULT = [100, 100, 100]
T0_BIS = 2.0                   # s: Mittel ueber t <= 2 s  (5 Werte)
TEND_AB = 170.0                # s: Mittel ueber t >= 170 s (21 Werte)
H_ETHANOL = 26.9               # kJ/g Heizwert Ethanol [11]
H_ETHANOL_BRENNWERT = 1367.6 / 46.069   # kJ/g (NIST, ca. 29.7), nur Variante
LIT_PAPER = {"Butylbutyrat": 35.7, "Ethyllaevulinat": 24.45, "Dibutylsuccinat": 30.0}  # kJ/g, HHV/LHV unklar
ATOM = {"C": 12.011, "H": 1.008, "O": 15.999}
FORMEL = {"Ethanol": (2, 6, 1), "Butylbutyrat": (8, 16, 2),
          "Ethyllaevulinat": (7, 12, 3), "Dibutylsuccinat": (12, 22, 4)}
DATEI = {"Ethanol": "*ethanol_kalibrierung.xlsx", "Butylbutyrat": "*butylbutyrat.xlsx",
         "Ethyllaevulinat": "*l_vulins_ureethylester.xlsx", "Dibutylsuccinat": "*dibutylsuccinat.xlsx"}
U_WAAGE = 0.01                 # g (Ablesegenauigkeit je Waegung)


def mean(x):
    return sum(x) / len(x)


def lade(pfad):
    ws = openpyxl.load_workbook(pfad, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows) if r[0] and str(r[0]).startswith("Run 1"))
    daten = [r for r in rows[hi + 1:] if isinstance(r[0], (int, float))]
    runs = [([r[2 * k] for r in daten], [r[2 * k + 1] for r in daten]) for k in range(3)]
    waegung = []
    for r in rows[hi + 1:hi + 6]:
        for j, c in enumerate(r):
            if j >= 6 and isinstance(c, str) and c.startswith("Run"):
                waegung.append((r[j + 1], r[j + 2]))      # Start, Ende
    return runs, waegung


def auswerten(stoff, runs, waegung):
    erg = []
    for i, ((t, T), (m0, m1)) in enumerate(zip(runs, waegung)):
        v = V_W.get(stoff, V_DEFAULT)[i]
        m_w = v * RHO_W                                   # g
        C = m_w * C_W + M_D * C_D                         # J/K
        T0 = mean([x for tt, x in zip(t, T) if tt <= T0_BIS])
        Te = mean([x for tt, x in zip(t, T) if tt >= TEND_AB])
        dT = Te - T0
        Q = C * dT / 1000                                 # kJ
        dm = round(m0 - m1, 2)                            # g
        erg.append(dict(run=i + 1, V=v, m_w=m_w, C=C, T0=T0, Te=Te, dT=dT, Q=Q, dm=dm, q=Q / dm))
    return erg


def sensitivitaet(runs, waegung, stoff):
    """q mit anderer Wahl von T_end: letzter Wert bzw. Maximum des mit Median (11 Werte) geglaetteten Verlaufs."""
    out = []
    for i, ((t, T), (m0, m1)) in enumerate(zip(runs, waegung)):
        v = V_W.get(stoff, V_DEFAULT)[i]
        C = v * RHO_W * C_W + M_D * C_D
        T0 = mean([x for tt, x in zip(t, T) if tt <= T0_BIS])
        Te = mean([x for tt, x in zip(t, T) if tt >= TEND_AB])
        glatt = [st.median(T[max(0, j - 5):j + 6]) for j in range(len(T))]
        dm = round(m0 - m1, 2)
        q = lambda Tx: C * (Tx - T0) / 1000 / dm
        out.append((abs(q(T[-1]) - q(Te)), abs(q(max(glatt)) - q(Te))))
    return out


def stoffdaten(stoff):
    c, h, o = FORMEL[stoff]
    M = c * ATOM["C"] + h * ATOM["H"] + o * ATOM["O"]
    return M, o * ATOM["O"] / M * 100


if __name__ == "__main__":
    ordner = sys.argv[1]
    alle, qs = {}, {}
    for stoff, muster in DATEI.items():
        pfad = glob.glob(f"{ordner}/{muster}")[0]
        runs, waegung = lade(pfad)
        alle[stoff] = auswerten(stoff, runs, waegung)
        qs[stoff] = [e["q"] for e in alle[stoff]]
        print(f"\n== {stoff}")
        for e in alle[stoff]:
            print(f"Run{e['run']}: V={e['V']} mL m_W={e['m_w']:.1f} g C={e['C']:.2f} J/K "
                  f"T0={e['T0']:.3f} Tend={e['Te']:.3f} dT={e['dT']:.2f} K "
                  f"Q={e['Q']:.3f} kJ dm={e['dm']:.2f} g q={e['q']:.3f} kJ/g")
        s = sensitivitaet(runs, waegung, stoff)
        print("max |dq| letzter Wert:", round(max(a for a, b in s), 2), "| geglaettetes Max.:", round(max(b for a, b in s), 2))

    print("\n== Statistik (n = 3, Stichproben-SD mit n-1)")
    q_eth = mean(qs["Ethanol"])
    for stoff, q in qs.items():
        m, s = mean(q), st.stdev(q)
        print(f"{stoff:16s} mean={m:.3f} sd={s:.3f} sd_rel={s / m * 100:.1f}% min={min(q):.2f} max={max(q):.2f} "
              f"rel_Ethanol={m / q_eth:.3f}")
    q3 = qs["Dibutylsuccinat"]
    print(f"Dibutylsuccinat ohne Run 3: mean={mean(q3[:2]):.3f} rel_Ethanol={mean(q3[:2]) / q_eth:.3f}")
    print(f"eta (Heizwert {H_ETHANOL}) = {q_eth / H_ETHANOL:.3f} ; eta (Brennwert {H_ETHANOL_BRENNWERT:.2f}) = {q_eth / H_ETHANOL_BRENNWERT:.3f}")

    print("\n== Stoffdaten")
    for stoff in FORMEL:
        M, w = stoffdaten(stoff)
        print(f"{stoff:16s} M={M:.3f} g/mol  w_O={w:.2f} %")

    print("\n== Literaturvergleich (Paper-Werte, Definition unklar)")
    for stoff, H in LIT_PAPER.items():
        m = mean(qs[stoff])
        print(f"{stoff:16s} q/q_Eth={m / q_eth:.2f}  H/H_Eth(LHV)={H / H_ETHANOL:.2f}  H/H_Eth(HHV)={H / H_ETHANOL_BRENNWERT:.2f}  "
              f"eta(q/H)={m / H:.2f}")
    print("\n== Messunsicherheit")
    print("u(dm) =", round(math.sqrt(2) * U_WAAGE, 3), "g")
    for stoff in alle:
        print(stoff, "u(dm)/dm in %:", [round(math.sqrt(2) * U_WAAGE / e["dm"] * 100, 1) for e in alle[stoff]])
    dts = [e["dT"] for stoff in alle for e in alle[stoff]]
    print(f"dT-Bereich {min(dts):.1f}..{max(dts):.1f} K; Sensorstufe 0.4 K -> {0.4 / max(dts) * 100:.1f}..{0.4 / min(dts) * 100:.1f} %")
    t0s = [e["T0"] for stoff in alle for e in alle[stoff]]
    print(f"T0 aller 12 Runs: {min(t0s):.2f}..{max(t0s):.2f} degC")
