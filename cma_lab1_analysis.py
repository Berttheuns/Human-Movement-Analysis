"""
CMA Lab 1 - 2D analyse van voet en enkel (sagittaal vlak).

Y = looprichting, Z = verticaal. We gebruiken dus enkel de Y- en Z-kolommen.
L1G1A02 = statische trial, L1G1A03-05 = looptrials.
"""

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy.signal import butter, filtfilt, find_peaks

ROOT = Path(__file__).resolve().parent
EXCEL = ROOT.parent / "L1G1A.xlsx"
OUT = ROOT / "lab1_output"
OUT.mkdir(exist_ok=True)

TRIALS = ["L1G1A03", "L1G1A04", "L1G1A05"]
FS = 100  # samplefrequentie in Hz (aangenomen)


# ---------------------------------------------------------------- inlezen
def lees_trial(sheet):
    """Leest de Y- en Z-coordinaten van de 4 markers en filtert ze (6 Hz)."""
    data = pd.read_excel(EXCEL, sheet_name=sheet, header=None).iloc[3:].astype(float)
    # kolommen in de Excel: Frame | KNE X Y Z | ANK X Y Z | HEE X Y Z | TOE X Y Z
    kolommen = {"KNE": 2, "ANK": 5, "HEE": 8, "TOE": 11}
    b, a = butter(4, 6 / (FS / 2))  # 4e orde low-pass filter, 6 Hz

    d = pd.DataFrame({"frame": data[0].values})
    for marker, y in kolommen.items():
        d[marker + "_Y"] = filtfilt(b, a, data[y].values)
        d[marker + "_Z"] = filtfilt(b, a, data[y + 1].values)
    d["tijd"] = (d["frame"] - d["frame"].iloc[0]) / FS
    return d


def hoek(d, van, naar):
    """Hoek (graden) van de lijn van marker 'van' naar marker 'naar' t.o.v. de vloer."""
    dy = d[naar + "_Y"] - d[van + "_Y"]
    dz = d[naar + "_Z"] - d[van + "_Z"]
    return np.degrees(np.arctan2(dz, dy))


# ---------------------------------------------------------------- statische trial
stand = lees_trial("L1G1A02")
VOET_OFFSET = hoek(stand, "HEE", "TOE").mean()  # voetlijn t.o.v. vloer in stand
TIBIA_STAND = hoek(stand, "ANK", "KNE").mean()  # tibialijn t.o.v. vloer in stand


# ---------------------------------------------------------------- analyse
def analyseer(sheet):
    d = lees_trial(sheet)

    # Oef 2: voet-vloerhoek (+ = tenen omhoog, - = hiel omhoog)
    d["voet_vloer"] = hoek(d, "HEE", "TOE") - VOET_OFFSET

    # Oef 3: enkelhoek. Zool loodrecht op tibia (90 graden) = 0 graden (neutraal).
    # Dorsiflexie maakt de hoek tibia-zool kleiner dan 90 -> positief teken.
    tibia_zool = hoek(d, "ANK", "KNE") - d["voet_vloer"]
    d["enkel"] = 90 - tibia_zool

    # Oef 1: initial contact = laagste punten van de hielmarker
    hiel = d["HEE_Z"].values
    ic_lijst, _ = find_peaks(-hiel, height=-(stand["HEE_Z"].mean() + 15))
    # enkel een echte landing: in de 20 frames ervoor zat de hiel >1 cm hoger
    # (zo vallen kleine dipjes tijdens de stance weg)
    ic_lijst = np.array([i for i in ic_lijst if hiel[max(0, i - 20):i].max(initial=0) > hiel[i] + 10])

    # Oef 1: final contact = grootste voorwaartse versnelling van de teenmarker
    # tussen 40 en 80 frames na IC (de voet "schiet" los van de grond)
    versnelling = np.gradient(np.gradient(d["TOE_Y"].values))
    stappen = []
    for ic in ic_lijst:
        if ic + 80 > len(d):
            continue  # opname stopt voor de voet loskomt
        fc = ic + 40 + np.argmax(versnelling[ic + 40: ic + 80])

        # Oef 4: rockers uit de voet-vloerhoek
        vv = d["voet_vloer"].values
        foot_flat = ic + np.argmax(vv[ic:fc] <= 2)    # voet ligt plat
        heel_off = foot_flat + np.argmax(vv[foot_flat:fc] <= -2)  # hiel komt los
        stappen.append(dict(IC=ic, FF=foot_flat, HO=heel_off, FC=fc))

    # stride = tijd tot de volgende IC
    for s in stappen:
        volgende = ic_lijst[ic_lijst > s["IC"]]
        s["volgende_IC"] = volgende[0] if len(volgende) else None

    d.to_csv(OUT / f"{sheet}_hoeken.csv", index=False)
    return d, stappen


resultaten = {sheet: analyseer(sheet) for sheet in TRIALS}


# ---------------------------------------------------------------- tabellen
rijen = []
for sheet, (d, stappen) in resultaten.items():
    for nr, s in enumerate(stappen, start=1):
        ic, ff, ho, fc = s["IC"], s["FF"], s["HO"], s["FC"]
        stance = (fc - ic) / FS
        stride = (s["volgende_IC"] - ic) / FS if s["volgende_IC"] else np.nan
        rijen.append({
            "trial": sheet, "stap": nr,
            "IC_s": d["tijd"][ic], "FC_s": d["tijd"][fc],
            "IC_frame": int(d["frame"][ic]), "FC_frame": int(d["frame"][fc]),
            "stance_s": stance, "stride_s": stride,
            "stance_pct": 100 * stance / stride,
            "stridelengte_m": (d["HEE_Y"][s["volgende_IC"]] - d["HEE_Y"][ic]) / 1000
            if s["volgende_IC"] else np.nan,
            "rocker1_pct": 100 * (ff - ic) / (fc - ic),
            "rocker2_pct": 100 * (ho - ff) / (fc - ic),
            "rocker3_pct": 100 * (fc - ho) / (fc - ic),
            "voetvloer_IC": d["voet_vloer"][ic],
            "voetvloer_FC": d["voet_vloer"][fc],
            "enkel_IC": d["enkel"][ic],
            "enkel_min_rocker1": d["enkel"][ic:ff + 10].min(),
            "enkel_max_DF": d["enkel"][ic:fc].max(),
            "enkel_max_PF": d["enkel"][ho:fc + 10].min(),
        })
tabel = pd.DataFrame(rijen)
tabel.to_csv(OUT / "resultaten_per_stap.csv", index=False)


# ---------------------------------------------------------------- figuren
ROCKER_KLEUR = ["#fde0c5", "#d4ecd0", "#e3d4ec"]


def figuur(kolom_of_markers, ylabel, bestand, rockers):
    fig, assen = plt.subplots(3, 1, figsize=(10, 9))
    for ax, (sheet, (d, stappen)) in zip(assen, resultaten.items()):
        t = d["tijd"]
        if rockers:  # gekleurde vlakken voor de 3 rockers
            for s in stappen:
                grenzen = [s["IC"], s["FF"], s["HO"], s["FC"]]
                for i in range(3):
                    ax.axvspan(t[grenzen[i]], t[grenzen[i + 1]], color=ROCKER_KLEUR[i], lw=0)
        for kolom, label in kolom_of_markers:
            ax.plot(t, d[kolom], lw=1.6, label=label)
        for s in stappen:
            ax.axvline(t[s["IC"]], color="black", ls="--", lw=1)
            ax.axvline(t[s["FC"]], color="green", ls=":", lw=1.3)
        ax.axhline(0, color="grey", lw=0.6) if rockers else None
        ax.set_title(f"Trial {sheet}", loc="left", fontsize=10)
        ax.set_ylabel(ylabel)
        ax.set_xlim(t.iloc[0], t.iloc[-1])
        ax.grid(alpha=0.25)

    # legende bovenaan
    extra = [plt.Line2D([], [], color="black", ls="--", label="IC"),
             plt.Line2D([], [], color="green", ls=":", label="FC")]
    if rockers:
        extra += [plt.Rectangle((0, 0), 1, 1, color=c, label=l) for c, l in
                  zip(ROCKER_KLEUR, ["1st rocker", "2nd rocker", "3rd rocker"])]
    lijnen = assen[0].get_legend_handles_labels()[0] if len(kolom_of_markers) > 1 else []
    fig.legend(handles=lijnen + extra, loc="upper center", ncols=6, frameon=False)
    assen[-1].set_xlabel("Time (s)")
    fig.tight_layout(rect=(0, 0, 1, 0.96))
    fig.savefig(OUT / bestand, dpi=200)
    plt.close(fig)


figuur([("HEE_Z", "heel marker (RHEE)"), ("TOE_Z", "toe marker (RTOE)")],
       "Height (mm)", "fig_oef1_contacten.png", rockers=False)
figuur([("voet_vloer", "foot-floor angle")], "Foot-floor angle (°)",
       "fig_oef2_voet_vloer.png", rockers=True)
figuur([("enkel", "ankle angle")], "Ankle angle (°)  DF + / PF −",
       "fig_oef3_enkel.png", rockers=True)

if __name__ == "__main__":
    print(f"Offset voetlijn in stand: {VOET_OFFSET:.1f} graden")
    print(f"Tibialijn in stand: {TIBIA_STAND:.1f} graden")
    print(tabel.round(2).to_string(index=False))
