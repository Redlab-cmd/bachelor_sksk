"""
Hopp i tidsforskjellene, forsøk 3

Leser CSV-filene fra forsøk 3 (Stewart_test6.py) og teller hvor ofte
tidsforskjellen i hvert mikrofonpar hopper fra en blokk til den neste:
    dt12 = t1 - t2 (paret M1-M2)
    dt32 = t3 - t2 (paret M3-M2)

Et hopp i dt32 betyr at dt32 endrer seg mer enn HOPP_GRENSE_US fra forrige
blokk, mens dt12 endrer seg mindre enn STILLE_GRENSE_US (og motsatt for dt12).
Bare blokker der tidsforskjellene ble beregnet tas med (status gyldig eller
ugyldig). Et hopp ut og et hopp tilbake telles som to hopp.

Lager (i mappen UT_MAPPE):
    hopp_per_oppsett.tex          : tabell med én rad per oppsett (til teksten)
    hopp_per_gjennomforing.tex    : tabell med én rad per gjennomføring (til vedlegg)
    hopp_per_gjennomforing.csv    : samme tall som CSV
    endring_mellom_blokker.png    : fordeling av endring fra blokk til blokk
                                    (begrunnelse for grensen)
    tidsforskjell_<oppsett>_<gj>.png : dt12, dt32 og avstand over tid i hvert sitt
                                    panel, én figur per gjennomføring
Skriver også en følsomhetstest for grensene i terminalen.
"""

import csv
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np

# Innstillinger

ROT = Path("opptak")            # Mappen CSV-filene ligger i (søker i alle undermapper)
UT_MAPPE = Path("hopp_forsok3")  # Mappen tabeller og figurer lagres i

HOPP_GRENSE_US = 300.0    # Endring større enn dette fra forrige blokk = hopp [us]
STILLE_GRENSE_US = 150.0  # Det andre paret må endre seg mindre enn dette [us]

# Grenser som prøves i følsomhetstesten: (hoppgrense, stillegrense) [us]
FOLSOMHET = [(200.0, 100.0), (300.0, 150.0), (400.0, 200.0), (500.0, 250.0)]

# Gjennomføringene som er med i resultatene: (oppsett, gjennomføring, filnavn)
# Merk: for 2 m Mini er 2.2 og 2.3 begge lagret som "2.2" (2.3 er den fra 09:57:43),
# og for Phantom 4 er 1.3 lagret som "1.2" (den fra 12:21:16).
GJENNOMFORINGER = [
    ("2 m Mini", "1.1", "gjennomforing1.1_M2.014_N2.011_093252.csv"),
    ("2 m Mini", "1.2", "gjennomforing1.2_M2.014_N2.011_094133.csv"),
    ("2 m Mini", "1.3", "gjennomforing1.3_M2.014_N2.011_094551.csv"),
    ("2 m Mini", "1.4", "gjennomforing1.4_M2.014_N2.011_094859.csv"),
    ("2 m Mini", "2.1", "gjennomforing2.1_M2.014_N2.011_095206.csv"),
    ("2 m Mini", "2.2", "gjennomforing2.2_M2.014_N2.011_100813.csv"),
    ("2 m Mini", "2.3", "gjennomforing2.2_M2.014_N2.011_095743.csv"),
    ("3 m Mini", "1.1", "gjennomforing1.1_M3.006_N3.013_103551.csv"),
    ("3 m Mini", "1.2", "gjennomforing1.2_M3.006_N3.013_103803.csv"),
    ("3 m Mini", "1.3", "gjennomforing1.3_M3.006_N3.013_103956.csv"),
    ("3 m Mini", "1.4", "gjennomforing1.4_M3.006_N3.013_104159.csv"),
    ("3 m Mini", "2.1", "gjennomforing2.1_M3.006_N3.013_104406.csv"),
    ("3 m Mini", "2.2", "gjennomforing2.2_M3.006_N3.013_110107.csv"),
    ("3 m Mini", "2.3", "gjennomforing2.3_M3.006_N3.013_110249.csv"),
    ("2 m Phantom 4", "1.1", "gjennomforing1.1_M2.015_N2.011_121625.csv"),
    ("2 m Phantom 4", "1.2", "gjennomforing1.2_M2.015_N2.011_121832.csv"),
    ("2 m Phantom 4", "1.3", "gjennomforing1.2_M2.015_N2.011_122116.csv"),
    ("2 m Phantom 4", "1.4", "gjennomforing1.4_M2.015_N2.011_122334.csv"),
    ("2 m Phantom 4", "2.1", "gjennomforing2.1_M2.015_N2.011_123827.csv"),
    ("2 m Phantom 4", "2.2", "gjennomforing2.2_M2.015_N2.011_124031.csv"),
    ("2 m Phantom 4", "2.3", "gjennomforing2.3_M2.015_N2.011_124347.csv"),
]

# Fullt navn på oppsettet i tabellene
OPPSETT_NAVN = {
    "2 m Mini": r"\qty{2}{m}, DJI Mini 5 Pro",
    "3 m Mini": r"\qty{3}{m}, DJI Mini 5 Pro",
    "2 m Phantom 4": r"\qty{2}{m}, DJI Phantom 4",
}

# Farger i figurene
FARGE_Y = "#878787"       # grå (histogrammet)
FARGE_UGYLDIG = "#c2c2c2"  # lys grå: blokker uten gyldig posisjon
FARGEKART = "viridis"      # Punktene fargelegges etter avstanden Stewart ga

# Utseende på figurene
FIGUR_STORRELSE = (8, 11)  # Bredde, høyde [tommer]
MARKOR_STORRELSE = 18      # Størrelse på punktene (areal)
PNG_DPI = 200              # Oppløsning på PNG-filene
Y_MAKS_M = 60.0            # Avstandsaksen går fra 0 til dette [m]. Lengre avstander
                           # vises ikke i avstandspanelet, og får toppfargen i de andre
ZOOM_PERSENTIL = (2, 98)   # Tidsforskjell-panelene zoomes til disse persentilene,
                           # så noen få punkter langt unna ikke presser sammen resten
plt.rcParams.update({"font.size": 12, "axes.labelsize": 12, "figure.titlesize": 13})


# Del 1: Lese filene

def finn_fil(navn):
    """Finner CSV-fila med dette navnet et sted under ROT."""
    treff = list(ROT.rglob(f"*{navn}"))
    if len(treff) != 1:
        raise FileNotFoundError(f"Fant {len(treff)} filer som heter {navn} under {ROT}")
    return treff[0]


def les_blokker(fil):
    """
    Leser blokkene der tidsforskjellene ble beregnet (gyldig eller ugyldig).
    Returnerer tid [s], dt12 [us], dt32 [us] og avstand y [m] (nan for ugyldige).
    """
    with open(fil, encoding="utf-8") as f:
        linjer = [linje for linje in f if not linje.startswith("#")]
    rader = [r for r in csv.DictReader(linjer) if r["status"] in ("gyldig", "ugyldig")]
    t = np.array([float(r["tid_s"]) for r in rader])
    dt12 = np.array([float(r["dt12_us"]) for r in rader])
    dt32 = np.array([float(r["dt32_us"]) for r in rader])
    y = np.array([float(r["y_m"]) for r in rader])  # "nan" blir nan
    return t, dt12, dt32, y


# Del 2: Telle hopp

def tell_hopp(dt12, dt32, hopp_grense=HOPP_GRENSE_US, stille_grense=STILLE_GRENSE_US):
    """Antall hopp bare i dt12 og bare i dt32, fra blokk til blokk."""
    d12 = np.abs(np.diff(dt12))
    d32 = np.abs(np.diff(dt32))
    bare_dt12 = int(np.sum((d12 > hopp_grense) & (d32 < stille_grense)))
    bare_dt32 = int(np.sum((d32 > hopp_grense) & (d12 < stille_grense)))
    return bare_dt12, bare_dt32


# Del 3: Figurer

def panel(ax, t, verdi, y, zoom):
    """
    Tegner én verdi over tid. Blokker med gyldig posisjon fargelegges etter
    avstanden y, blokker uten posisjon er lys grå. Med zoom settes aksen til
    persentilene i ZOOM_PERSENTIL, og antallet punkter utenfor skrives i panelet.
    """
    gyldig = ~np.isnan(y)
    ax.scatter(t[~gyldig], verdi[~gyldig], s=MARKOR_STORRELSE, color=FARGE_UGYLDIG)
    sc = ax.scatter(t[gyldig], verdi[gyldig], s=MARKOR_STORRELSE, c=y[gyldig],
                    cmap=FARGEKART, vmin=0, vmax=Y_MAKS_M)
    if zoom:
        lav, hoy = np.nanpercentile(verdi, ZOOM_PERSENTIL)
        marg = 0.1 * (hoy - lav) + 50
        ax.set_ylim(lav - marg, hoy + marg)
        utenfor = int(np.sum((verdi < lav - marg) | (verdi > hoy + marg)))
        if utenfor:
            tekst = "punkt" if utenfor == 1 else "punkter"
            ax.text(0.99, 0.95, f"{utenfor} {tekst} utenfor aksen", transform=ax.transAxes,
                    ha="right", va="top", fontsize=9)
    ax.grid(True, alpha=0.3)
    return sc


def figur_gjennomforing(oppsett, gj, t, dt12, dt32, y, fil):
    """
    Fire panel over hverandre med felles tidsakse:
        dt12 (M1-M2), dt32 (M3-M2), summen dt12 + dt32 og avstanden y fra Stewart.
    Alle punktene har farge etter avstanden y, så man kan følge en blokk fra
    sporet i dt32 til avstanden den ga. Summen er det avstanden regnes ut fra:
    stor sum gir kort avstand, liten sum gir lang avstand.
    """
    fig, akser = plt.subplots(4, 1, figsize=FIGUR_STORRELSE, sharex=True,
                              layout="constrained")
    ax1, ax2, ax3, ax4 = akser

    panel(ax1, t, dt12, y, zoom=True)
    ax1.set_ylabel(r"$\Delta t_{12}$ (M1–M2)" + "\n" + r"[$\mu$s]")

    panel(ax2, t, dt32, y, zoom=True)
    ax2.set_ylabel(r"$\Delta t_{32}$ (M3–M2)" + "\n" + r"[$\mu$s]")

    panel(ax3, t, dt12 + dt32, y, zoom=True)
    ax3.set_ylabel(r"$\Delta t_{12} + \Delta t_{32}$" + "\n" + r"[$\mu$s]")

    sc = panel(ax4, t, np.where(y <= Y_MAKS_M, y, np.nan), y, zoom=False)
    ax4.set_ylim(0, Y_MAKS_M)
    ax4.set_ylabel("Avstand y [m]")
    ax4.set_xlabel("Tid [s]")
    over = int(np.sum(y > Y_MAKS_M))
    if over:
        ax4.text(0.99, 0.95, f"{over} posisjoner over {Y_MAKS_M:g} m vises ikke",
                 transform=ax4.transAxes, ha="right", va="top", fontsize=9)

    fig.colorbar(sc, ax=akser, label="Avstand y fra Stewart [m] (grå = ingen posisjon)",
                 extend="max", shrink=0.6)
    fig.suptitle(f"Gjennomføring {gj}, {oppsett}")
    fig.savefig(fil, dpi=PNG_DPI)
    plt.close(fig)


def figur_endring(alle_endringer, fil):
    """Fordelingen av endring i tidsforskjell fra blokk til blokk (begge par)."""
    fig, ax = plt.subplots(figsize=(8, 4))
    ax.hist(alle_endringer[alle_endringer < 3000], bins=np.arange(0, 3000, 50),
            color=FARGE_Y)
    ax.axvline(HOPP_GRENSE_US, color="black", ls="--", lw=1,
               label=f"Hoppgrense {HOPP_GRENSE_US:g} $\\mu$s")
    ax.set_yscale("log")
    ax.set_xlabel(r"Endring i tidsforskjell fra forrige blokk [$\mu$s]")
    ax.set_ylabel("Antall")
    ax.legend()
    ax.grid(True, alpha=0.3)
    fig.tight_layout()
    fig.savefig(fil, dpi=PNG_DPI)
    plt.close(fig)


# Del 4: Tabeller

def skriv_tabell_oppsett(sum_oppsett, fil):
    linjer = [
        r"\begin{tabular}{lrrr}",
        r"\hline",
        r"Oppsett & Blokker & Hopp bare i $\Delta t_{12}$ & Hopp bare i $\Delta t_{32}$ \\",
        r"\hline",
    ]
    for oppsett, (n, h12, h32) in sum_oppsett.items():
        linjer.append(f"{OPPSETT_NAVN[oppsett]} & {n} & {h12} & {h32} \\\\")
    linjer += [r"\hline", r"\end{tabular}"]
    fil.write_text("\n".join(linjer) + "\n", encoding="utf-8")


def skriv_tabell_gjennomforing(rader, fil):
    linjer = [
        r"\begin{tabular}{llrrr}",
        r"\hline",
        r"Oppsett & Gjennomføring & Blokker & Hopp bare i $\Delta t_{12}$ & Hopp bare i $\Delta t_{32}$ \\",
        r"\hline",
    ]
    for oppsett, gj, n, h12, h32 in rader:
        linjer.append(f"{OPPSETT_NAVN[oppsett]} & {gj} & {n} & {h12} & {h32} \\\\")
    linjer += [r"\hline", r"\end{tabular}"]
    fil.write_text("\n".join(linjer) + "\n", encoding="utf-8")


# Del 5: Kjør

def main():
    UT_MAPPE.mkdir(parents=True, exist_ok=True)

    data = []  # (oppsett, gj, t, dt12, dt32, y)
    for oppsett, gj, navn in GJENNOMFORINGER:
        t, dt12, dt32, y = les_blokker(finn_fil(navn))
        data.append((oppsett, gj, t, dt12, dt32, y))

    # Hopp per gjennomføring og per oppsett
    rader = []
    sum_oppsett = {}
    for oppsett, gj, t, dt12, dt32, y in data:
        h12, h32 = tell_hopp(dt12, dt32)
        rader.append((oppsett, gj, len(t), h12, h32))
        s = sum_oppsett.setdefault(oppsett, [0, 0, 0])
        s[0] += len(t)
        s[1] += h12
        s[2] += h32

    skriv_tabell_oppsett(sum_oppsett, UT_MAPPE / "hopp_per_oppsett.tex")
    skriv_tabell_gjennomforing(rader, UT_MAPPE / "hopp_per_gjennomforing.tex")
    with open(UT_MAPPE / "hopp_per_gjennomforing.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["oppsett", "gjennomforing", "blokker", "hopp_bare_dt12", "hopp_bare_dt32"])
        w.writerows(rader)

    print(f"Hopp per gjennomføring (grense {HOPP_GRENSE_US:g} us, stille {STILLE_GRENSE_US:g} us):")
    for oppsett, gj, n, h12, h32 in rader:
        print(f"  {oppsett:14s} {gj}  blokker {n:4d}  bare dt12 {h12:4d}  bare dt32 {h32:4d}")
    print("\nPer oppsett:")
    for oppsett, (n, h12, h32) in sum_oppsett.items():
        print(f"  {oppsett:14s} blokker {n:5d}  bare dt12 {h12:4d}  bare dt32 {h32:4d}")

    # Følsomhetstest: endrer konklusjonen seg med andre grenser?
    print("\nFølsomhetstest (sum over alle gjennomføringer):")
    for hopp, stille in FOLSOMHET:
        tot12 = tot32 = 0
        for oppsett, gj, t, dt12, dt32, y in data:
            h12, h32 = tell_hopp(dt12, dt32, hopp, stille)
            tot12 += h12
            tot32 += h32
        print(f"  hopp > {hopp:4g} us, stille < {stille:4g} us:  bare dt12 {tot12:4d}  bare dt32 {tot32:4d}")

    # Figurer
    alle_endringer = np.concatenate([np.abs(np.diff(d[k])) for d in data for k in (3, 4)])
    figur_endring(alle_endringer, UT_MAPPE / "endring_mellom_blokker.png")
    for oppsett, gj, t, dt12, dt32, y in data:
        filnavn = f"tidsforskjell_{oppsett.replace(' ', '_')}_{gj}.png"
        figur_gjennomforing(oppsett, gj, t, dt12, dt32, y, UT_MAPPE / filnavn)

    print(f"\nTabeller og figurer er lagret i {UT_MAPPE.resolve()}")


if __name__ == "__main__":
    main()
