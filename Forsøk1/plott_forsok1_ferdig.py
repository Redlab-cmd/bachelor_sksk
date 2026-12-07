"""
Kart over referanseposisjonene i forsøk 1 og medianposisjonen systemet ga for hvert punkt,
med en strek fra medianposisjonen til referanseposisjonen. Én figur per oppsett
(2 m og 5 m mellom mikrofonene), eller begge i samme figur (EN_FIGUR).

	referanseposisjon : punktets oppmålte (x, y), fra hodet i Stewart-filen (fasit_x, fasit_y)
	medianposisjon    : medianen av x og medianen av y over alle gyldige blokker
	                    (samme som median_x og median_y i oversikt.xlsx fra Stewart_test4.py)

Systemets verdier leses rett fra Stewart-filene, ingenting regnes om. Hvilke opptak som er
med (støymålinger og avbrutte opptak er ikke med), hentes fra tabell_forsok1.py, så kartet
og tabellene alltid bygger på de samme opptakene.

Bruk: legg fila i samme mappe som tabell_forsok1.py og kjør
	python plott_forsok1.py
Figurene lagres i FIGUR_MAPPE.
"""

import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D

import tabell_forsok1 as tf

# INNSTILLINGER

FIGUR_MAPPE = "figurer forsøk 1"	# Figurene lagres her (regnet fra mappa skriptet ligger i)
FILTYPER = ["png"]			# F.eks. ["png", "pdf"] (pdf er skarp i Word/LaTeX)
DPI = 300

# True: 2 m og 5 m i samme figur, over hverandre. False: én figur per oppsett.
EN_FIGUR = False

# Figurstørrelse. Lag figuren like bred som tekstbredden i oppgaven, og sett den inn med
# width=\textwidth i LaTeX. Da blir teksten i figuren like stor som SKRIFT_PT på papiret.
# Høyden gjelder ett kart. Med EN_FIGUR = True blir figuren dobbelt så høy.
FIGUR_BREDDE_CM = 16.0
FIGUR_HOYDE_CM = 7.5
SKRIFT_PT = 8

# Aksegrenser [m]
X_GRENSER_M = (-13.5, 13.5)
Y_GRENSER_M = (-1.8, 9.5)

# Punkter der under denne andelen av blokkene ga en gyldig posisjon, får åpen markør
# for medianen, fordi medianen da bygger på få blokker. Andelen er gyldige posisjoner
# delt på alle blokkene i opptaket, som «Andel av blokkene» i blokktabellen.
# Oppgis i prosent. 0 = alle får fylt markør.
MIN_ANDEL_GYLDIGE = 30

# Skriv antall gyldige posisjoner under punktnavnet, f.eks. «P2 (n = 35)»
VIS_ANTALL = False

# Avvikene er bare noen desimeter, og streken blir da kort i et kart som er 27 m bredt.
# Med FORSTORR = 1 vises avviket i riktig målestokk. Settes den høyere, f.eks. 5, tegnes
# medianposisjonen og streken 5 ganger lenger fra referansen enn den egentlig er, i samme
# retning, og det står i forklaringen over figuren.
FORSTORR = 1

# Utseende
FARGE_REFERANSE = "#333333"
FARGE_MEDIAN = "#2a78d6"
FARGE_STREK = "#2a78d6"
FARGE_INGEN = "#d03b3b"		# punkter uten gyldige posisjoner
FARGE_MIK = "#555555"
TEKST = {
	"referanse": "Referanseposisjon",
	"median": "Medianposisjon",
	"faa": f"Medianposisjon, under {MIN_ANDEL_GYLDIGE:g} % gyldige posisjoner",
	"ingen": "Ingen gyldige posisjoner",
	"strek": "Avvik fra referanseposisjonen",
}

def medianposisjoner(liste):
	"""Punkt -> referanse (x, y), median (x, y) og antall gyldige posisjoner."""
	ut = []
	for punkt, fil, h, d in liste:
		g = d[d.status == "gyldig"]
		ref = (float(h["fasit_x"]), float(h["fasit_y"]))
		if len(g):
			med = (float(np.median(g.x_m)), float(np.median(g.y_m)))
		else:
			med = (np.nan, np.nan)
		ut.append(dict(punkt=punkt, ref=ref, med=med, n=len(g), andel=100 * len(g) / max(len(d), 1)))
	return ut

def tegn_kart(ax, serie, punkter, h):
	"""Tegner ett kart i ax. Returnerer forklaringene som er i bruk."""
	brukt = {"referanse", "strek"}

	# Mikrofonene: M1 i x = -m, M2 i origo, M3 i x = +n (m og n fra hodet i filene)
	m, n = float(h["m"]), float(h["n"])
	ax.scatter([-m, 0, n], [0, 0, 0], marker="s", s=12, color=FARGE_MIK, zorder=4)
	for navn, xm in zip(["M1", "M2", "M3"], [-m, 0, n]):
		ax.annotate(navn, (xm, 0), textcoords="offset points", xytext=(0, -10), ha="center",
			va="top", fontsize=SKRIFT_PT - 1.5, color=FARGE_MIK)

	for p in punkter:
		rx, ry = p["ref"]
		mx, my = p["med"]
		ingen = p["n"] == 0

		# Referanseposisjonen: åpen ring
		ax.scatter([rx], [ry], s=30, facecolors="none", linewidths=0.9, zorder=3,
			edgecolors=FARGE_INGEN if ingen else FARGE_REFERANSE)

		# Medianposisjonen og streken
		if not ingen:
			vx, vy = rx + FORSTORR * (mx - rx), ry + FORSTORR * (my - ry)
			ax.plot([vx, rx], [vy, ry], color=FARGE_STREK, lw=0.9, zorder=2, solid_capstyle="round")
			faa = p["andel"] < MIN_ANDEL_GYLDIGE
			ax.scatter([vx], [vy], s=10, marker="o", zorder=5, linewidths=0.7,
				facecolors="white" if faa else FARGE_MEDIAN, edgecolors=FARGE_MEDIAN)
			brukt.add("faa" if faa else "median")
		else:
			brukt.add("ingen")

		# Punktnavnet over referansen
		navn = p["punkt"] + (f" (n = {p['n']})" if VIS_ANTALL else "")
		ax.annotate(navn, (rx, ry), textcoords="offset points", xytext=(0, 6), ha="center",
			va="bottom", fontsize=SKRIFT_PT - 1, color=FARGE_INGEN if ingen else FARGE_REFERANSE)

	ax.set_xlim(*X_GRENSER_M)
	ax.set_ylim(*Y_GRENSER_M)
	ax.set_aspect("equal")
	ax.set_xlabel("x [m]")
	ax.set_ylabel("y [m]")
	return brukt

def forklaring(fig, brukt):
	"""Forklaring over figuren, så den ikke dekker data."""
	elementer = {
		"referanse": Line2D([], [], ls="none", marker="o", mfc="none", mec=FARGE_REFERANSE, ms=5),
		"median": Line2D([], [], ls="none", marker="o", mfc=FARGE_MEDIAN, mec=FARGE_MEDIAN, ms=3.5),
		"faa": Line2D([], [], ls="none", marker="o", mfc="white", mec=FARGE_MEDIAN, ms=3.5),
		"ingen": Line2D([], [], ls="none", marker="o", mfc="none", mec=FARGE_INGEN, ms=5),
		"strek": Line2D([], [], color=FARGE_STREK, lw=0.9),
	}
	rekkefolge = ["referanse", "median", "faa", "ingen", "strek"]
	tekst = dict(TEKST)
	if FORSTORR != 1:
		tekst["strek"] = f"Avvik fra referanseposisjonen, forstørret {FORSTORR:g} ganger"
	nokler = [k for k in rekkefolge if k in brukt]
	fig.legend([elementer[k] for k in nokler], [tekst[k] for k in nokler], loc="outside upper center",
		ncol=min(len(nokler), 3) if len(nokler) <= 3 else 2, fontsize=SKRIFT_PT, frameon=False, columnspacing=1.2, handletextpad=0.4)

def stil():
	plt.rcParams.update({"font.size": SKRIFT_PT, "axes.spines.top": False, "axes.spines.right": False,
		"axes.grid": True, "grid.color": "#e6e6e6", "grid.linewidth": 0.6})

def lagre(fig, navn):
	mappe = tf.sti(FIGUR_MAPPE)
	mappe.mkdir(parents=True, exist_ok=True)
	for filtype in FILTYPER:
		fig.savefig(mappe / f"{navn}.{filtype}", dpi=DPI)
	plt.close(fig)
	print(f"  lagret {mappe / navn}")

def skriv_ut(serie, punkter):
	print(f"\n{tf.OPPSETT[serie]['navn']}")
	print(f"  {'punkt':>6}{'n':>6}{'andel':>8}{'ref x':>8}{'ref y':>8}{'median x':>10}{'median y':>10}{'avvik [m]':>11}")
	for p in punkter:
		avvik = np.hypot(p["med"][0] - p["ref"][0], p["med"][1] - p["ref"][1])
		print(f"  {p['punkt']:>6}{p['n']:>6}{p['andel']:>7.1f}%{p['ref'][0]:>8.1f}{p['ref'][1]:>8.1f}"
			+ (f"{p['med'][0]:>10.2f}{p['med'][1]:>10.2f}{avvik:>11.2f}" if p["n"] else f"{'–':>10}{'–':>10}{'–':>11}"))

def main():
	med, _ = tf.finn_opptak()
	stil()
	data = []
	for serie, liste in med.items():
		if not liste:
			continue
		punkter = medianposisjoner(liste)
		skriv_ut(serie, punkter)
		data.append((serie, punkter, liste[0][2]))

	print()
	if EN_FIGUR:
		fig, akser = plt.subplots(len(data), 1, constrained_layout=True,
			figsize=(FIGUR_BREDDE_CM / 2.54, len(data) * FIGUR_HOYDE_CM / 2.54))
		akser = np.atleast_1d(akser)
		brukt = set()
		for ax, (serie, punkter, h) in zip(akser, data):
			brukt |= tegn_kart(ax, serie, punkter, h)
			ax.set_title(tf.OPPSETT[serie]["navn"], fontsize=SKRIFT_PT, loc="left")
		forklaring(fig, brukt)
		lagre(fig, "kart_forsok1")
	else:
		for serie, punkter, h in data:
			fig, ax = plt.subplots(constrained_layout=True,
				figsize=(FIGUR_BREDDE_CM / 2.54, FIGUR_HOYDE_CM / 2.54))
			forklaring(fig, tegn_kart(ax, serie, punkter, h))
			lagre(fig, f"kart_forsok1_{serie.split('_')[-1]}")

if __name__ == "__main__":
	main()
