"""
Plotter resultatene fra reanalyse_forsok2.py mot GPS-fasiten. Samme utseende som figurene
for forsøk 3 (plott_forsok3.py), med ett tillegg: posisjoner der ett par brukte en annen
topp enn sin høyeste (toppbytte), vises med egen farge og trekant.

Én figur per gjennomføring med tre deler:
	øverst til venstre : avstand fra M2 over tid (d, 3D)
	nederst til venstre: vinkel over tid (atan2(rho, x), samme vinkel som avviket regnes fra)
	til høyre          : posisjon sett ovenfra, x langs mikrofonlinja og y ut fra den
	                     (y er avstanden ut fra linja langs bakken: GPS-y og systemets korrigerte y,
	                     y_korr_m. Posisjoner uten korrigert y, rett ved linja, er ikke med her.)
GPS-fasiten tegnes som en svart linje, de gyldige posisjonene som punkter.
Posisjoner uten korrigert y (systemet sier at dronen er nærmere linja enn høyden) er røde
i avstands- og vinkelplottet og er ikke med på kartet.

GPS-linja er GPS-verdiene i *_mot_gps.csv, altså dronens posisjon på tidspunktet til hver
blokk (hvert 0,1 s), slik reanalyse_forsok2.py regnet dem ut. Ingenting regnes om.

Bruk: legg fila i samme mappe som reanalyse_forsok2.py og kjør
	python plott_reanalyse.py
Figurene lagres i FIGUR_MAPPE, i én undermappe per mikrofonavstand.
"""

import sys
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.collections import LineCollection

# INNSTILLINGER

RESULTAT_MAPPE = "reanalyse forsøk 2"		# Der reanalyse_forsok2.py lagret resultatene
FIGUR_MAPPE = "reanalyse forsøk 2/figurer"	# Figurene lagres her
FILTYPER = ["png"]				# F.eks. ["png", "pdf"] (pdf er skarp i Word/LaTeX)
DPI = 300

# Gjennomføringer som ikke skal plottes (som UTELAT i tabellskriptene for reanalysen)
UTELAT = ["2.11"]

# Undermappe for hver mikrofonavstand, f.eks. «2m Mini» som i forsøk 3
DRONE_KORT = "Mini"

# Figurstørrelse. Lag figuren like bred som tekstbredden i oppgaven, og sett den inn med
# width=\textwidth i LaTeX. Da blir teksten i figuren like stor som SKRIFT_PT på papiret.
FIGUR_BREDDE_CM = 16.0
FIGUR_HOYDE_CM = 9.5
SKRIFT_PT = 8

# Aksegrenser. Posisjoner utenfor aksene tegnes på kanten av plottet med åpen markør,
# så de synes uten at resten må skaleres ned. Antallet skrives også i terminalen.
# Aksene utvides automatisk hvis GPS-fasiten går lenger ut, så hele fasiten alltid synes.
AVSTAND_MAKS_M = 50.0
X_GRENSER_M = (-25.0, 25.0)
Y_MAKS_M = 50.0

# Tegn en tynn strek fra hver posisjon til der dronen var etter GPS i samme øyeblikk,
# så kartet viser hvor langt og i hvilken retning systemet bommet for hver posisjon.
VIS_BOM_STREKER = False

# Posisjoner der systemet sier at dronen er nærmere linja enn høyden som ble lagt inn,
# har ingen korrigert y og kan ikke plasseres på bakken. True: de tegnes på mikrofonlinja
# (y = 0) som trekanter, som er det nærmeste mulige punktet (uten bomstrek, så kartet
# ikke blir uleselig). False: de er ikke med i kartet.
# (De er alltid med i avstands- og vinkelplottet.)
VIS_PAA_LINJA = False

# Skille mellom posisjoner fra de høyeste toppene og posisjoner der ett par brukte
# sin nest høyeste eller tredje høyeste topp (kolonnen topp_rang). False = én farge.
# Toppbyttet vises med egen farge og trekant. De røde (ikke på kartet) beholder formen:
# rød trekant = annen topp i ett par, rød sirkel = høyeste topp i alle par.
SKILL_TOPPBYTTE = True

# Utseende
FARGE_GPS = "#333333"
FARGE_POSISJON = "#2a78d6"
FARGE_BYTTE = "#009e73"		# blågrønn, skiller seg fra både blått og rødt
FARGE_STREK = "#9db9dc"
FARGE_PAA_LINJA = "#8e5cc7"	# posisjoner vist på linja (lilla)
FARGE_IKKE_KART = "#d03b3b"	# i avstands- og vinkelplottet: posisjoner som ikke kan vises på kartet
TEKST = {
	"gps": "GPS",
	"posisjon": "Posisjon",
	"hoyeste": "Posisjon, høyeste topp i alle par",
	"bytte": "Posisjon, annen topp i ett par",
	"utenfor": "Utenfor aksen, vist på kanten",
	"strek": "Bom (fra posisjon til GPS i samme øyeblikk)",
	"paa_linja": "Nærmere linja enn høyden, vist på linja",
	"ikke_kart": "Nærmere linja enn høyden, ikke på kartet",
}

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

def les_header(mot_gps_fil):
	"""Innstillingene i headeren til hoved-CSV-fila ved siden av (gjennomføring, m, n osv.)."""
	hoved = mot_gps_fil.with_name(mot_gps_fil.name.replace("_mot_gps.csv", ".csv"))
	info = {}
	if hoved.exists():
		with open(hoved, encoding="utf-8") as f:
			for linje in f:
				if not linje.startswith("#"):
					break
				nokkel, _, verdi = linje[1:].partition("=")
				info[nokkel.strip()] = verdi.strip()
	return info

def gps_linje(d):
	"""GPS-fasiten på tidspunktet til hver blokk, med y langs bakken.
	gps_y_m er avstanden fra linja med høyden (rho), gps_z_m er høyden over mikrofonene."""
	return pd.DataFrame({
		"tid_s": d.tid_s,
		"x": d.gps_x_m,
		"y_hor": np.sqrt(np.clip(d.gps_y_m**2 - d.gps_z_m**2, 0, None)),
		"d": d.gps_d_m,
		"vinkel": d.gps_vinkel_grader,
	})

def klipp_xy(x, y, x_grenser, y_maks):
	"""Flytter punkter utenfor x/y-grensene inn til kanten langs linja fra M2 (origo)."""
	x, y = np.asarray(x, float), np.asarray(y, float)
	s = np.ones_like(x)
	with np.errstate(divide="ignore", invalid="ignore"):
		s = np.where(x > x_grenser[1], np.minimum(s, x_grenser[1] / x), s)
		s = np.where(x < x_grenser[0], np.minimum(s, x_grenser[0] / x), s)
		s = np.where(y > y_maks, np.minimum(s, y_maks / y), s)
	return x * s, y * s, s < 1

def grenser(g):
	"""Aksegrensene, utvidet slik at hele GPS-fasiten kommer med."""
	opp = lambda v: 5 * np.ceil(v / 5)
	d_maks = max(AVSTAND_MAKS_M, opp(1.08 * np.nanmax(g.d)))
	y_maks = max(Y_MAKS_M, opp(1.08 * np.nanmax(g.y_hor)))
	x_grenser = (min(X_GRENSER_M[0], -opp(-np.nanmin(g.x) + 2)), max(X_GRENSER_M[1], opp(np.nanmax(g.x) + 2)))
	return d_maks, x_grenser, y_maks

def plott(d, g, h, ut_fil):
	gyldig = d[d.status == "gyldig"]
	d_maks, x_grenser, y_maks = grenser(g)

	plt.rcParams.update({"font.size": SKRIFT_PT, "axes.spines.top": False, "axes.spines.right": False,
		"axes.grid": True, "grid.color": "#e6e6e6", "grid.linewidth": 0.6})
	fig = plt.figure(figsize=(FIGUR_BREDDE_CM / 2.54, FIGUR_HOYDE_CM / 2.54), constrained_layout=True)
	gs = fig.add_gridspec(2, 2, width_ratios=[1.45, 1])
	ax_d, ax_v, ax_xy = fig.add_subplot(gs[0, 0]), fig.add_subplot(gs[1, 0]), fig.add_subplot(gs[:, 1])

	# GPS-fasiten
	gps = dict(color=FARGE_GPS, lw=1.1, zorder=2)
	ax_d.plot(g.tid_s, g.d, label=TEKST["gps"], **gps)
	ax_v.plot(g.tid_s, g.vinkel, **gps)
	ax_xy.plot(g.x, g.y_hor, **gps)

	# Posisjoner. De uten korrigert y (nærmere linja enn høyden) kan ikke vises på kartet.
	# De er røde i avstands- og vinkelplottet. Summen av alle n er antallet i tabellen.
	uten_y = gyldig.y_korr_m.isna()
	if SKILL_TOPPBYTTE and "topp_rang" in gyldig:
		bytte = gyldig.topp_rang.astype(str) != "1-1-1"
		grupper = [(~uten_y & ~bytte, TEKST["hoyeste"], FARGE_POSISJON, "o", True),
			(~uten_y & bytte, TEKST["bytte"], FARGE_BYTTE, "^", True)]
	else:
		bytte = pd.Series(False, index=gyldig.index)
		grupper = [(~uten_y, TEKST["posisjon"], FARGE_POSISJON, "o", True)]
	grupper += [(uten_y & ~bytte, None, FARGE_IKKE_KART, "o", False),
		(uten_y & bytte, None, FARGE_IKKE_KART, "^", False)]

	utenfor = 0
	strek_fra, strek_til = [], []
	for maske, tekst, farge, merke, paa_kart in grupper:
		p = gyldig[maske]
		if len(p) == 0:
			continue
		kw = dict(color=farge, marker=merke, s=7, edgecolors="white", linewidths=0.25, zorder=3)
		aapen = dict(facecolors="none", edgecolors=farge, marker=merke, s=7, linewidths=0.6, zorder=3)
		ute_d = (p.d_m > d_maks).to_numpy()
		etikett = f"{tekst} (n = {len(p)})" if tekst else None
		ax_d.scatter(p.tid_s[~ute_d], p.d_m[~ute_d], label=etikett, **kw)
		ax_d.scatter(p.tid_s[ute_d], np.full(int(ute_d.sum()), d_maks), clip_on=False, **aapen)
		ax_v.scatter(p.tid_s, p.vinkel_grader, **kw)
		ute_xy = np.zeros(len(p), bool)
		if paa_kart:
			xk, yk, ute_xy = klipp_xy(p.x_m, p.y_korr_m, x_grenser, y_maks)
			ax_xy.scatter(xk[~ute_xy], yk[~ute_xy], **kw)
			ax_xy.scatter(xk[ute_xy], yk[ute_xy], clip_on=False, **aapen)
			strek_fra += list(zip(xk, yk))
			strek_til += list(zip(g.x[p.index], g.y_hor[p.index]))
		utenfor += int((ute_d | ute_xy).sum())
	if uten_y.any():
		ax_d.scatter([], [], color=FARGE_IKKE_KART, marker="o", s=7, edgecolors="white", linewidths=0.25,
			label=f"{TEKST['ikke_kart']} (n = {int(uten_y.sum())})")

	paa_linja = uten_y.to_numpy() & np.isfinite(gyldig.x_m.to_numpy(float))
	if VIS_PAA_LINJA and paa_linja.any():
		xl = np.clip(gyldig.x_m.to_numpy(float)[paa_linja], *x_grenser)
		ax_xy.scatter(xl, np.zeros_like(xl), color=FARGE_PAA_LINJA, marker="v", s=9,
			edgecolors="white", linewidths=0.25, zorder=5, clip_on=False)	# over mikrofonene
		ax_d.scatter([], [], color=FARGE_PAA_LINJA, marker="v", s=9, label=TEKST["paa_linja"])
	if VIS_BOM_STREKER:
		# GPS-posisjonen på tidspunktet til hver posisjon
		segmenter = [[a, b] for a, b in zip(strek_fra, strek_til) if np.isfinite([*a, *b]).all()]
		ax_xy.add_collection(LineCollection(segmenter, colors=FARGE_STREK, linewidths=0.4, zorder=1.5))
		ax_d.plot([], [], color=FARGE_STREK, lw=0.9, label=TEKST["strek"])
	if utenfor:
		ax_d.scatter([], [], label=TEKST["utenfor"], facecolors="none", edgecolors=FARGE_POSISJON,
			marker="o", s=7, linewidths=0.6)

	# Mikrofonene: M1 i x = -m, M2 i origo, M3 i x = +n (m og n fra headeren)
	m, n = float(h.get("m", "nan")), float(h.get("n", "nan"))
	ax_xy.scatter([-m, 0, n], [0, 0, 0], marker="s", s=9, color="#555555", zorder=4)
	tett = min(m, n) / (x_grenser[1] - x_grenser[0]) < 0.08	# navnene ville gått oppå hverandre
	for navn, xm in ([("M1 M2 M3", 0)] if tett else zip(["M1", "M2", "M3"], [-m, 0, n])):
		ax_xy.annotate(navn, (xm, 0), textcoords="offset points", xytext=(0, -11), ha="center",
			fontsize=SKRIFT_PT - 1.5, color="#555555")

	# Akser
	ax_d.set_ylim(0, d_maks)
	ax_d.set_ylabel("Avstand fra M2 [m]")
	ax_v.set_ylim(0, 180)
	ax_v.set_ylabel("Vinkel [grader]")
	ax_v.set_xlabel("Tid fra opptaksstart [s]")
	ax_xy.set_xlim(*x_grenser)
	ax_xy.set_ylim(-2, y_maks)
	ax_xy.set_aspect("equal")
	ax_xy.set_xlabel("x [m]")
	ax_xy.set_ylabel("y [m]")
	# Forklaring over figuren, så den ikke dekker data
	handles, labels = ax_d.get_legend_handles_labels()
	fig.legend(handles, labels, loc="outside upper center", ncol=min(len(labels), 2), fontsize=SKRIFT_PT,
		frameon=False, columnspacing=1.2, handletextpad=0.4)

	ut_fil.parent.mkdir(parents=True, exist_ok=True)
	for filtype in FILTYPER:
		fig.savefig(ut_fil.parent / f"{ut_fil.name}.{filtype}", dpi=DPI)	# ikke with_suffix: «1.4» er ikke en filtype
	plt.close(fig)
	return len(gyldig), utenfor, int(paa_linja.sum())

def main():
	rot = sti(RESULTAT_MAPPE)
	filer = sorted(rot.rglob("*_mot_gps.csv"))
	if not filer:
		sys.exit(f"Fant ingen *_mot_gps.csv i {rot}. Kjør reanalyse_forsok2.py først.")
	figurer = sti(FIGUR_MAPPE)
	print(f"Figurene lagres i {figurer}\n")
	sett = set()
	for fil in filer:
		h = les_header(fil)
		d = pd.read_csv(fil)
		if "y_korr_m" not in d:
			sys.exit(f"{fil.name} mangler kolonnen y_korr_m (korrigert y), så kartet kan ikke vise y langs bakken.")
		gj = h.get("gjennomforing", fil.stem)
		if gj in UTELAT:
			print(f"  {gj} er utelatt")
			continue
		m = float(h.get("m", "nan"))
		undermappe = f"{m:.0f}m {DRONE_KORT}" if np.isfinite(m) else fil.parent.name
		navn = gj
		if (undermappe, gj) in sett:	# samme gjennomføring tatt opp flere ganger
			navn = f"{gj} ({fil.name.replace('_mot_gps.csv', '')[-6:]})"
		sett.add((undermappe, gj))
		ut_fil = figurer / undermappe / f"gjennomforing{navn.replace(' ', '_')}"
		antall, utenfor, linja = plott(d, gps_linje(d), h, ut_fil)
		print(f"{undermappe} / {navn}: {antall} gyldige posisjoner"
			+ (f", {utenfor} utenfor aksene (vist på kanten)" if utenfor else "")
			+ (f", {linja} nærmere linja enn høyden ({'vist på linja' if VIS_PAA_LINJA else 'ikke i kartet'})"
				if linja else ""))

if __name__ == "__main__":
	main()
