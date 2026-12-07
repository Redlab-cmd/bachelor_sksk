"""
Plotter resultatene som ble lagret live i forsøk 3 mot GPS-referansen.

Én figur per gjennomføring med tre deler:
	øverst til venstre : avstand fra M2 over tid (d, 3D)
	nederst til venstre: vinkel over tid (atan2(rho, x), samme vinkel som avviket regnes fra)
	til høyre          : posisjon sett ovenfra, x langs mikrofonlinja og y ut fra den
	                     (y er avstanden ut fra linja langs bakken: GPS-y og systemets korrigerte y,
	                     y_korr_m. Posisjoner uten korrigert y, rett ved linja, er ikke med her.)
GPS-referansen tegnes som en svart linje, de gyldige posisjonene som punkter.

Systemets verdier leses rett fra Stewart-filene, ingenting regnes om. GPS-referansen,
og hvilke gjennomføringer som er med (UTELAT og RETT_NAVN), hentes fra tabell_forsok3.py,
så figurene og tabellen alltid bygger på det samme.

Bruk: legg fila i samme mappe som tabell_forsok3.py og kjør
	python plott_forsok3.py
Figurene lagres i FIGUR_MAPPE, i én undermappe per oppsett.
"""

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.collections import LineCollection

import tabell_forsok3 as tf

# INNSTILLINGER

FIGUR_MAPPE = "figurer forsøk 3"	# Figurene lagres her (regnet fra mappa skriptet ligger i)
FILTYPER = ["png"]			# F.eks. ["png", "pdf"] (pdf er skarp i Word/LaTeX)
DPI = 300

# Figurstørrelse. Lag figuren like bred som tekstbredden i oppgaven, og sett den inn med
# width=\textwidth i LaTeX. Da blir teksten i figuren like stor som SKRIFT_PT på papiret.
FIGUR_BREDDE_CM = 16.0
FIGUR_HOYDE_CM = 9.5
SKRIFT_PT = 8

# Aksegrenser. Posisjoner utenfor aksene tegnes på kanten av plottet med åpen markør,
# så de synes uten at resten må skaleres ned. Antallet skrives også i terminalen.
# Aksene utvides automatisk hvis GPS-referansen går lenger ut (f.eks. Phantom 1.5),
# så hele referansen alltid synes.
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

# Undermappe per oppsett
UNDERMAPPE = {
	"Forsok3.1_2m": "2m Mini",
	"Forsok3.1_3m": "3m Mini",
	"Forsok3.2_2m": "2m Phantom",
}

# Utseende
FARGE_GPS = "#333333"
FARGE_POSISJON = "#2a78d6"
FARGE_STREK = "#9db9dc"
FARGE_PAA_LINJA = "#8e5cc7"	# posisjoner vist på linja (lilla)
FARGE_IKKE_KART = "#d03b3b"	# i avstands- og vinkelplottet: posisjoner som ikke kan vises på kartet
TEKST = {
	"gps": "GPS",
	"posisjon": "Posisjon",
	"utenfor": "Utenfor aksen, vist på kanten",
	"strek": "Bom (fra posisjon til GPS i samme øyeblikk)",
	"paa_linja": "Nærmere linja enn høyden, vist på linja",
	"ikke_kart": "Nærmere linja enn høyden, ikke på kartet",
}

GPS_STEG_S = 0.1	# tidssteg for GPS-linja

def gps_linje(d, l, h):
	"""GPS-referansen gjennom hele opptaket, der dronen var da lyden ble sendt ut
	(samme beregning som sammenlign() i tabell_forsok3.py). Hull i loggen blir brudd i linja."""
	gps, dt = l["gps"], l["dt"]
	gt = gps.t.to_numpy()
	c = float(h["lydfart"])
	hh = float(h["hoyde_over_mik_m"])
	start = float(np.median(d.unix_tid_s - d.tid_s))	# unix-tid ved opptaksstart
	t_pi = np.arange(d.unix_tid_s.min(), d.unix_tid_s.max() + GPS_STEG_S / 2, GPS_STEG_S)
	t = t_pi + dt
	t_ut = t.copy()
	for _ in range(2):
		gx, gy = np.interp(t_ut, gt, gps.x), np.interp(t_ut, gt, gps.y)
		t_ut = t - np.sqrt(gx**2 + gy**2 + hh**2) / c
	i = np.clip(np.searchsorted(gt, t_ut), 1, len(gt) - 1)
	dekket = (t_ut >= gt[0]) & (t_ut <= gt[-1]) & (gt[i] - gt[i - 1] < 1.0)

	x = np.interp(t_ut, gt, gps.x)
	y = np.interp(t_ut, gt, gps.y)
	z = np.interp(t_ut, gt, gps.hoyde_m) - tf.MIK_HOYDE_M
	rho = np.hypot(y, z)
	ut = pd.DataFrame({
		"tid_s": t_pi - start,
		"x": x,
		"rho": rho,
		"y_hor": np.abs(y),
		"d": np.sqrt(x**2 + rho**2),
		"vinkel": np.degrees(np.arctan2(rho, x)),
	})
	ut.loc[~dekket, ["x", "rho", "d", "vinkel", "y_hor"]] = np.nan
	return ut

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
	"""Aksegrensene, utvidet slik at hele GPS-referansen kommer med."""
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

	# GPS-referansen
	gps = dict(color=FARGE_GPS, lw=1.1, zorder=2)
	ax_d.plot(g.tid_s, g.d, label=TEKST["gps"], **gps)
	ax_v.plot(g.tid_s, g.vinkel, **gps)
	ax_xy.plot(g.x, g.y_hor, **gps)

	# Posisjoner
	kw = dict(color=FARGE_POSISJON, marker="o", s=7, edgecolors="white", linewidths=0.25, zorder=3)
	aapen = dict(facecolors="none", edgecolors=FARGE_POSISJON, marker="o", s=7, linewidths=0.6, zorder=3)
	# I avstands- og vinkelplottet får posisjonene uten korrigert y (nærmere linja enn
	# høyden, kan ikke vises på kartet) egen farge. Summen av de to n er antallet i tabellen.
	uten_y = gyldig.y_korr_m.isna().to_numpy()
	ute_d = (gyldig.d_m > d_maks).to_numpy()
	for maske, farge, tekst in [(~uten_y, FARGE_POSISJON, TEKST["posisjon"]),
			(uten_y, FARGE_IKKE_KART, TEKST["ikke_kart"])]:
		if not maske.any():
			continue
		kw_f = dict(kw, color=farge)
		aapen_f = dict(aapen, edgecolors=farge)
		inne, ute = maske & ~ute_d, maske & ute_d
		ax_d.scatter(gyldig.tid_s[inne], gyldig.d_m[inne], label=f"{tekst} (n = {int(maske.sum())})", **kw_f)
		ax_d.scatter(gyldig.tid_s[ute], np.full(int(ute.sum()), d_maks), clip_on=False, **aapen_f)
		ax_v.scatter(gyldig.tid_s[maske], gyldig.vinkel_grader[maske], **kw_f)
	xk, yk, ute_xy = klipp_xy(gyldig.x_m, gyldig.y_korr_m, x_grenser, y_maks)
	ax_xy.scatter(xk[~ute_xy], yk[~ute_xy], **kw)
	ax_xy.scatter(xk[ute_xy], yk[ute_xy], clip_on=False, **aapen)
	paa_linja = gyldig.y_korr_m.isna().to_numpy() & np.isfinite(gyldig.x_m.to_numpy(float))
	if VIS_PAA_LINJA and paa_linja.any():
		xl = np.clip(gyldig.x_m.to_numpy(float)[paa_linja], *x_grenser)
		ax_xy.scatter(xl, np.zeros_like(xl), color=FARGE_PAA_LINJA, marker="v", s=9,
			edgecolors="white", linewidths=0.25, zorder=5, clip_on=False)	# over mikrofonene
		ax_d.scatter([], [], color=FARGE_PAA_LINJA, marker="v", s=9, label=TEKST["paa_linja"])
	if VIS_BOM_STREKER:
		# GPS-posisjonen på tidspunktet til hver posisjon (GPS-linja er regnet hvert 0,1 s)
		gx = np.interp(gyldig.tid_s, g.tid_s, g.x)
		gy = np.interp(gyldig.tid_s, g.tid_s, g.y_hor)
		segmenter = [[(a, b), (c, e)] for a, b, c, e in zip(xk, yk, gx, gy)
			if np.isfinite([a, b, c, e]).all()]
		ax_xy.add_collection(LineCollection(segmenter, colors=FARGE_STREK, linewidths=0.4, zorder=1.5))
		ax_d.plot([], [], color=FARGE_STREK, lw=0.9, label=TEKST["strek"])
	utenfor = int((ute_d | ute_xy).sum())
	if utenfor:
		ax_d.scatter([], [], label=TEKST["utenfor"], **aapen)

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
	figurer = tf.sti(FIGUR_MAPPE)
	print(f"Figurene lagres i {figurer}\n")
	for serie, o in tf.OPPSETT.items():
		print(o["navn"])
		logger = tf.les_gps(o)
		sett = set()
		for fil, h in tf.finn_opptak(serie):
			d = pd.read_csv(fil, comment="#")
			d = d[~d.status.astype(str).str.startswith("markor")]
			if len(d) == 0:
				print(f"  hopper over {fil.name} (tomt opptak)")
				continue
			gj = h["gjennomforing"]
			klokke = fil.stem.split("_")[-1]
			if klokke in tf.RETT_NAVN.get(serie, {}):
				gj = h["gjennomforing"] = tf.RETT_NAVN[serie][klokke]
			if gj in sett:	# samme gjennomføring tatt opp flere ganger
				gj = f"{gj} ({klokke})"
			sett.add(h["gjennomforing"])
			if gj in tf.UTELAT.get(serie, []):
				print(f"  {gj} er utelatt")
				continue
			a = d.unix_tid_s.min() - tf.BLOKK_LENGDE / 2
			b = d.unix_tid_s.max() + tf.BLOKK_LENGDE / 2
			l, dekning = tf.finn_flylogg(a, b, logger)
			if l is None or dekning < 0.9:
				print(f"  {gj} HOPPES OVER, ikke dekket av noen flylogg ({100 * dekning:.0f} %)")
				continue
			ut_fil = figurer / UNDERMAPPE.get(serie, serie) / f"gjennomforing{gj.replace(' ', '_')}"
			antall, utenfor, linja = plott(d, gps_linje(d, l, h), h, ut_fil)
			print(f"  {gj}: {antall} gyldige posisjoner"
				+ (f", {utenfor} utenfor aksene (vist på kanten)" if utenfor else "")
				+ (f", {linja} nærmere linja enn høyden ({'vist på linja' if VIS_PAA_LINJA else 'ikke i kartet'})"
					if linja else ""))
		print()

if __name__ == "__main__":
	main()
