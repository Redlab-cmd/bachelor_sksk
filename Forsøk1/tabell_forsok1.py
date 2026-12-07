"""
Lager en Excel-tabell med vinkelavvik og avstandsavvik per punkt i forsøk 1,
slik systemet regnet dem ut i felt (CSV-filene fra Pi-en). Samme oppbygning som
tabellene for forsøk 2 og 3: median, gjennomsnitt og standardavvik for hvert avvik.
Øverst kommer punktene med 2 m mellom mikrofonene, under kommer 5 m.

	vinkelavvik    = vinkelen systemet ga − vinkelen til punktet          [grader]
	avstandsavvik  = avstanden fra M2 systemet ga − avstanden til punktet [m]
Begge regnes for alle gyldige blokker. Referansen er punktets målte posisjon (x, y),
som står i hodet på hver Stewart-fil (fasit_x og fasit_y):
	vinkel   = atan2(y, x)
	avstand  = sqrt(x² + y²)
Det er de samme verdiene som Stewart-programmet brukte i kolonnene vinkelfeil_grader og
feil_d_m. Skriptet regner dem ut på nytt og sjekker at de stemmer med filen.

Punktet finnes fra posisjonen i filen (PUNKTER under). Støymålinger (notat som begynner
med «Støy») og avbrutte opptak (kortere enn MIN_VARIGHET_S) tas ikke med, og står i
fotnoten «Ikke med».

Bruk: legg fila i en mappe der Stewart-filene fra forsøk 1 ligger et sted under, og kjør
	python tabell_forsok1.py
	python tabell_til_latex.py tabell_avvik_forsok1.xlsx
"""

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

# INNSTILLINGER

FORSOK_MAPPE = "."			# Stewart-filene fra forsøk 1 ligger et sted under denne
UT_FIL = "tabell_avvik_forsok1.xlsx"	# Tabellen lagres her
TITTEL = "Tabell X: Vinkelavvik og avstandsavvik per punkt i forsøk 1"

# Seriene i forsøk 1 (som i «serie» i hodet på filene), i den rekkefølgen de skal stå
OPPSETT = {
	"Utetest1_2m": dict(navn="2 m mellom mikrofonene"),
	"Utetest1_5m": dict(navn="5 m mellom mikrofonene"),
}

# Punktene: navn -> (x, y) [m] fra M2. Tabellen følger denne rekkefølgen.
PUNKTER = {
	"P1": (-8, 2), "P2": (-4, 2), "P3": (0, 2), "P4": (4, 2), "P5": (8, 2),
	"P6": (-8, 4), "P7": (-4, 4), "P8": (0, 4), "P9": (4, 4), "P10": (8, 4),
	"P11": (-8, 8), "P12": (-4, 8), "P13": (0, 8), "P14": (4, 8), "P15": (8, 8),
	"K1": (-10, 4), "K2": (10, 4), "K3": (-12, 8), "K4": (12, 8),
}

# Opptak som er kortere enn dette regnes som avbrutt og tas ikke med
# (f.eks. P11 med 5 m, kl. 17:40:19, som ble stoppet etter 3 s og tatt opp på nytt)
MIN_VARIGHET_S = 10

# Andre opptak som ikke skal med: serie -> liste med klokkeslett fra filnavnet, f.eks. "174019"
UTELAT = {
	"Utetest1_2m": [],
	"Utetest1_5m": [],
}

# Ta med en rad med alle punktene samlet for hvert oppsett
VIS_ALLE_SAMLET = True

# True : absoluttverdien |avvik| brukes, altså hvor mye systemet bommer uansett retning
#        (som i forsøk 2 og 3).
# False: avvikene brukes med fortegn. Da viser gjennomsnittet om systemet bommer jevnt
#        til én side (f.eks. alltid for kort avstand), men avvik i hver sin retning kan
#        jevne hverandre ut.
TALLVERDI = True

ANTALL_DESIMALER = 1

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

# Lesing

def les_hode(fil):
	hode = {}
	with open(fil, encoding="utf-8") as f:
		for linje in f:
			if not linje.startswith("#"):
				break
			k, _, v = linje[1:].partition("=")
			hode[k.strip()] = v.strip()
	return hode

def klokke(fil):
	"""Klokkeslettet i filnavnet, f.eks. "163429" -> "16:34:29"."""
	k = Path(fil).stem.split("_")[-1]
	return f"{k[:2]}:{k[2:4]}:{k[4:]}"

def finn_punkt(h):
	"""Punktnavnet ut fra posisjonen i filhodet."""
	x, y = float(h["fasit_x"]), float(h["fasit_y"])
	for navn, (px, py) in PUNKTER.items():
		if abs(px - x) < 0.01 and abs(py - y) < 0.01:
			return navn
	return None

def finn_opptak():
	"""
	Går gjennom alle Stewart-filene og sorterer dem.
	Gir: med[serie] = liste med (punkt, fil, hode, data), sortert som i PUNKTER,
	     utelatt[serie] = liste med tekst om opptakene som ikke er med.
	"""
	med = {s: [] for s in OPPSETT}
	utelatt = {s: [] for s in OPPSETT}
	sett = set()
	for fil in sorted(sti(FORSOK_MAPPE).rglob("*.csv")):
		if fil.resolve() in sett:
			continue
		sett.add(fil.resolve())
		h = les_hode(fil)
		serie = h.get("serie")
		if serie not in OPPSETT:
			continue
		d = pd.read_csv(fil, comment="#")
		notat = h.get("notat", "")
		kl = klokke(fil)
		if notat.lower().startswith("støy"):
			utelatt[serie].append((h.get("start", ""), f"støymåling (kl. {kl})"))
			continue
		punkt = finn_punkt(h)
		if punkt is None:
			print(f"  ADVARSEL: {fil.name} har en posisjon som ikke er i PUNKTER, hoppes over")
			continue
		varighet = d.tid_s.max() if len(d) else 0
		if varighet < MIN_VARIGHET_S:
			utelatt[serie].append((h.get("start", ""), f"{punkt} avbrutt etter {varighet:.0f} s (kl. {kl})"))
			continue
		if Path(fil).stem.split("_")[-1] in UTELAT.get(serie, []):
			utelatt[serie].append((h.get("start", ""), f"{punkt} (kl. {kl})"))
			continue
		if not notat.startswith(punkt):
			print(f"  ADVARSEL: {fil.name}: posisjonen gir {punkt}, men notatet er «{notat}»")
		med[serie].append((punkt, fil, h, d))
	for serie in OPPSETT:
		rekkefolge = list(PUNKTER)
		med[serie].sort(key=lambda x: (rekkefolge.index(x[0]), x[2].get("start", "")))
		utelatt[serie] = [t for _, t in sorted(utelatt[serie])]
		# Flere fullstendige opptak av samme punkt: merk dem med klokkeslett
		antall = pd.Series([p for p, *_ in med[serie]]).value_counts() if med[serie] else {}
		med[serie] = [(p if antall[p] == 1 else f"{p} ({klokke(f)})", f, h, d) for p, f, h, d in med[serie]]
	return med, utelatt

def avvik(d, h):
	"""Vinkel- og avstandsavviket for de gyldige blokkene i ett opptak."""
	d = d[d.status == "gyldig"]
	x, y = float(h["fasit_x"]), float(h["fasit_y"])
	ref_vinkel = np.degrees(np.arctan2(y, x))
	ref_d = np.hypot(x, y)
	ut = pd.DataFrame({
		"vinkelavvik": d.vinkel_grader.to_numpy(float) - ref_vinkel,
		"avstandsavvik": d.d_m.to_numpy(float) - ref_d,
	})
	# Kontroll mot kolonnene Stewart-programmet skrev (avrundet til 2 og 3 desimaler i filen)
	if len(d):
		dv = np.nanmax(np.abs(ut.vinkelavvik.to_numpy() - d.vinkelfeil_grader.to_numpy(float)))
		dd = np.nanmax(np.abs(ut.avstandsavvik.to_numpy() - d.feil_d_m.to_numpy(float)))
		if dv > 0.02 or dd > 0.005:
			print(f"  ADVARSEL: avvikene stemmer ikke med filen (vinkel {dv:.3f}°, avstand {dd:.4f} m)")
	return ut

# Statistikk og tabell

KOLONNER = ["v_median", "v_snitt", "v_std", "a_median", "a_snitt", "a_std"]

def statistikk(u):
	ut = {"n": len(u)}
	for navn, kol in [("v", "vinkelavvik"), ("a", "avstandsavvik")]:
		x = u[kol].dropna().to_numpy(float)
		if TALLVERDI:
			x = np.abs(x)
		ut[f"{navn}_median"] = np.median(x) if len(x) else np.nan
		ut[f"{navn}_snitt"] = np.mean(x) if len(x) else np.nan
		ut[f"{navn}_std"] = np.std(x, ddof=1) if len(x) > 1 else np.nan
	return ut

def tall(x):
	if pd.isna(x):
		return "–"
	return f"{x:.{ANTALL_DESIMALER}f}".replace(".", ",").replace("-", "−")

def main():
	med, utelatt = finn_opptak()

	F = lambda b=False, i=False: Font(name="Calibri", size=11, bold=b, italic=i)
	tynn, tykk = Side(style="thin"), Side(style="medium")
	midt = Alignment(horizontal="center", vertical="center", wrap_text=True)
	wb = Workbook()
	ws = wb.active
	ws.title = "Avvik"
	ws["A1"] = TITTEL
	ws["A1"].font = F(True)
	ws.append([])
	ws.append(["Punkt", "Gyldige posisjoner", "Vinkelavvik", "", "", "Avstandsavvik", "", ""])
	ws.append(["", "", "Median [°]", "Gjennomsnitt [°]", "Standardavvik [°]", "Median [m]", "Gjennomsnitt [m]", "Standardavvik [m]"])
	for omr in ("A3:A4", "B3:B4", "C3:E3", "F3:H3"):
		ws.merge_cells(omr)
	for rad_nr in (3, 4):
		for c in ws[rad_nr]:
			c.font = F(True)
			c.alignment = Alignment(horizontal="left", vertical="center") if c.column == 1 else midt
	for c in ws[3]:
		c.border = Border(top=tykk, bottom=tynn if c.column >= 3 else None)
	for c in ws[4]:
		c.border = Border(bottom=tynn)
	ws.row_dimensions[3].height = 18
	ws.row_dimensions[4].height = 32

	def rad(navn, s):
		return [navn, s["n"]] + [tall(s[k]) for k in KOLONNER]

	r = 5
	for serie, liste in med.items():
		if not liste:
			continue
		navn_oppsett = OPPSETT[serie]["navn"]
		ws.cell(r, 1, navn_oppsett).font = F(True, True)
		r += 1
		print(f"\n{navn_oppsett}")
		print(f"  {'':>15}{'n':>5}" + "".join(f"{k:>11}" for k in KOLONNER))
		alle = []
		for punkt, fil, h, d in liste:
			u = avvik(d, h)
			alle.append(u)
			s = statistikk(u)
			ws.append(rad(punkt, s))
			r += 1
			print(f"  {punkt:>15}{s['n']:>5}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER))
		if VIS_ALLE_SAMLET:
			s = statistikk(pd.concat(alle))
			ws.append(rad("Alle samlet", s))
			for c in ws[r]:
				c.font = F(True)
				c.border = Border(top=tynn)
			r += 1
			print(f"  {'Alle samlet':>15}{s['n']:>5}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER))
		ws.append([])
		r += 1

	siste = r - 2
	for c in ws[siste]:
		c.border = Border(top=c.border.top, bottom=tykk)
	for row in ws.iter_rows(min_row=5, max_row=siste):
		for c in row:
			c.alignment = Alignment(horizontal="left" if c.column == 1 else "center")
			if not c.font.bold and not c.font.italic:
				c.font = F()

	forklaring = ("Vinkelavvik: vinkelen systemet ga minus vinkelen til punktet. "
		"Avstandsavvik: avstanden fra M2 systemet ga minus avstanden fra M2 til punktet. ")
	forklaring += ("Median, gjennomsnitt og standardavvik er regnet av absoluttverdien til avvikene, over alle gyldige posisjoner."
		if TALLVERDI else
		"Median, gjennomsnitt og standardavvik er regnet av avvikene med fortegn, over alle gyldige posisjoner.")
	noter = [forklaring]
	ikke_med = [f"{OPPSETT[s]['navn'].split(' ')[0]} {OPPSETT[s]['navn'].split(' ')[1]}: {', '.join(v)}"
		for s, v in utelatt.items() if v]
	if ikke_med:
		noter.append("Ikke med: " + "; ".join(ikke_med) + ".")
	for i, t in enumerate(noter):
		rr = siste + 2 + i
		ws.cell(rr, 1, t).font = F(i=True)
		ws.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")
		ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
		ws.row_dimensions[rr].height = 64 if i == 0 else 32

	for i, w in enumerate([20, 11, 11, 14, 12, 11, 14, 12]):
		ws.column_dimensions[chr(65 + i)].width = w
	ws.page_setup.orientation = "landscape"
	ws.sheet_properties.pageSetUpPr.fitToPage = True
	ws.page_setup.fitToWidth = 1
	ws.page_setup.fitToHeight = 0

	ut = sti(UT_FIL)
	ut.parent.mkdir(parents=True, exist_ok=True)
	wb.save(ut)
	print(f"\nTabellen er lagret i {ut}")

if __name__ == "__main__":
	main()
