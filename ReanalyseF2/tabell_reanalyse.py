"""
Lager en Excel-tabell med vinkelavvik og avstandsavvik per gjennomføring fra reanalysen
av forsøk 2 (resultatene fra reanalyse_forsok2.py). For hvert avvik vises median,
gjennomsnitt og standardavvik. Samme format som tabellene for forsøk 2 og 3.

Tallene regnes ut fra *_mot_gps.csv-filene, over alle gyldige posisjoner som har GPS-fasit:
	vinkelavvik    = vinkel fra systemet − vinkel fra GPS                [grader]
	avstandsavvik  = avstand fra M2 (systemet) − avstand fra M2 (GPS)    [m]
Standardavviket er utvalgsstandardavviket (ddof = 1), altså spredningen rundt gjennomsnittet.

Bruk: legg fila i samme mappe som reanalyse_forsok2.py og kjør
	python tabell_reanalyse.py
"""

import re
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

# INNSTILLINGER

RESULTAT_MAPPE = "reanalyse forsøk 2"				# Der reanalyse_forsok2.py lagret resultatene
UT_FIL = "reanalyse forsøk 2/tabell_avvik.xlsx"	# Tabellen lagres her
TITTEL = "Tabell X: Vinkelavvik og avstandsavvik per gjennomføring i reanalysen av forsøk 2"

# Dronen, står i overskriften for hver mikrofonavstand («2 m – DJI Mini 5 Pro»)
DRONE = "DJI Mini 5 Pro"

# Gjennomføringer som ikke skal med i tabellen (heller ikke i «Alle samlet»)
UTELAT = ["2.11"]

# Ta med en rad med alle gjennomføringene samlet for hver mikrofonavstand
VIS_ALLE_SAMLET = True

# False: avvikene brukes med fortegn. Median og gjennomsnitt viser da om systemet
#        jevnt over bommer til én side, og standardavviket hvor mye det sprer rundt det.
# True : tallverdien |avvik| brukes. Median og gjennomsnitt viser da hvor stor
#        feilen typisk er, uansett retning (som i den forrige tabellen).
TALLVERDI = True

ANTALL_DESIMALER = 1

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

def les_header(mot_gps_fil):
	"""Innstillingene i headeren til hoved-CSV-fila ved siden av (gjennomføring, m, n, notat)."""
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

def klokkeslett(fil):
	"""Klokkeslettet til opptaket fra filnavnet (seks sifre, f.eks. 124959 -> 12:49:59). None hvis det ikke finnes."""
	for t in reversed(re.findall(r"(?<!\d)(\d{6})(?!\d)", fil.name)):
		if int(t[:2]) < 24 and int(t[2:4]) < 60 and int(t[4:]) < 60:
			return f"{t[:2]}:{t[2:4]}:{t[4:]}"
	return None

def les_avvik(fil):
	"""Gyldige posisjoner med GPS-fasit fra én gjennomføring."""
	d = pd.read_csv(fil, comment="#")
	d = d[d.status == "gyldig"]
	return d.dropna(subset=["vinkelavvik_grader", "avstandsavvik_m"])

def statistikk(d):
	"""Antall, og median, gjennomsnitt og standardavvik for begge avvikene."""
	ut = {"n": len(d)}
	for navn, kol in [("v", "vinkelavvik_grader"), ("a", "avstandsavvik_m")]:
		x = d[kol].to_numpy(float)
		if TALLVERDI:
			x = np.abs(x)
		ut[f"{navn}_median"] = np.median(x) if len(x) else np.nan
		ut[f"{navn}_snitt"] = np.mean(x) if len(x) else np.nan
		ut[f"{navn}_std"] = np.std(x, ddof=1) if len(x) > 1 else np.nan
	return ut

def tall(x):
	"""Norsk desimalkomma og minustegn, – når det ikke finnes noen posisjoner."""
	if pd.isna(x):
		return "–"
	return f"{x:.{ANTALL_DESIMALER}f}".replace(".", ",").replace("-", "−")

KOLONNER = ["v_median", "v_snitt", "v_std", "a_median", "a_snitt", "a_std"]

def main():
	filer = sorted(sti(RESULTAT_MAPPE).rglob("*_mot_gps.csv"))
	if not filer:
		raise SystemExit(f"Fant ingen *_mot_gps.csv under {sti(RESULTAT_MAPPE)}. Kjør reanalyse_forsok2.py først.")

	# Samle per mikrofonavstand
	oppsett = {}
	for fil in filer:
		hdr = les_header(fil)
		if hdr.get("gjennomforing") in UTELAT:
			continue
		m = float(hdr.get("m", "nan"))
		mik = f"{m:.0f} m" if np.isfinite(m) else fil.parent.name
		oppsett.setdefault(mik, []).append(dict(gj=hdr.get("gjennomforing", fil.stem), notat=hdr.get("notat", ""), kl=klokkeslett(fil), d=les_avvik(fil)))

	F = lambda b=False, i=False: Font(name="Calibri", size=11, bold=b, italic=i)
	tynn, tykk = Side(style="thin"), Side(style="medium")
	midt = Alignment(horizontal="center", vertical="center", wrap_text=True)
	ant_kol = 8

	wb = Workbook()
	ws = wb.active
	ws.title = "Avvik"
	ws["A1"] = TITTEL
	ws["A1"].font = F(True)

	# To rader med overskrift: avvikstype øverst, median/gjennomsnitt/standardavvik under
	ws.append([])
	ws.append(["Gjennomføring", "Gyldige posisjoner", "Vinkelavvik", "", "", "Avstandsavvik", "", ""])
	ws.append(["", "", "Median [°]", "Gjennomsnitt [°]", "Standardavvik [°]", "Median [m]", "Gjennomsnitt [m]", "Standardavvik [m]"])
	ws.merge_cells("A3:A4")
	ws.merge_cells("B3:B4")
	ws.merge_cells("C3:E3")
	ws.merge_cells("F3:H3")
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

	noter = []
	r = 5
	for mik in sorted(oppsett, key=lambda s: float(s.split()[0]) if s.split()[0].replace(".", "").isdigit() else 0):
		liste = sorted(oppsett[mik], key=lambda g: [int(t) if t.isdigit() else t for t in g["gj"].split(".")])
		ws.cell(r, 1, f"{mik} – {DRONE}").font = F(True, True)
		r += 1
		print(f"\n{mik} – {DRONE}")
		print(f"  {'':>11}{'n':>6}" + "".join(f"{k:>11}" for k in KOLONNER))
		grupper = [(g["gj"], g) for g in liste]
		for gj, g in grupper:
			navn = gj
			if "rettet" in g["notat"]:
				# Gjennomføringer som ble rettet i reanalyse_forsok2.py (GJENNOMFORING_RETTING)
				merke = "¹²³⁴⁵"[len(noter)]
				gammel = g["notat"].split("fra")[-1].split("til")[0].strip()
				kl = f" (opptaket kl. {g['kl']})" if g["kl"] else ""
				noter.append(f"{merke} {mik} – {DRONE}: {gj} er lagret som {gammel} i filen{kl}.")
				navn += merke
			s = statistikk(g["d"])
			ws.append(rad(navn, s))
			r += 1
			print(f"  {gj:>11}{s['n']:>6}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER))
		if VIS_ALLE_SAMLET:
			s = statistikk(pd.concat([g["d"] for g in liste]))
			ws.append(rad("Alle samlet", s))
			for c in ws[r]:
				c.font = F(True)
				c.border = Border(top=tynn)
			r += 1
			print(f"  {'Alle samlet':>11}{s['n']:>6}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER))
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

	# Forklaring under tabellen
	forklaring = ("Vinkelavvik: vinkelen systemet ga minus vinkelen fra dronens GPS i samme øyeblikk. "
		"Avstandsavvik: avstanden fra M2 systemet ga minus avstanden fra M2 etter GPS. ")
	if TALLVERDI:
		forklaring += ("Median, gjennomsnitt og standardavvik er regnet av tallverdien til avvikene, "
			"over alle gyldige posisjoner.")
	else:
		forklaring += ("Median, gjennomsnitt og standardavvik er regnet av avvikene med fortegn, over alle gyldige "
			"posisjoner. Positivt avstandsavvik betyr at systemet ga for lang avstand.")
	for i, t in enumerate([forklaring] + noter):
		rr = siste + 2 + i
		ws.cell(rr, 1, t).font = F(i=True)
		ws.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")
		ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=ant_kol)
		ws.row_dimensions[rr].height = 64 if i == 0 else 16

	for i, w in enumerate([18, 11, 11, 14, 12, 11, 14, 12]):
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
