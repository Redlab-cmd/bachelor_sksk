"""
Lager en Excel-tabell over hva som skjedde med blokkene i reanalysen av forsøk 2
(resultatene fra reanalyse_forsok2.py): antall blokker, ikke detektert, forkastet av
lukkekontrollen, andre og gyldige, per gjennomføring og samlet for hver mikrofonavstand.
Samme format som blokktabellene for forsøk 2 og 3.

Bruk: legg fila i samme mappe som reanalyse_forsok2.py og kjør
	python tabell_blokker_reanalyse.py
"""

import re
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

# INNSTILLINGER

RESULTAT_MAPPE = "reanalyse forsøk 2"					# Der reanalyse_forsok2.py lagret resultatene
UT_FIL = "reanalyse forsøk 2/tabell_blokker.xlsx"		# Tabellen lagres her
TITTEL = "Tabell X: Hva som skjedde med blokkene i reanalysen av forsøk 2"

# Dronen, står i overskriften for hver mikrofonavstand («2 m – DJI Mini 5 Pro»)
DRONE = "DJI Mini 5 Pro"

# Fotnote ² ved «Forkastet av lukkekontrollen». Skriv toleransen du brukte i reanalysen.
LUKKEKONTROLL_TEKST = "Lukkekontrollen var slått på, med toleranse 100 µs med både 2 m og 3 m."

# Gjennomføringer som ikke skal med i tabellen (heller ikke i totalen)
UTELAT = ["2.11"]

# Vis en rad med andelen av blokkene under totalen
VIS_ANDEL = True
DESIMALER_ANDEL = 1		# antall desimaler i andelen

# Ta med en kolonne for hvor mange av de gyldige som kom fra at ett par
# brukte en annen av sine høyeste topper (kolonnen topp_rang ulik 1-1-1)
VIS_TOPPBYTTE = True

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

def les_header(csv_fil):
	"""Innstillingene i headeren til CSV-fila (gjennomføring, m, n, notat)."""
	info = {}
	with open(csv_fil, encoding="utf-8") as f:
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

def tell(csv_fil):
	"""Antall blokker per utfall i én gjennomføring."""
	d = pd.read_csv(csv_fil, comment="#")
	d = d[~d.status.astype(str).str.startswith("markor")]
	s = d.status.value_counts()
	gyldig = d[d.status == "gyldig"]
	bytte = int((gyldig.topp_rang.astype(str) != "1-1-1").sum()) if "topp_rang" in d else 0
	return dict(
		blokker=len(d),
		ikke_detektert=int(s.get("ikke_detektert", 0)),
		lukkekontroll=int(s.get("inkonsistent", 0)),
		andre=int(s.get("falsk_topp", 0) + s.get("ugyldig", 0)),
		gyldige=int(s.get("gyldig", 0)),
		bytte=bytte,
	)

def main():
	# Hoved-CSV-ene (ikke _mot_gps.csv)
	filer = sorted(f for f in sti(RESULTAT_MAPPE).rglob("*.csv")
		if not f.name.endswith("_mot_gps.csv") and not f.name.startswith("oppsummering"))
	filer = [f for f in filer if les_header(f).get("gjennomforing")]
	if not filer:
		raise SystemExit(f"Fant ingen resultatfiler under {sti(RESULTAT_MAPPE)}. Kjør reanalyse_forsok2.py først.")

	oppsett = {}
	for fil in filer:
		hdr = les_header(fil)
		if hdr["gjennomforing"] in UTELAT:
			continue
		mik = f"{float(hdr['m']):.0f} m" if "m" in hdr else fil.parent.name
		oppsett.setdefault(mik, []).append(dict(gj=hdr["gjennomforing"], notat=hdr.get("notat", ""), kl=klokkeslett(fil), t=tell(fil)))

	nokler = ["blokker", "ikke_detektert", "lukkekontroll", "andre", "gyldige"] + (["bytte"] if VIS_TOPPBYTTE else [])
	hode = ["Gjennomføring", "Blokker", "Ikke detektert", "Forkastet av lukkekontrollen²", "Andre¹", "Gyldige"]
	if VIS_TOPPBYTTE:
		hode += ["Gyldige med annen topp i ett par³"]
	ant_kol = len(hode)

	F = lambda b=False, i=False: Font(name="Calibri", size=11, bold=b, italic=i)
	tynn, tykk = Side(style="thin"), Side(style="medium")
	wb = Workbook()
	ws = wb.active
	ws.title = "Blokker"
	ws["A1"] = TITTEL
	ws["A1"].font = F(True)
	ws.append([])
	ws.append(hode)
	for c in ws[3]:
		c.font = F(True)
		c.border = Border(top=tykk, bottom=tynn)
		c.alignment = Alignment(horizontal="left" if c.column == 1 else "center", vertical="center", wrap_text=True)
	ws.row_dimensions[3].height = 48

	noter = ["¹ Andre: blokker med falsk topp, eller der tidsforskjellene ikke ga en gyldig posisjon.",
		f"² {LUKKEKONTROLL_TEKST}"]
	if VIS_TOPPBYTTE:
		noter.append("³ Gyldige blokker der ett av mikrofonparene brukte sin nest eller tredje høyeste topp "
			"i stedet for den høyeste. Er med i «Gyldige».")
	merker = iter("⁴⁵⁶⁷⁸" if VIS_TOPPBYTTE else "³⁴⁵⁶⁷")

	r = 4
	for mik in sorted(oppsett, key=lambda s: float(s.split()[0]) if s.split()[0].replace(".", "").isdigit() else 0):
		liste = sorted(oppsett[mik], key=lambda g: [int(t) if t.isdigit() else t for t in g["gj"].split(".")])
		ws.cell(r, 1, f"{mik} – {DRONE}").font = F(True, True)
		r += 1
		print(f"\n{mik} – {DRONE}")
		print(f"  {'':>11}" + "".join(f"{h:>16}" for h in nokler))
		tot = {k: 0 for k in nokler}
		for g in liste:
			navn = g["gj"]
			if "rettet" in g["notat"]:
				# Gjennomføringer som ble rettet i reanalyse_forsok2.py (GJENNOMFORING_RETTING)
				merke = next(merker)
				gammel = g["notat"].split("fra")[-1].split("til")[0].strip()
				kl = f" (opptaket kl. {g['kl']})" if g["kl"] else ""
				noter.append(f"{merke} {mik} – {DRONE}: {g['gj']} er lagret som {gammel} i filen{kl}.")
				navn += merke
			ws.append([navn] + [g["t"][k] for k in nokler])
			r += 1
			for k in nokler:
				tot[k] += g["t"][k]
			print(f"  {g['gj']:>11}" + "".join(f"{g['t'][k]:>16}" for k in nokler))
		ws.append(["Totalt"] + [tot[k] for k in nokler])
		for c in ws[r]:
			c.font = F(True)
			c.border = Border(top=tynn)
		r += 1
		print(f"  {'Totalt':>11}" + "".join(f"{tot[k]:>16}" for k in nokler))
		if VIS_ANDEL and tot["blokker"]:
			ws.append(["Andel av blokkene"] + [f"{100 * tot[k] / tot['blokker']:.{DESIMALER_ANDEL}f} %".replace(".", ",") for k in nokler])
			for c in ws[r]:
				c.font = F(i=True)
			r += 1
		ws.append([])
		r += 1

	siste = r - 2
	for c in ws[siste]:
		c.border = Border(top=c.border.top, bottom=tykk)
	for row in ws.iter_rows(min_row=4, max_row=siste):
		for c in row:
			c.alignment = Alignment(horizontal="left" if c.column == 1 else "center")
			if not c.font.bold and not c.font.italic:
				c.font = F()

	for i, t in enumerate(noter):
		rr = siste + 2 + i
		ws.cell(rr, 1, t).font = F(i=True)
		ws.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")
		ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=ant_kol)
		ws.row_dimensions[rr].height = 30

	for i, w in enumerate([20, 10, 12, 16, 10, 10] + ([16] if VIS_TOPPBYTTE else [])):
		ws.column_dimensions[chr(65 + i)].width = w
	ws.sheet_properties.pageSetUpPr.fitToPage = True
	ws.page_setup.fitToWidth = 1
	ws.page_setup.fitToHeight = 0

	ut = sti(UT_FIL)
	ut.parent.mkdir(parents=True, exist_ok=True)
	wb.save(ut)
	print(f"\nTabellen er lagret i {ut}")

if __name__ == "__main__":
	main()
