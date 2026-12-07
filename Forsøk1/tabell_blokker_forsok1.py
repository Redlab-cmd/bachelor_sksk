"""
Lager en Excel-tabell over hva som skjedde med blokkene for hvert punkt i forsøk 1,
slik systemet behandlet dem i felt (CSV-filene fra Pi-en). Samme format som
blokktabellene for forsøk 2 og 3. Øverst kommer 2 m mellom mikrofonene, under kommer 5 m.

Kolonnene:
	Blokker				: alle blokkene i opptaket
	Ikke detektert			: under deteksjonsgrensen
	Forkastet av lukkekontrollen	: status "inkonsistent"
	Andre				: falsk topp eller ugyldig posisjon
	Gyldige				: blokker som ga en posisjon

Hvilke opptak som er med (støymålinger og avbrutte opptak er ikke med), hentes fra
tabell_forsok1.py. Dermed har blokktabellen og avvikstabellen alltid de samme punktene,
og «Gyldige» her er det samme som «Gyldige posisjoner» i avvikstabellen.

Bruk: legg fila i samme mappe som tabell_forsok1.py og kjør
	python tabell_blokker_forsok1.py
	python tabell_til_latex.py tabell_blokker_forsok1.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

import tabell_forsok1 as tf

# INNSTILLINGER

UT_FIL = "tabell_blokker_forsok1.xlsx"		# Tabellen lagres her
TITTEL = "Tabell X: Hva som skjedde med blokkene i forsøk 1"

# True: kolonnen «Forkastet av lukkekontrollen» vises. Toleransen leses fra
# Stewart-filene og står i fotnote ².
VIS_LUKKEKONTROLL = True

VIS_ANDEL = True		# rad med andelen av blokkene under totalen
DESIMALER_ANDEL = 1		# antall desimaler i andelen

def tell(d):
	"""Antall blokker per utfall i ett opptak."""
	s = d.status.value_counts()
	return dict(
		blokker=len(d),
		ikke_detektert=int(s.get("ikke_detektert", 0)),
		lukkekontroll=int(s.get("inkonsistent", 0)),
		andre=int(s.get("falsk_topp", 0) + s.get("ugyldig", 0)),
		gyldige=int(s.get("gyldig", 0)),
	)

def tall_tekst(x):
	"""100.0 -> "100", 2.5 -> "2,5" """
	return f"{x:g}".replace(".", ",")

def kort(serie):
	"""«2 m mellom mikrofonene» -> «2 m»"""
	return " ".join(tf.OPPSETT[serie]["navn"].split(" ")[:2])

def main():
	med, utelatt = tf.finn_opptak()

	lukke = {}	# oppsett -> toleransene for lukkekontrollen som ble brukt i felt
	for serie, liste in med.items():
		for punkt, fil, h, d in liste:
			if str(h.get("lukke_kontroll", "")).strip() == "True":
				lukke.setdefault(serie, set()).add(float(h.get("lukke_toleranse_us", "nan")))
			else:
				lukke.setdefault(serie, set()).add(None)

	nokler = ["blokker", "ikke_detektert"] + (["lukkekontroll"] if VIS_LUKKEKONTROLL else []) + ["andre", "gyldige"]
	hode = ["Punkt", "Blokker", "Ikke detektert"] \
		+ (["Forkastet av lukkekontrollen²"] if VIS_LUKKEKONTROLL else []) + ["Andre¹", "Gyldige"]
	ant_kol = len(hode)

	# Fotnote ² om lukkekontrollen, ut fra innstillingene i Stewart-filene
	tol_tekst = {}
	for serie, tol in lukke.items():
		if tol == {None}:
			tol_tekst[serie] = None
		else:
			tol_tekst[serie] = " / ".join(tall_tekst(x) for x in sorted(x for x in tol if x is not None)) + " µs"
	verdier = set(tol_tekst.values())
	if verdier == {None}:
		lukke_tekst = "Lukkekontrollen var slått av."
	elif len(verdier) == 1:
		lukke_tekst = f"Lukkekontrollen var slått på, med toleranse {verdier.pop()} for både " \
			+ " og ".join(kort(s) for s in tol_tekst) + "."
	else:
		lukke_tekst = "Lukkekontrollen var slått på, med toleranse " + " og ".join(
			f"{t} med {kort(s)}" if t else f"av med {kort(s)}" for s, t in tol_tekst.items()) + "."
	noter = ["¹ Andre: blokker med falsk topp, eller der tidsforskjellene ikke ga en gyldig posisjon."]
	noter.append(f"² {lukke_tekst}" if VIS_LUKKEKONTROLL else lukke_tekst)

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

	def andel(x, tot):
		return f"{100 * x / tot:.{DESIMALER_ANDEL}f} %".replace(".", ",")

	r = 4
	for serie, liste in med.items():
		if not liste:
			continue
		navn_oppsett = tf.OPPSETT[serie]["navn"]
		ws.cell(r, 1, navn_oppsett).font = F(True, True)
		r += 1
		print(f"\n{navn_oppsett}")
		print(f"  {'':>11}" + "".join(f"{k:>16}" for k in nokler))
		tot = {k: 0 for k in nokler}
		for punkt, fil, h, d in liste:
			t = tell(d)
			ws.append([punkt] + [t[k] for k in nokler])
			r += 1
			for k in nokler:
				tot[k] += t[k]
			print(f"  {punkt:>11}" + "".join(f"{t[k]:>16}" for k in nokler))
		ws.append(["Totalt"] + [tot[k] for k in nokler])
		for c in ws[r]:
			c.font = F(True)
			c.border = Border(top=tynn)
		r += 1
		print(f"  {'Totalt':>11}" + "".join(f"{tot[k]:>16}" for k in nokler))
		if VIS_ANDEL and tot["blokker"]:
			ws.append(["Andel av blokkene"] + [andel(tot[k], tot["blokker"]) for k in nokler])
			for c in ws[r]:
				c.font = F(i=True)
			r += 1
		ws.append([])
		r += 1

	ikke_med = [f"{kort(s)}: {', '.join(v)}" for s, v in utelatt.items() if v]
	if ikke_med:
		noter.append("Ikke med: " + "; ".join(ikke_med) + ".")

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

	for i, w in enumerate([24, 10, 12] + ([16] if VIS_LUKKEKONTROLL else []) + [10, 10]):
		ws.column_dimensions[chr(65 + i)].width = w
	ws.sheet_properties.pageSetUpPr.fitToPage = True
	ws.page_setup.fitToWidth = 1
	ws.page_setup.fitToHeight = 0

	ut = tf.sti(UT_FIL)
	wb.save(ut)
	print(f"\nTabellen er lagret i {ut}")

if __name__ == "__main__":
	main()
