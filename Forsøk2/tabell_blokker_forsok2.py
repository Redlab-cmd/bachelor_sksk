"""
Lager en Excel-tabell over hva som skjedde med blokkene i hver gjennomføring i forsøk 2,
slik systemet behandlet dem i felt (CSV-filene fra Pi-en). Samme format som blokktabellen
for forsøk 3 (tabell_blokker_forsok3.py).

Kolonnene:
	Blokker				: alle blokkene i opptaket
	Ikke detektert			: under deteksjonsgrensen
	Forkastet av lukkekontrollen	: status "inkonsistent"
	Andre				: falsk topp eller ugyldig posisjon
	Gyldige				: blokker som ga en posisjon

Listen over utelatte gjennomføringer og navnerettingene (UTELAT og RETT_NAVN) hentes fra
tabell_forsok2.py. Dermed har blokktabellen og avvikstabellen alltid de samme
gjennomføringene, og «Gyldige» her er det samme som «Gyldige posisjoner» i avvikstabellen.

Bruk: legg fila i samme mappe som tabell_forsok2.py og kjør
	python tabell_blokker_forsok2.py
	python tabell_til_latex.py tabell_blokker_forsok2.xlsx
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

import tabell_forsok2 as tf

# INNSTILLINGER

UT_FIL = "tabell_blokker_forsok2.xlsx"		# Tabellen lagres her
TITTEL = "Tabell X: Hva som skjedde med blokkene i forsøk 2"

# True: kolonnen «Forkastet av lukkekontrollen» vises. Lukkekontrollen var på i forsøk 2,
# og toleransen for hvert oppsett leses fra Stewart-filene og står i fotnote ².
VIS_LUKKEKONTROLL = True

VIS_ANDEL = True		# rad med andelen av blokkene under totalen
DESIMALER_ANDEL = 1		# antall desimaler i andelen

def tell(d):
	"""Antall blokker per utfall i én gjennomføring."""
	s = d.status.value_counts()
	return dict(
		blokker=len(d),
		ikke_detektert=int(s.get("ikke_detektert", 0)),
		lukkekontroll=int(s.get("inkonsistent", 0)),
		andre=int(s.get("falsk_topp", 0) + s.get("ugyldig", 0)),
		gyldige=int(s.get("gyldig", 0)),
	)

def tall_tekst(x):
	"""1000.0 -> "1000", 2.5 -> "2,5" """
	return f"{x:g}".replace(".", ",")

def main():
	resultat, rettet, utelatt = {}, [], {}
	lukke = {}	# oppsett -> toleransene for lukkekontrollen som ble brukt i felt
	for serie, o in tf.OPPSETT.items():
		logger = tf.les_gps(o)
		resultat[serie] = []
		sett = set()
		for fil, h in tf.finn_opptak(serie):
			d = pd.read_csv(fil, comment="#")
			d = d[~d.status.astype(str).str.startswith("markor")]
			if len(d) == 0:
				print(f"  {o['navn']}: hopper over {fil.name} (tomt opptak)")
				continue
			gj = h["gjennomforing"]
			klokke = fil.stem.split("_")[-1]
			merke = None
			if klokke in tf.RETT_NAVN.get(serie, {}):
				nytt = tf.RETT_NAVN[serie][klokke]
				merke = (f"{o['navn']}: {nytt} er lagret som {gj} i filen (opptaket kl. "
					f"{klokke[:2]}:{klokke[2:4]}:{klokke[4:]}).")
				gj = h["gjennomforing"] = nytt
			if gj in sett:	# samme gjennomføring tatt opp flere ganger
				gj = f"{gj} ({klokke})"
			sett.add(h["gjennomforing"])
			if gj in tf.UTELAT.get(serie, []):
				utelatt.setdefault(o["navn"], []).append(gj)
				continue
			# Samme krav som i avvikstabellen: opptaket må være dekket av en flylogg
			a = d.unix_tid_s.min() - tf.BLOKK_LENGDE / 2
			b = d.unix_tid_s.max() + tf.BLOKK_LENGDE / 2
			l, dekning = tf.finn_flylogg(a, b, logger)
			if l is None or dekning < 0.9:
				print(f"  {o['navn']}: {gj} HOPPES OVER, ikke dekket av noen flylogg ({100 * dekning:.0f} %)")
				continue
			if str(h.get("lukke_kontroll", "")).strip() == "True":
				lukke.setdefault(o["navn"], set()).add(float(h.get("lukke_toleranse_us", "nan")))
			else:
				lukke.setdefault(o["navn"], set()).add(None)
			resultat[serie].append(dict(gj=gj, t=tell(d), merke=merke))
		nokkel = lambda x: [(0, int(t), "") if t.isdigit() else (1, 0, t) for t in x["gj"].split(" ")[0].split(".")]
		resultat[serie].sort(key=nokkel)

	nokler = ["blokker", "ikke_detektert"] + (["lukkekontroll"] if VIS_LUKKEKONTROLL else []) + ["andre", "gyldige"]
	hode = ["Gjennomføring", "Blokker", "Ikke detektert"] \
		+ (["Forkastet av lukkekontrollen²"] if VIS_LUKKEKONTROLL else []) + ["Andre¹", "Gyldige"]
	ant_kol = len(hode)

	# Fotnote ² om lukkekontrollen, ut fra innstillingene i Stewart-filene
	deler = []
	for navn, tol in lukke.items():
		if tol == {None}:
			deler.append(f"av med {navn.split(' –')[0]}")
		else:
			t = sorted(x for x in tol if x is not None)
			deler.append(f"{' / '.join(tall_tekst(x) for x in t)} µs med {navn.split(' –')[0]}")
	lukke_tekst = "Lukkekontrollen var slått på, med toleranse " + " og ".join(deler) + "."
	noter = ["¹ Andre: blokker med falsk topp, eller der tidsforskjellene ikke ga en gyldig posisjon."]
	noter.append(f"² {lukke_tekst}" if VIS_LUKKEKONTROLL else lukke_tekst)
	merker = iter("³⁴⁵⁶⁷⁸⁹")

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
	for serie, liste in resultat.items():
		if not liste:
			continue
		navn_oppsett = tf.OPPSETT[serie]["navn"]
		ws.cell(r, 1, navn_oppsett).font = F(True, True)
		r += 1
		print(f"\n{navn_oppsett}")
		print(f"  {'':>11}" + "".join(f"{k:>16}" for k in nokler))
		tot = {k: 0 for k in nokler}
		for g in liste:
			navn = g["gj"]
			if g["merke"]:
				m = next(merker)
				noter.append(f"{m} {g['merke']}")
				navn += m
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
			ws.append(["Andel av blokkene"] + [andel(tot[k], tot["blokker"]) for k in nokler])
			for c in ws[r]:
				c.font = F(i=True)
			r += 1
		ws.append([])
		r += 1

	if utelatt:
		noter.append("Ikke med: " + "; ".join(f"{k}: {', '.join(v)}" for k, v in utelatt.items()) + ".")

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
