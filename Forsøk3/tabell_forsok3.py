"""
Lager en Excel-tabell med vinkelavvik og avstandsavvik per gjennomføring i forsøk 3,
slik systemet regnet dem ut i felt (CSV-filene fra Pi-en), sammenlignet med dronens GPS.
Samme oppbygning som tabellen for reanalysen av forsøk 2: median, gjennomsnitt og standardavvik
for hvert avvik.

	vinkelavvik    = vinkelen systemet ga − vinkelen fra GPS                   [grader]
	avstandsavvik  = avstanden fra M2 systemet ga − avstanden fra M2 etter GPS [m]
Begge regnes for alle gyldige blokker. Avstanden er 3D (med høyde) og vinkelen er
atan2(rho, x), slik Stewart-programmet regner dem. Høyden som ble skrevet inn i felt
påvirker ikke disse to avvikene (den brukes bare til korrigert y).

GPS-referansen (M2, kurs på mikrofonlinja, flylogger og tidsforskjeller) er den samme
som i analyse_forsok.py. Dronens posisjon tas der den var da lyden ble sendt ut,
regnet på samme måte som i analyse_forsok.py.

Bruk: legg fila i samme mappe som inneholder Forsok3 og kjør
	python tabell_forsok3.py
"""

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

# INNSTILLINGER

FORSOK_MAPPE = "."			# Flylogger og Stewart-filer ligger et sted under denne
UT_FIL = "tabell_avvik_forsok3.xlsx"		# Tabellen lagres her
TITTEL = "Tabell X: Vinkelavvik og avstandsavvik per gjennomføring i forsøk 3"

# Gjennomføringer som ikke skal med i tabellen, per oppsett (heller ikke i «Alle samlet»).
# Bruk navnet slik det står i tabellen, f.eks. "2.2 (100813)" for det andre opptaket av 2.2.
UTELAT = {
	"Forsok3.1_2m": ["X.1", "2.x1"],	# annen drone, på en annen skytebane
	"Forsok3.1_3m": ["1.0", "2.3.1"],	# støymåling
	"Forsok3.2_2m": ["2.1.2", "2.1.x", "2.1.x2", "1.5"],
}
# Opptak som ble lagret med feil gjennomføringsnummer: klokkeslettet i filnavnet -> riktig navn.
# Rettingen står også i en fotnote under tabellen.
RETT_NAVN = {
	"Forsok3.1_2m": {"095743": "2.3"},	# lagret som 2.2
	"Forsok3.1_3m": {},
	"Forsok3.2_2m": {"122116": "1.3"},	# lagret som 1.2
}

# Tomme opptak (uten blokker, f.eks. 2.3.1 kl. 11:22:20) hoppes alltid over.

# Ta med en rad med alle gjennomføringene samlet for hvert oppsett
VIS_ALLE_SAMLET = True

# True : tallverdien |avvik| brukes, altså hvor mye systemet bommer uansett retning.
# False: avvikene brukes med fortegn (viser om systemet bommer jevnt til én side).
TALLVERDI = True

ANTALL_DESIMALER = 1

# REFERANSEN (GPS-fasiten), samme verdier som i OPPSETT i analyse_forsok.py
#
# GPS-posisjonene til dronen regnes om til mikrofonlinjens koordinatsystem:
# M2 i origo, x langs linja fra M1 mot M3, y rett ut fra linja. Det krever tre ting:
#
# m2   GPS-posisjonen til M2 [grader]. M2 ble ikke målt med GPS i felt. Den er funnet
#      fra starten av 2.1: der svevde dronen 5 m rett foran M2 før den fløy ut.
#      M2 = punktet 5 m rett bak der dronen svevde, i dronens egen GPS.
#      - Mini (2 m og 3 m): snittet av punktene fra 2.1 i 2 m og i 3 m. De to punktene
#        ligger 1,1 m fra hverandre. M2 sto på samme sted hele forsøket, bare M1 og M3
#        ble flyttet.
#      - Phantom 4: GPS-en i Phantom 4 er forskjøvet ca. 5 m i forhold til Mini-en, så M2
#        er funnet på samme måte fra 2.1 med Phantom-ens egen GPS.
#
# kurs Kompasskursen fra M1 mot M3 [grader fra nord, med klokka]. Funnet fra GPS-banene
#      der dronen fløy rett: 1.x skal gå parallelt med linja og 2.x rett ut fra den.
#      Kursen er den som gjør strekningene parallelle med eller vinkelrett på x-aksen.
#      - 2 m Mini:    158,2°, fra 1.x og 2.x (ikke 2.x1, som var en sløyfe), spredning ±5–10°
#      - 3 m Mini:    161,1°, mest fra 2.x, som var svært rette, spredning ±2,6°
#      - 2 m Phantom: 161,6°, fra 1.x og 2.x, spredning ±4,8°
#
# flylogger  Airdata-loggen -> tidsforskjell [s]: flyloggens tid = Pi-tid + tidsforskjell.
#      Pi-klokka ble stilt for hånd, og tidsstemplet i loggen følger kontrolleren som
#      laget den. Hver kontroller har derfor sin egen tidsforskjell. Den er funnet ved å
#      sammenligne lydnivået i opptakene med avstanden til dronen etter GPS (lyden er
#      sterkest når dronen er nærmest), og for kontroller 1 også med farten.
#      - Kontroller 1 (samme som 4. nov), 2 m til ca. kl. 10:10: 271,27 ± 0,16 s
#      - Kontroller 2 (byttet ca. kl. 10:10), resten av 2 m:      250,54 ± 0,23 s
#      - Kontroller 2, 3 m:                                       250,86 ± 0,32 s
#      - Kontroller koblet til telefon, Phantom 4:                  5,94 ± 0,15 s
#      Opptaket kobles til den loggen som dekker det.
#
# Kontroll av referansen (retning fra systemet mot GPS for gode posisjoner 8–30 m unna):
# 2 m Mini +0,8°, 3 m Mini −1,1°, Phantom −5,6° (fra +4 til −14° mellom gjennomføringene).
# Referansen for Phantom er derfor den mest usikre.
OPPSETT = {
	"Forsok3.1_2m": dict(
		navn="2 m – DJI Mini 5 Pro",
		m2=(60.4649917, 5.4066241), kurs=158.2,
		flylogger={
			"1.1_Nov-5th-2026-09-35AM-Flight-Airdata.csv": 271.27,	# kontroller 1
			"1.2_Nov-5th-2026-09-45AM-Flight-Airdata.csv": 271.27,
			"1.3_Nov-5th-2026-09-49AM-Flight-Airdata.csv": 271.27,
			"1.4_Nov-5th-2026-09-52AM-Flight-Airdata.csv": 271.27,
			"2.1_Nov-5th-2026-09-55AM-Flight-Airdata.csv": 271.27,
			"2.3_Nov-5th-2026-09-57AM-Flight-Airdata.csv": 271.27,
			"2.2_Nov-5th-2026-10-12AM-Flight-Airdata.csv": 250.54,	# kontroller 2
		}),
	"Forsok3.1_3m": dict(
		navn="3 m – DJI Mini 5 Pro",
		m2=(60.4649917, 5.4066241), kurs=161.1,	# samme M2 som 2 m
		flylogger={
			"1.1_1.2_1.3_1.4_2.1_Nov-5th-2026-10-38AM-Flight-Airdata.csv": 250.86,
			"2.2_2.3_Nov-5th-2026-11-04AM-Flight-Airdata.csv": 250.86,
			"2.3.1_Nov-5th-2026-11-24AM-Flight-Airdata.csv": 250.86,
		}),
	"Forsok3.2_2m": dict(
		navn="2 m – DJI Phantom 4",
		# M2 i Phantom-ens egen GPS: 5 m bak startpunktet i 2.1. Det er denne som ble brukt
		# i tabellene i resultatkapittelet for forsøk 3. analyse_forsok.py har
		# 60.4650311, 5.4066432, som er snittet av punktene fra 2.1 og 2.1.2. Den ligger
		# under 1 m unna, men endrer vinkelavviket for Phantom med opptil noen grader.
		m2=(60.4650375, 5.4066341), kurs=161.6,
		flylogger={
			"1.1_1.2_1.3_1.4_1.5_Nov-5th-2026-12-13PM-Flight-Airdata.csv": 5.94,
			"2.1_2.1.2__2.3_Nov-5th-2026-12-37PM-Flight-Airdata.csv": 5.94,
			"2.3_2.1.x_2.1.x2_Nov-5th-2026-12-43PM-Flight-Airdata.csv": 5.94,
		}),
}
# Andre faste verdier:
#  - Mikrofonene sto 0,55 m over bakken. Flyloggens høyde er over startpunktet (bakken),
#    så dronens høyde over mikrofonene er loggens høyde minus 0,55 m.
#  - Dronens posisjon tas der den var da lyden ble sendt ut: blokktiden minus gangtiden
#    avstand/lydfart (lydfarten står i Stewart-filen), regnet to ganger.
#  - GPS-y brukes som tallverdi, siden systemet ikke kan skille hvilken side av linja
#    dronen er på.
MIK_HOYDE_M = 0.55	# mikrofonene over bakken (GPS-høyden er over startpunktet)
R_JORD = 6371000.0
BLOKK_LENGDE = 0.2

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

# Lesing (som i analyse_forsok.py)

def les_hode(fil):
	hode = {}
	with open(fil, encoding="utf-8") as f:
		for linje in f:
			if not linje.startswith("#"):
				break
			k, _, v = linje[1:].partition("=")
			hode[k.strip()] = v.strip()
	return hode

def les_flylogg(fil):
	"""AirData-logg -> tid (unix-sekunder, flyloggens tid), lat, lon, høyde over startpunktet [m]."""
	df = pd.read_csv(fil, skipinitialspace=True, low_memory=False)
	df.columns = [k.strip() for k in df.columns]
	dato_tid = pd.to_datetime(df["datetime(utc)"])
	ms = pd.to_timedelta(df["time(millisecond)"], unit="ms")
	tid = (dato_tid - ms).max() + ms	# datetime har bare hele sekunder, ms gir 0,1 s
	ut = pd.DataFrame({
		"t": (tid - pd.Timestamp("1970-01-01")).dt.total_seconds(),
		"lat": pd.to_numeric(df["latitude"], errors="coerce"),
		"lon": pd.to_numeric(df["longitude"], errors="coerce"),
		"hoyde_m": pd.to_numeric(df["height_above_takeoff(feet)"], errors="coerce") * 0.3048,
	})
	ut = ut.dropna(subset=["lat", "lon"])
	ut = ut[(ut["lat"] != 0) & (ut["lon"] != 0)]
	return ut.drop_duplicates(subset="t").reset_index(drop=True)

def til_mikrofonlinja(lat, lon, m2, kurs):
	"""Lat/lon -> x (langs linja, M1 -> M3) og y (ut fra linja) [m], M2 i origo."""
	lat_m, lon_m = np.radians(m2[0]), np.radians(m2[1])
	ost = R_JORD * np.cos(lat_m) * np.sin(np.radians(lon) - lon_m)
	nord = R_JORD * np.sin(np.radians(lat) - lat_m)
	b = np.radians(kurs)
	return ost * np.sin(b) + nord * np.cos(b), -ost * np.cos(b) + nord * np.sin(b)

def finn_fil(navn):
	treff = sorted(sti(FORSOK_MAPPE).rglob(navn))
	if not treff:
		raise SystemExit(f"Fant ikke flyloggen '{navn}' under '{sti(FORSOK_MAPPE)}'")
	return treff[0]

def les_gps(o):
	logger = []
	for navn, dt in o["flylogger"].items():
		g = les_flylogg(finn_fil(navn))
		g["x"], g["y"] = til_mikrofonlinja(g.lat, g.lon, o["m2"], o["kurs"])
		logger.append(dict(navn=navn, gps=g, dt=dt))
	return logger

def finn_opptak(serie):
	"""Stewart-filene fra serien, sortert etter når opptaket startet."""
	ut = []
	for fil in sorted(sti(FORSOK_MAPPE).rglob("*gjennomforing*.csv")):
		if "resultater" in fil.parts:
			continue
		h = les_hode(fil)
		if h.get("serie") == serie:
			ut.append((fil, h))
	return sorted(ut, key=lambda x: x[1].get("start", ""))

def finn_flylogg(a, b, logger):
	"""Flyloggen som dekker opptaket (etter tidsforskjellen for den loggen)."""
	beste = (None, 0.0)
	for l in logger:
		g = l["gps"]["t"].to_numpy()
		s, e = a + l["dt"], b + l["dt"]
		dekning = max(0.0, min(e, g[-1]) - max(s, g[0])) / max(e - s, 1e-9)
		if dekning > beste[1]:
			beste = (l, dekning)
	return beste

def sammenlign(d, l, h):
	"""Gyldige blokker med GPS der dronen var da lyden ble sendt ut, og avvikene."""
	d = d[d.status == "gyldig"]
	gps, dt = l["gps"], l["dt"]
	gt = gps.t.to_numpy()
	c = float(h["lydfart"])
	hh = float(h["hoyde_over_mik_m"])
	t = d.unix_tid_s.to_numpy(float) + dt
	t_ut = t.copy()
	for _ in range(2):	# lyden som ble tatt opp ved t, ble sendt ut avstand/c tidligere
		gx, gy = np.interp(t_ut, gt, gps.x), np.interp(t_ut, gt, gps.y)
		t_ut = t - np.sqrt(gx**2 + gy**2 + hh**2) / c
	i = np.clip(np.searchsorted(gt, t_ut), 1, len(gt) - 1)
	dekket = (t_ut >= gt[0]) & (t_ut <= gt[-1]) & (gt[i] - gt[i - 1] < 1.0)

	x = np.interp(t_ut, gt, gps.x)
	y = np.abs(np.interp(t_ut, gt, gps.y))	# systemet kan ikke skille hvilken side av linja
	z = np.interp(t_ut, gt, gps.hoyde_m) - MIK_HOYDE_M
	gps_d = np.sqrt(x**2 + y**2 + z**2)
	gps_vinkel = np.degrees(np.arctan2(np.hypot(y, z), x))
	ut = pd.DataFrame({
		"avstandsavvik": d.d_m.to_numpy(float) - gps_d,
		"vinkelavvik": d.vinkel_grader.to_numpy(float) - gps_vinkel,
		# Kontroll: horisontalt avvik med korrigert y (avvik_korrigert i analyse_forsok.py)
		"horisontalt_avvik": np.hypot(d.x_m.to_numpy(float) - x, d.y_korr_m.to_numpy(float) - y),
	})
	return ut[dekket].reset_index(drop=True)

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
	hor = u.horisontalt_avvik.dropna()
	ut["kontroll_n"], ut["kontroll_median"] = len(hor), (np.median(hor) if len(hor) else np.nan)
	return ut

def tall(x):
	if pd.isna(x):
		return "–"
	return f"{x:.{ANTALL_DESIMALER}f}".replace(".", ",").replace("-", "−")

def main():
	resultat = {}
	rettet = []
	for serie, o in OPPSETT.items():
		logger = les_gps(o)
		resultat[serie] = []
		sett = set()
		for fil, h in finn_opptak(serie):
			d = pd.read_csv(fil, comment="#")
			d = d[~d.status.astype(str).str.startswith("markor")]
			if len(d) == 0:
				print(f"  {o['navn']}: hopper over {fil.name} (tomt opptak)")
				continue
			gj = h["gjennomforing"]
			klokke = fil.stem.split("_")[-1]
			if klokke in RETT_NAVN.get(serie, {}):
				nytt = RETT_NAVN[serie][klokke]
				rettet.append(f"{o['navn']}: {nytt} er lagret som {gj} i filen (opptaket kl. "
					f"{klokke[:2]}:{klokke[2:4]}:{klokke[4:]}).")
				gj = h["gjennomforing"] = nytt
			if gj in sett:	# samme gjennomføring tatt opp flere ganger
				gj = f"{gj} ({fil.stem.split('_')[-1]})"
			sett.add(h["gjennomforing"])
			if gj in UTELAT.get(serie, []):
				print(f"  {o['navn']}: {gj} er utelatt")
				continue
			a, b = d.unix_tid_s.min() - BLOKK_LENGDE / 2, d.unix_tid_s.max() + BLOKK_LENGDE / 2
			l, dekning = finn_flylogg(a, b, logger)
			if l is None or dekning < 0.9:
				print(f"  {o['navn']}: {gj} HOPPES OVER, ikke dekket av noen flylogg ({100 * dekning:.0f} %)")
				continue
			resultat[serie].append(dict(gj=gj, u=sammenlign(d, l, h), logg=l["navn"], dt=l["dt"]))
		# Tabellen i nummerrekkefølge (1.1, 1.2, ..., 2.1, 2.2, 2.3, 2.x1)
		nokkel = lambda x: [(0, int(t), "") if t.isdigit() else (1, 0, t) for t in x["gj"].split(" ")[0].split(".")]
		resultat[serie].sort(key=nokkel)

	F = lambda b=False, i=False: Font(name="Calibri", size=11, bold=b, italic=i)
	tynn, tykk = Side(style="thin"), Side(style="medium")
	midt = Alignment(horizontal="center", vertical="center", wrap_text=True)
	wb = Workbook()
	ws = wb.active
	ws.title = "Avvik"
	ws["A1"] = TITTEL
	ws["A1"].font = F(True)
	ws.append([])
	ws.append(["Gjennomføring", "Gyldige posisjoner", "Vinkelavvik", "", "", "Avstandsavvik", "", ""])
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

	print("\nKontroll: «hor.» er antall posisjoner med korrigert y og median horisontalt avvik,")
	print("regnet som avvik_korrigert i analyse_forsok.py. Det skal stemme med resultatkapittelet.")
	r = 5
	for serie, liste in resultat.items():
		if not liste:
			continue
		ws.cell(r, 1, OPPSETT[serie]["navn"]).font = F(True, True)
		r += 1
		print(f"\n{OPPSETT[serie]['navn']}")
		print(f"  {'':>13}{'n':>5}" + "".join(f"{k:>11}" for k in KOLONNER) + f"{'hor. n':>8}{'hor. median':>12}")
		for x in liste:
			s = statistikk(x["u"])
			ws.append(rad(x["gj"], s))
			r += 1
			print(f"  {x['gj']:>13}{s['n']:>5}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER)
				+ f"{s['kontroll_n']:>8}{tall(s['kontroll_median']):>12}")
		if VIS_ALLE_SAMLET:
			s = statistikk(pd.concat([x["u"] for x in liste]))
			ws.append(rad("Alle samlet", s))
			for c in ws[r]:
				c.font = F(True)
				c.border = Border(top=tynn)
			r += 1
			print(f"  {'Alle samlet':>13}{s['n']:>5}" + "".join(f"{tall(s[k]):>11}" for k in KOLONNER)
				+ f"{s['kontroll_n']:>8}{tall(s['kontroll_median']):>12}")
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

	forklaring = ("Vinkelavvik: vinkelen systemet ga minus vinkelen fra dronens GPS i samme øyeblikk. "
		"Avstandsavvik: avstanden fra M2 systemet ga minus avstanden fra M2 etter GPS. ")
	forklaring += ("Median, gjennomsnitt og standardavvik er regnet av absoluttverdien til avvikene, over alle gyldige posisjoner."
		if TALLVERDI else
		"Median, gjennomsnitt og standardavvik er regnet av avvikene med fortegn, over alle gyldige posisjoner.")
	noter = [forklaring]
	utelatt = [f"{OPPSETT[s]['navn']}: {', '.join(v)}" for s, v in UTELAT.items() if v]
	if utelatt:
		noter.append("Ikke med: " + "; ".join(utelatt) + ".")
	noter += rettet
	for i, t in enumerate(noter):
		rr = siste + 2 + i
		ws.cell(rr, 1, t).font = F(i=True)
		ws.cell(rr, 1).alignment = Alignment(wrap_text=True, vertical="top")
		ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
		ws.row_dimensions[rr].height = 64 if i == 0 else 18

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
