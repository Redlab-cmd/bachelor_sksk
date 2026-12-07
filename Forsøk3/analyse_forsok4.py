"""
analyse_forsok.py: hele analysen av ett forsøk/oppsett i én kjøring

Hva skriptet gjør, i rekkefølge:
	1. Leser flyloggene (AirData) og regner GPS-posisjonene om til
	   mikrofonlinjens koordinatsystem (M2 i origo, x fra M1 mot M3, y ut fra linja).
	2. Kobler hvert opptak (Stewart-CSV + WAV) til flyloggen det ble tatt opp
	   under, og gjør Pi-tiden om til flyloggens tid med tidsforskjellen for
	   den flyloggen.
	3. Henter systemets posisjoner ved å kjøre WAV-filene gjennom funksjonene
	   i Stewart-programmet:
		- "felt": med innstillingene fra testen (leses fra hver Stewart-fil),
		  bare blokkene som finnes i feltfila
		- "oppdatert": med innstillingene i OPPDATERT for oppsettets gruppe
		- "oppdatert_0.1s" osv.: de samme innstillingene med blokklengdene i
		  EKSTRA_BLOKKLENGDER
	   Lukkekontrollen slås av internt, så også blokkene den forkaster får en
	   posisjon. Hver blokk merkes "godtatt" eller "forkastet" etter
	   toleransen som gjaldt, slik at begge kan sammenlignes med GPS.
	4. Sammenligner hver blokk med posisjon med GPS-posisjonen på samme tidspunkt
	   (der dronen var da lyden ble sendt ut), og regner avvik for:
		- ukorrigert y: y slik systemet regner den (antar dronen i mikrofonhøyden)
		- korrigert y : sqrt(y² - h²), med h = høyden som ble skrevet inn i felt
	5. Regner statistikk (antall, snitt, median, standardavvik, varians, RMSE,
	   95-persentil) og skriver til
	   resultater/<forsøksmappe>/<oppsett>/<KJORING>/:
		- oppsummering.xlsx  : alle gjennomføringene samlet
		- innstillinger.txt  : nøyaktig hva kjøringen brukte
		- gjennomforinger/   : én Excel-fil per gjennomføring, med hver blokk
		- data/              : det samme som CSV-filer (til plotting)
	   og resultater/oversikt.xlsx med én rad per kjøring du har tatt vare på.
	   Plott lages i et eget skript som leser CSV-filene.

Hvert oppsett peker på forsøksmappen din (mappe= i OPPSETT). Skriptet leter
selv gjennom alle undermappene etter flyloggene og Stewart-filene, så filene
kan ligge slik du allerede har dem.

Kjør:	python3 analyse_forsok.py Forsok3		-> alle oppsettene som bruker mappen Forsok3
	python3 analyse_forsok.py forsok3_3m_mini	-> bare ett oppsett
	python3 analyse_forsok.py			-> det som står i VALGT

Trenger: numpy, pandas, scipy, openpyxl
"""

# =============================================================================
# 1) DETTE KAN DU ENDRE
# =============================================================================

# Hva som kjøres når skriptet startes uten navn: en forsøksmappe (alle
# oppsettene som bruker den) eller navnet på ett oppsett fra OPPSETT under
VALGT = "Forsok2"

# Stewart-programmet som brukes til reanalysen (bare funksjonene brukes,
# innstillingene øverst i det programmet påvirker ikke reanalysen).
# Stewart_test5.py og Stewart_test6.py har like funksjoner og gir samme resultat.
# Programmet som laget feltresultatene står i arket "Opptak" (felt_program).
STEWART_PROGRAM = "Stewart_test5.py"

# Navn på kjøringen. Resultatene legges i resultater/<forsøk>/<oppsett>/<KJORING>/.
# Samme navn = forrige kjøring med det navnet overskrives. Gi et nytt navn
# (f.eks. "lukke_300us") når du vil ta vare på et resultat.
KJORING = "felt_mot_gps"

# OPPDATERTE INNSTILLINGER: det lydfilene analyseres på nytt med.
# Hver gruppe har sine egne, og du kan endre dem fritt. Resultatet sammenlignes
# alltid med "felt", som er innstillingene fra testen (leses fra Stewart-filene).
#	fmin, fmax	   : frekvensbånd [Hz]
#	stoy_faktor	   : deteksjonsgrense (0 = alle blokker analyseres).
#			     Grensen er stoy_faktor x støynivået målt i felt, og den
#			     målingen gjelder frekvensbåndet som ble brukt i felt.
#	lukke_kontroll	   : True = forkast blokker med for stor lukkefeil
#	lukke_toleranse_us : toleranse for lukkekontrollen [µs]
# Ekstra blokklengder [s]: hver gir en variant til, med de samme oppdaterte
# innstillingene som over, men kortere blokker (felt og "oppdatert" bruker 0,2 s).
# Tom liste [] = bare felt og oppdatert.
EKSTRA_BLOKKLENGDER = [0.1]

OPPDATERT = {
	# Forsøk 2. Felt: 150-10000 Hz, deteksjonsgrense 2.0, lukkekontroll 100 µs
	"forsok2": dict(fmin=150.0, fmax=4000.0, stoy_faktor=0.0,
		lukke_kontroll=False, lukke_toleranse_us=100.0),
	# Forsøk 3, DJI Mini 5 Pro (2 m og 3 m). Felt: 1000-10000 Hz, deteksjonsgrense 0, lukkekontroll av
	"forsok3_mini": dict(fmin=1000.0, fmax=10000.0, stoy_faktor=0.0,
		lukke_kontroll=True, lukke_toleranse_us=500.0),
	# Forsøk 3, DJI Phantom 4. Felt: 1000-10000 Hz, deteksjonsgrense 1.2, lukkekontroll av
	"forsok3_phantom": dict(fmin=1000.0, fmax=10000.0, stoy_faktor=1.2,
		lukke_kontroll=True, lukke_toleranse_us=500.0),
}

KORRIGER_LYDTID = True		# Sammenlign med der dronen var da lyden ble sendt ut
# Avvik over denne grensen regnes som grove feil (kolonnen "Avvik over ... m [%]")
AVVIK_GRENSE_M = 5.0		# [m]
# Over denne GPS-farten regnes dronen som i bevegelse (dekning i bevegelse / stille)
FART_GRENSE = 0.5		# [m/s]

# Grupper for arket "Fart og avstand" (avstand fra M2 og GPS-fart)
AVSTAND_GRUPPER = [0, 8, 15, 25, 100]		# [m]
FART_GRUPPER = [0, 0.5, 2, 4, 20]		# [m/s]
RESULTAT_MAPPE = "resultater"

# =============================================================================
# 2) MÅLT/FUNNET FOR HVERT OPPSETT: endres bare hvis målingene endres
# =============================================================================
#	oppdatert    : hvilken gruppe i OPPDATERT (over) oppsettet bruker
#	mappe	     : forsøksmappen din (flylogger og opptak ligger et sted under den)
#	serie	     : SERIE_NAVN i Stewart-filene (bare disse brukes)
#	m2_lat/m2_lon: GPS-posisjonen til M2 [grader]
#	kurs	     : kompasskurs fra M1 mot M3 [grader, med klokka fra nord]
#	y_retning    : 1 = y positiv til venstre sett fra M1 mot M3, -1 = til høyre
#	flylogger    : filnavnet til flyloggen -> tidsforskjell [s] (flyloggens tid = Pi-tid + tidsforskjell).
#		       Tidsforskjellen følger kontrolleren som laget loggen.
#	utelat	     : del av filnavn -> grunn (opptak som ikke skal være med)
# None = ikke bestemt ennå (skriptet stopper da og sier fra)

OPPSETT = {
	"forsok2_2m": dict(
		oppdatert="forsok2",
		beskrivelse="Forsøk 2, 4. nov, 2 m, DJI Mini 5 Pro",
		mappe="Forsok2",
		serie="Forsok2.3_2m",
		# M2: 5 m rett ut fra linja i starten av 2.1 (feltnotat).
		# Kurs: rette strekninger i 1.2, 1.3, 2.1, 2.2 (1.1: piloten bommet)
		m2_lat=60.4649913, m2_lon=5.4066021, kurs=159.9, y_retning=1,
		flylogger={
			# Tidsforskjell fra lydnivået i WAV mot GPS-avstand (271,53 ± 0,13 s)
			"1.1_1.2_1.3_2.1_2.2_Nov-4th-2026-12-19PM-Flight-Airdata.csv": 271.53,
			"2.3_Nov-4th-2026-12-29PM-Flight-Airdata.csv": 271.53,
			"2.11_Nov-4th-2026-12-32PM-Flight-Airdata.csv": 271.53,
		},
		utelat={},
	),
	"forsok2_3m": dict(
		oppdatert="forsok2",
		beskrivelse="Forsøk 2, 4. nov, 3 m, DJI Mini 5 Pro",
		mappe="Forsok2",
		serie="Forsok2.1_3m",
		# M2: samme som 2 m. Testet å flytte M2 1,60 m langs linja slik at dronen får
		# x = 0 i starten av 2.1 (60.4649777, 5.4066118), men da stemte retningen til
		# systemet og GPS dårligere (-6,0 mot -1,3 grader) og avviket økte i 4 av 6.
		m2_lat=60.4649913, m2_lon=5.4066021,
		# Kurs: snitt av 6 parallelle strekninger i 1.1-1.3 (160,6 ± 1,3 grader)
		kurs=160.6, y_retning=1,
		flylogger={
			# Samme som 2 m. Kontrollert mot lydnivå/avstand i 3 m-opptakene: 271,2-272,1 s
			"1.1_1.2_1.3_2.1_Nov-4th-2026-12-46PM-Flight-Airdata.csv": 271.53,
			"2.2_2.3_Nov-4th-2026-01-00PM-Flight-Airdata.csv": 271.53,
		},
		utelat={},
	),
	"forsok3_2m_mini": dict(
		oppdatert="forsok3_mini",
		beskrivelse="Forsøk 3, 5. nov, bolk A: 2 m, DJI Mini 5 Pro",
		mappe="Forsok3",
		serie="Forsok3.1_2m",
		# M2: snitt av 5 m bak starten av 2.1 i bolk A og B (samme M2 hele forsøk 3)
		m2_lat=60.4649917, m2_lon=5.4066241, kurs=158.2, y_retning=1,
		flylogger={
			# Kontroller 1 (samme som 4. nov), fartsmetoden og lydnivå: 271,27 ± 0,16 s
			"1.1_Nov-5th-2026-09-35AM-Flight-Airdata.csv": 271.27,
			"1.2_Nov-5th-2026-09-45AM-Flight-Airdata.csv": 271.27,
			"1.3_Nov-5th-2026-09-49AM-Flight-Airdata.csv": 271.27,
			"1.4_Nov-5th-2026-09-52AM-Flight-Airdata.csv": 271.27,
			"2.1_Nov-5th-2026-09-55AM-Flight-Airdata.csv": 271.27,
			"2.3_Nov-5th-2026-09-57AM-Flight-Airdata.csv": 271.27,
			# Kontroller 2 (byttet ca. kl. 10:10): 250,54 ± 0,23 s
			"2.2_Nov-5th-2026-10-12AM-Flight-Airdata.csv": 250.54,
		},
		utelat={"gjennomforingX.1": "annen drone, på en annen skytebane"},
	),
	"forsok3_3m_mini": dict(
		oppdatert="forsok3_mini",
		beskrivelse="Forsøk 3, 5. nov, bolk B: 3 m, DJI Mini 5 Pro",
		mappe="Forsok3",
		serie="Forsok3.1_3m",
		m2_lat=60.4649917, m2_lon=5.4066241, kurs=161.1, y_retning=1,
		flylogger={
			# Kontroller 2: lydnivå mot GPS-avstand, 250,86 ± 0,32 s
			"1.1_1.2_1.3_1.4_2.1_Nov-5th-2026-10-38AM-Flight-Airdata.csv": 250.86,
			"2.2_2.3_Nov-5th-2026-11-04AM-Flight-Airdata.csv": 250.86,
			"2.3.1_Nov-5th-2026-11-24AM-Flight-Airdata.csv": 250.86,
		},
		utelat={"gjennomforing1.0_": "støymåling",
			"_112220": "startet ved et uhell (dobbeltklikk)"},
	),
	"forsok3_2m_phantom": dict(
		oppdatert="forsok3_phantom",
		beskrivelse="Forsøk 3, 5. nov, bolk C: 2 m, DJI Phantom 4",
		mappe="Forsok3",
		serie="Forsok3.2_2m",
		# M2 står på samme sted, men Phantom 4 sin GPS er forskjøvet ca. 4,5 m i forhold
		# til Mini-en. M2 er derfor funnet med Phantom-ens egen GPS: 5 m bak starten
		# av 2.1 og 2.1.2 (de to ankerne ligger 0,98 m fra hverandre)
		m2_lat=60.4650311, m2_lon=5.4066432, kurs=161.6, y_retning=1,
		flylogger={
			# Kontroller koblet til telefon: lydnivå mot GPS-avstand, 5,94 ± 0,15 s
			"1.1_1.2_1.3_1.4_1.5_Nov-5th-2026-12-13PM-Flight-Airdata.csv": 5.94,
			"2.1_2.1.2__2.3_Nov-5th-2026-12-37PM-Flight-Airdata.csv": 5.94,
			"2.3_2.1.x_2.1.x2_Nov-5th-2026-12-43PM-Flight-Airdata.csv": 5.94,
		},
		utelat={},
	),
}

# =============================================================================
# 3) IKKE ENDRE: hentes fra Stewart-filene for hvert opptak
# =============================================================================
# Mikrofonavstand m og n, dronens høyde over mikrofonene (h), temperatur og
# lydfart leses fra innstillingene øverst i hver Stewart-fil, slik de ble
# registrert under testen. Høyden h brukes til korrigert y.
# Jordradius og konstanter under er faste.
R_JORD = 6371000.0
BLOKK_LENGDE = 0.2	# [s], blokklengden Stewart-programmet brukte i felt

# =============================================================================

import shutil
import sys
import types
import importlib.util
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd


# -----------------------------------------------------------------------------
# GPS
# -----------------------------------------------------------------------------
def les_flylogg(fil):
	"""AirData-logg -> tid (unix-sekunder, flyloggens tid), lat, lon, høyde [m], fart [m/s]."""
	df = pd.read_csv(fil, skipinitialspace=True)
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
	# Noen logger har et punkt med samme tid som forrige; det ville gitt uendelig fart
	return ut.drop_duplicates(subset="t").reset_index(drop=True)


def til_mikrofonlinja(lat, lon, o):
	"""Lat/lon -> x (langs linja, M1 -> M3) og y (ut fra linja) [m], M2 i origo."""
	lat_m, lon_m = np.radians(o["m2_lat"]), np.radians(o["m2_lon"])
	ost = R_JORD * np.cos(lat_m) * np.sin(np.radians(lon) - lon_m)
	nord = R_JORD * np.sin(np.radians(lat) - lat_m)
	b = np.radians(o["kurs"])
	x = ost * np.sin(b) + nord * np.cos(b)
	y = -ost * np.cos(b) + nord * np.sin(b)
	return x, o["y_retning"] * y


def finn_fil(mappe, navn):
	"""Finner en fil med dette navnet et sted under mappen."""
	treff = sorted(Path(mappe).rglob(navn))
	if not treff:
		raise SystemExit(f"Fant ikke '{navn}' under '{mappe}'. Sjekk filnavnet i OPPSETT.")
	if len(treff) > 1:
		print(f"  ADVARSEL: '{navn}' finnes flere steder, bruker {treff[0]}")
	return treff[0]


def les_gps(o):
	"""Alle flyloggene i oppsettet, i mikrofonlinjens koordinatsystem, med fart."""
	logger = {}
	for navn, tidsforskjell in o["flylogger"].items():
		fil = finn_fil(o["mappe"], navn)
		g = les_flylogg(fil)
		g["x_m"], g["y_m"] = til_mikrofonlinja(g["lat"], g["lon"], o)
		t = g["t"].to_numpy()
		v = np.hypot(np.gradient(g["x_m"], t), np.gradient(g["y_m"], t))
		g["fart_ms"] = pd.Series(v).rolling(5, center=True, min_periods=1).mean().to_numpy()
		logger[fil] = dict(gps=g, tidsforskjell=tidsforskjell)
	return logger


# -----------------------------------------------------------------------------
# Stewart-filer og reanalyse
# -----------------------------------------------------------------------------
def les_hode(fil):
	hode = {}
	with open(fil, encoding="utf-8") as f:
		for linje in f:
			if not linje.startswith("#"):
				break
			k, _, v = linje[1:].partition("=")
			hode[k.strip()] = v.strip()
	return hode


def finn_opptak(o):
	"""Stewart-filene under forsøksmappen fra oppsettets serie. Returnerer (brukes, utelatt)."""
	mappe = Path(o["mappe"])
	if not mappe.is_dir():
		raise SystemExit(f"Fant ikke forsøksmappen '{mappe}'. Sjekk mappe i OPPSETT.")
	brukes, utelatt, andre = [], [], []
	for fil in sorted(mappe.rglob("*gjennomforing*.csv")):
		if RESULTAT_MAPPE in fil.parts:
			continue	# ikke les skriptets egne resultatfiler
		hode = les_hode(fil)
		if hode.get("serie", "").strip() != o["serie"]:
			andre.append((fil, hode))
			continue
		grunn = next((g for del_, g in o["utelat"].items() if del_ in fil.name), None)
		if grunn:
			utelatt.append((fil, hode, grunn))
		else:
			brukes.append((fil, hode))
	if andre:	# vis hva som ikke er med, så ingenting forsvinner i det stille
		print(f"  Hoppet over {len(andre)} Stewart-filer fra andre serier enn {o['serie']}:")
		for serie in sorted({h.get("serie", "(mangler serie i filhodet)") for _, h in andre}):
			filer = [(f, h) for f, h in andre if h.get("serie", "(mangler serie i filhodet)") == serie]
			gj = ", ".join(sorted(str(h.get("gjennomforing", "?")) for _, h in filer))
			mapper = ", ".join(sorted({str(f.parent.relative_to(mappe)) for f, _ in filer}))
			print(f"    serie {serie}: {gj}  ({mapper})")
		print()
	if not brukes:
		raise SystemExit(f"Fant ingen Stewart-filer fra serien {o['serie']} under '{mappe}'")
	return brukes, utelatt


def last_stewart(fil):
	"""Laster funksjonene i Stewart-programmet uten lydkort og Excel-biblioteker."""
	for navn in ["sounddevice", "soundfile"]:
		if navn not in sys.modules:
			try:
				__import__(navn)
			except (ImportError, OSError):
				sys.modules[navn] = types.ModuleType(navn)
	import matplotlib
	matplotlib.use("Agg")
	spec = importlib.util.spec_from_file_location("stewart", fil)
	mod = importlib.util.module_from_spec(spec)
	spec.loader.exec_module(mod)
	return mod


def les_wav(fil):
	"""PCM-WAV (16/24/32 bit) -> array (n, kanaler) i [-1, 1] og fs."""
	import wave
	w = wave.open(str(fil))
	fs, nk, sb = w.getframerate(), w.getnchannels(), w.getsampwidth()
	raw = w.readframes(w.getnframes())
	if sb == 3:
		b = np.frombuffer(raw, dtype=np.uint8).reshape(-1, 3).astype(np.int32)
		v = b[:, 0] | (b[:, 1] << 8) | (b[:, 2] << 16)
		v = np.where(v >= 1 << 23, v - (1 << 24), v) / float(1 << 23)
	else:
		v = np.frombuffer(raw, dtype={2: np.int16, 4: np.int32}[sb]) / float(1 << (8 * sb - 1))
	return v.reshape(-1, nk), fs


def wav_start(x, fs, felt, st, fmin, fmax):
	"""Pi-tid for første sample i WAV: nivåene matches mot feltfilens rader."""
	r = felt[~felt["status"].astype(str).str.startswith("markor")]
	ref = r[["niva_M1_dbfs", "niva_M2_dbfs", "niva_M3_dbfs"]].mean(axis=1).to_numpy()
	tu = r["unix_tid_s"].to_numpy()
	n = int(BLOKK_LENGDE * fs)
	nb = len(x) // n
	niva = np.array([20 * np.log10(st.band_niva(x[k*n:(k+1)*n].T, fs, fmin, fmax) + 1e-12).mean()
		for k in range(nb)])
	midt = (np.arange(nb) + 0.5) * BLOKK_LENGDE
	t00 = tu[0] - BLOKK_LENGDE / 2
	beste = (0.0, -2.0)
	for s in np.arange(-1.0, 1.0001, 0.005):
		k = np.corrcoef(np.interp(tu - (t00 + s), midt, niva), ref)[0, 1]
		if k > beste[1]:
			beste = (s, k)
	return t00 + beste[0], beste[1]


def reanalyser(fil, hode, inn, st, cache_mappe):
	"""Kjører WAV-fila på nytt med innstillingene 'inn'. Lagres og gjenbrukes hvis uendret."""
	cache = cache_mappe / fil.name
	T = float(inn.get("blokk_lengde_s", BLOKK_LENGDE))
	merke = (f"v3;{STEWART_PROGRAM};T={T:g};fmin={inn['fmin']};fmax={inn['fmax']};stoy={inn['stoy_faktor']};"
		f"lukke={inn['lukke_kontroll']};tol={inn['lukke_toleranse_us']}")
	if cache.exists() and les_hode(cache).get("reanalyse") == merke:
		return pd.read_csv(cache, comment="#")

	wav = fil.with_suffix(".wav")
	if not wav.exists():
		print(f"    ADVARSEL: mangler {wav.name}, kan ikke reanalysere")
		return None
	felt = pd.read_csv(fil, comment="#")
	m, n = float(hode["m"]), float(hode["n"])
	c = float(hode["lydfart"])
	h = float(hode["hoyde_over_mik_m"])
	x, fs = les_wav(wav)
	if len(x) < fs:
		print(f"    ADVARSEL: {wav.name} er kortere enn 1 s, hoppes over")
		return None
	t0, r = wav_start(x, fs, felt, st, float(hode["fmin"]), float(hode["fmax"]))

	stoy = float(hode.get("stoynivaa", "nan"))
	grense = inn["stoy_faktor"] * stoy if inn["stoy_faktor"] > 0 else 0.0
	# Lukkekontrollen slås av i Stewart, og gjøres her i stedet, slik at også
	# de forkastede blokkene får en posisjon (status "inkonsistent")
	st.LUKKE_KONTROLL = False
	st.LUKKE_TOLERANSE_US = inn["lukke_toleranse_us"]
	ns = int(round(T * fs))
	rader = []
	for k in range(len(x) // ns):
		sig = x[k*ns:(k+1)*ns].T
		t = t0 + (k + 0.5) * T
		niva = st.band_niva(sig, fs, inn["fmin"], inn["fmax"])
		db = 20 * np.log10(niva + 1e-12)
		rad = dict(status="ikke_detektert", tidsstempel_utc=st.utc_tekst(t), unix_tid_s=t, tid_s=t - t0,
			niva_M1_dbfs=db[0], niva_M2_dbfs=db[1], niva_M3_dbfs=db[2])
		if niva.max() >= grense:
			res = st.locate_drone(sig, fs, m, n, c=c, fmin=inn["fmin"], fmax=inn["fmax"])
			rad.update(dt12_us=res["tdoas"][0]*1e6, dt32_us=res["tdoas"][2]*1e6,
				dt13_us=res["dt13"]*1e6, lukkefeil_us=res["lukkefeil"]*1e6)
			if res["falsk_topp"]:
				rad["status"] = "falsk_topp"
			elif res["inkonsistent"]:
				rad["status"] = "inkonsistent"
			elif res["valid"]:
				xx, yy, _ = res["position"]
				yk = st.hoyde_korreksjon(yy, h)
				forkast = inn["lukke_kontroll"] and abs(res["lukkefeil"]) * 1e6 > inn["lukke_toleranse_us"]
				rad.update(status="inkonsistent" if forkast else "gyldig", x_m=xx, y_m=yy, d_m=res["d"],
					y_korr_m=yk, vinkel_grader=res["angle_deg"])
			else:
				rad["status"] = "ugyldig"
		rader.append(rad)
	df = pd.DataFrame(rader).reindex(columns=st.KOLONNER)
	with open(cache, "w", encoding="utf-8") as f:
		for k, v in {**hode, "program": f"analyse_forsok.py ({STEWART_PROGRAM})", "fmin": inn["fmin"],
				"fmax": inn["fmax"], "stoy_faktor": inn["stoy_faktor"], "grense": grense,
				"lukke_kontroll": inn["lukke_kontroll"], "lukke_toleranse_us": inn["lukke_toleranse_us"],
				"blokk_lengde_s": T, "wav_start_unix": f"{t0:.3f}", "wav_match_korrelasjon": f"{r:.4f}",
				"reanalyse": merke}.items():
			f.write(f"# {k} = {v}\n")
		df.to_csv(f, index=False, float_format="%.4f")
	return df


def felt_blokker(op, st, cache_mappe):
	"""Feltresultatet med posisjon også for blokkene lukkekontrollen forkastet.
	WAV-fila kjøres med innstillingene fra testen (fra filhodet), og bare blokkene
	som finnes i feltfila tas med. Mangler WAV, brukes feltfila som den er."""
	h = op["hode"]
	inn = dict(fmin=float(h["fmin"]), fmax=float(h["fmax"]), stoy_faktor=float(h["stoy_faktor"]),
		lukke_kontroll=str(h["lukke_kontroll"]).strip() == "True",
		lukke_toleranse_us=float(h.get("lukke_toleranse_us", 100.0)))
	felt = op["felt"]
	felt = felt[~felt["status"].astype(str).str.startswith("markor")]
	r = reanalyser(op["fil"], h, inn, st, cache_mappe)
	if r is None:
		print(f"    {op['gj']}: bruker feltfila direkte (ingen posisjon for forkastede blokker)")
		return felt
	# Behold bare blokkene som ble analysert i felt (Pi-en hoppet over noen)
	# (hver feltblokk kobles til nærmeste blokk i WAV-fila; tidsstemplet i felt
	# kan være forskjøvet én blokk når Pi-en hang etter)
	tf = felt["unix_tid_s"].to_numpy(dtype=float)
	tr = r["unix_tid_s"].to_numpy(dtype=float)
	k = np.abs(tr[None, :] - tf[:, None]).argmin(axis=1)
	k = np.unique(k[np.abs(tr[k] - tf) <= 1.5 * BLOKK_LENGDE])
	r = r.iloc[k].reset_index(drop=True)
	# Kontroll: godtatte blokker skal være de samme som feltfila sier er gyldige
	n_felt = int((felt["status"] == "gyldig").sum())
	n_r = int((r["status"] == "gyldig").sum())
	if abs(n_felt - n_r) > 1:	# én blokk kan falle bort når to tidsstempler peker på samme WAV-blokk
		print(f"    MERK {op['gj']}: feltfila har {n_felt} gyldige, reanalysen {n_r}")
	return r


# -----------------------------------------------------------------------------
# Kobling til flylogg og sammenligning
# -----------------------------------------------------------------------------
def finn_flylogg(t_start, t_stopp, logger):
	"""Flyloggen som dekker opptaket (etter tidsforskjellen for den loggen)."""
	beste = (None, 0.0)
	for fil, l in logger.items():
		g = l["gps"]["t"].to_numpy()
		a, b = t_start + l["tidsforskjell"], t_stopp + l["tidsforskjell"]
		dekning = max(0.0, min(b, g[-1]) - max(a, g[0])) / max(b - a, 1e-9)
		if dekning > beste[1]:
			beste = (fil, dekning)
	return beste


def sammenlign(blokker, gps, tidsforskjell, hode):
	"""Én rad per blokk med posisjon: systemets og GPS-ens posisjon, avvik for ukorrigert og
	korrigert y. Kolonnen lukkekontroll sier om blokken ble godtatt eller forkastet."""
	g = blokker[blokker["status"].isin(["gyldig", "inkonsistent"]) & blokker["x_m"].notna()].copy()
	if len(g) == 0:
		return None
	t_pi = g["unix_tid_s"].to_numpy(dtype=float)
	t = t_pi + tidsforskjell			# flyloggens tid
	gt = gps["t"].to_numpy()
	c = float(hode["lydfart"])
	h = float(hode["hoyde_over_mik_m"])

	# Lyden som ble tatt opp ved t, ble sendt ut d/c tidligere
	t_ut = t.copy()
	if KORRIGER_LYDTID:
		for _ in range(2):
			gx = np.interp(t_ut, gt, gps["x_m"]); gy = np.interp(t_ut, gt, gps["y_m"])
			t_ut = t - np.sqrt(gx**2 + gy**2 + h**2) / c

	i = np.clip(np.searchsorted(gt, t_ut), 1, len(gt) - 1)
	dekket = (t_ut >= gt[0]) & (t_ut <= gt[-1]) & (gt[i] - gt[i - 1] < 1.0)

	y_sys = g["y_m"].to_numpy(dtype=float)
	y_korr = np.where(y_sys >= h, np.sqrt(np.clip(y_sys**2 - h**2, 0, None)), np.nan)
	x_gps = np.interp(t_ut, gt, gps["x_m"])
	y_gps = np.interp(t_ut, gt, gps["y_m"])
	# Systemet kan ikke skille hvilken side av linja dronen er på (y >= 0), derfor |y_gps|
	y_gps_abs = np.abs(y_gps)

	ut = pd.DataFrame({
		"gjennomforing": hode["gjennomforing"],
		"tidsstempel_pi_utc": g["tidsstempel_utc"].to_numpy(),
		"tid_s": g["tid_s"].to_numpy(),
		"lukkekontroll": np.where(g["status"].to_numpy() == "gyldig", "godtatt", "forkastet"),
		"tid_flylogg_utc": pd.to_datetime(t_ut, unit="s").round("ms").strftime("%Y-%m-%d %H:%M:%S.%f").str[:-3],
		"x_system": g["x_m"].to_numpy(dtype=float),
		"y_ukorrigert_system": y_sys,
		"y_korrigert_system": y_korr,
		"x_gps": x_gps,
		"y_gps": y_gps_abs,
		"hoyde_gps_m": np.interp(t_ut, gt, gps["hoyde_m"]),
		"avstand_gps_m": np.hypot(x_gps, y_gps_abs),
		"fart_gps_ms": np.interp(t_ut, gt, gps["fart_ms"]),
		"lukkefeil_us": g["lukkefeil_us"].to_numpy(dtype=float),
	})
	ut["dx"] = ut["x_system"] - ut["x_gps"]
	ut["dy_ukorrigert"] = ut["y_ukorrigert_system"] - ut["y_gps"]
	ut["dy_korrigert"] = ut["y_korrigert_system"] - ut["y_gps"]
	ut["avvik_ukorrigert"] = np.hypot(ut["dx"], ut["dy_ukorrigert"])
	ut["avvik_korrigert"] = np.hypot(ut["dx"], ut["dy_korrigert"])
	return ut[dekket].reset_index(drop=True)


def blokk_fart(blokker, gps, tidsforskjell, gj):
	"""GPS-fart for hver blokk i opptaket (også dem uten posisjon), til dekningen."""
	t = blokker["unix_tid_s"].to_numpy(dtype=float) + tidsforskjell
	return pd.DataFrame({"gjennomforing": gj, "tid_s": blokker["tid_s"].to_numpy(dtype=float),
		"fart_gps_ms": np.interp(t, gps["t"].to_numpy(), gps["fart_ms"].to_numpy())})


def med_dekning(rader, d, blk, T):
	"""Legger til dekning for hver rad: andel av blokkene som ga posisjon (totalt, i
	bevegelse og stille), posisjoner per sekund og lengste opphold uten posisjon.
	d = blokkene med posisjon, blk = alle blokkene (med GPS-fart)."""
	bev = blk["fart_gps_ms"] >= FART_GRENSE
	for r in rader:
		verdi = dict((n, v) for v, n in UTVALG)[r["utvalg"]]
		y = "korrigert" if r["y"] == "Korrigert y" else "ukorrigert"
		u = d if verdi is None else d[d["lukkekontroll"] == verdi]
		u = u[u[f"dy_{y}"].notna()]
		ub = u["fart_gps_ms"] >= FART_GRENSE
		r["blokker_analysert"] = len(blk)
		r["andel_av_blokker_pst"] = 100 * len(u) / len(blk) if len(blk) else np.nan
		r["dekning_bevegelse_pst"] = 100 * ub.sum() / bev.sum() if bev.sum() else np.nan
		r["dekning_stille_pst"] = 100 * (~ub).sum() / (~bev).sum() if (~bev).sum() else np.nan
		r["posisjoner_per_s"] = len(u) / (len(blk) * T) if len(blk) else np.nan
		opphold = 0.0
		for gj, b in blk.groupby("gjennomforing", sort=False):
			tp = np.sort(u.loc[u["gjennomforing"] == gj, "tid_s"].to_numpy())
			grenser = np.r_[b["tid_s"].min() - T / 2, tp, b["tid_s"].max() + T / 2]
			opphold = max(opphold, np.diff(grenser).max() - (T if len(tp) else 0.0))
		r["lengste_opphold_s"] = opphold
	return rader


UTVALG = (("godtatt", "Godtatt (systemets resultat)"), ("forkastet", "Forkastet av lukkekontrollen"),
	(None, "Alle (som uten lukkekontroll)"))


def statistikk(d, **merker):
	"""Statistikk for godtatte, forkastede og alle blokker."""
	rader = []
	for verdi, navn in UTVALG:
		u = d if verdi is None else d[d["lukkekontroll"] == verdi]
		rader += statistikk_en(u, **merker, utvalg=navn)
	return rader


def statistikk_en(d, **merker):
	"""Antall, snitt, median, standardavvik og varians for dx, dy og avvik, og RMSE,
	95-persentil og andel over AVVIK_GRENSE_M for avviket, med ukorrigert og korrigert y."""
	rader = []
	for y, navn in (("ukorrigert", "Ukorrigert y"), ("korrigert", "Korrigert y")):
		v = d.dropna(subset=[f"dy_{y}"])
		rad = dict(merker)
		rad["y"] = navn
		rad["antall"] = len(v)
		for kol, kort in (("dx", "dx"), (f"dy_{y}", "dy"), (f"avvik_{y}", "avvik")):
			rad[f"snitt_{kort}"] = v[kol].mean()
			rad[f"median_{kort}"] = v[kol].median()
			rad[f"std_{kort}"] = v[kol].std()
			rad[f"varians_{kort}"] = v[kol].var()
		a = v[f"avvik_{y}"]
		rad["rmse_avvik"] = np.sqrt((a**2).mean()) if len(a) else np.nan
		rad["p95_avvik"] = a.quantile(0.95) if len(a) else np.nan
		rad["andel_over_grense_pst"] = 100 * (a > AVVIK_GRENSE_M).mean() if len(a) else np.nan
		rader.append(rad)
	return rader


# -----------------------------------------------------------------------------
# Fart og avstand
# -----------------------------------------------------------------------------
def fart_og_avstand(d, **merker):
	"""Median avvik og antall blokker per avstand og fart (bare godtatte blokker)."""
	d = d[d["lukkekontroll"] == "godtatt"].copy()
	d["avstand"] = pd.cut(np.hypot(d["x_gps"], d["y_gps"]), AVSTAND_GRUPPER, right=False)
	d["fart"] = pd.cut(d["fart_gps_ms"], FART_GRUPPER, right=False)
	rader = []
	for (a, f), u in d.groupby(["avstand", "fart"], observed=True):
		rad = dict(merker, avstand_m=f"{a.left:g}–{a.right:g}", fart_ms=f"{f.left:g}–{f.right:g}")
		for y in ("korrigert", "ukorrigert"):
			v = u[f"avvik_{y}"].dropna()
			rad[f"antall_{y}"] = len(v)
			rad[f"median_avvik_{y}"] = v.median()
			rad[f"snitt_avvik_{y}"] = v.mean()
		rader.append(rad)
	return rader


# -----------------------------------------------------------------------------
# Excel
# -----------------------------------------------------------------------------
STAT_KOL = [("variant", "Variant"), ("antall", "Antall posisjoner"),
	("andel_av_blokker_pst", "Andel av blokkene [%]"), ("dekning_bevegelse_pst", "Dekning i bevegelse [%]"),
	("dekning_stille_pst", "Dekning stille [%]"), ("lengste_opphold_s", "Lengste opphold uten posisjon [s]"),
	("median_avvik", "Median avvik [m]"), ("snitt_avvik", "Snitt avvik [m]"), ("std_avvik", "Standardavvik [m]"),
	("varians_avvik", "Varians [m²]"), ("rmse_avvik", "RMSE [m]"), ("p95_avvik", "95-persentil [m]"),
	("andel_over_grense_pst", f"Avvik over {AVVIK_GRENSE_M:g} m [%]")]
XY_KOL = [("variant", "Variant"), ("antall", "Antall posisjoner"),
	("snitt_dx", "x: snitt [m]"), ("median_dx", "x: median [m]"), ("std_dx", "x: standardavvik [m]"),
	("varians_dx", "x: varians [m²]"),
	("snitt_dy", "y: snitt [m]"), ("median_dy", "y: median [m]"), ("std_dy", "y: standardavvik [m]"),
	("varians_dy", "y: varians [m²]")]
FORKLARING = [
	"Avvik = systemets posisjon minus GPS-posisjonen på samme tidspunkt (der dronen var da lyden ble sendt ut).",
	"Avviket i arkene «Korrigert y» og «Ukorrigert y» er avstanden mellom de to posisjonene: sqrt(dx² + dy²).",
	"Arket «Avvik i x og y» viser avviket i x og i y hver for seg, med fortegn (positivt = systemet ligger for høyt).",
	"",
	"Korrigert y: sqrt(y² - h²), der h er høyden over mikrofonene som ble skrevet inn i felt. Blokker med y < h telles ikke.",
	"Ukorrigert y: y slik systemet regner den, uten å ta hensyn til høyden.",
	"GPS-y er avstanden ut fra mikrofonlinja, siden systemet ikke kan skille hvilken side dronen er på.",
	"",
	"Godtatt: posisjonene systemet ga ut.",
	"Forkastet: posisjonene lukkekontrollen kastet (regnet ut her for å kunne sammenlignes).",
	"Alle: begge deler, altså som om lukkekontrollen var slått av.",
	"",
	"Andel av blokkene: hvor stor del av lydblokkene i opptaket som ga en posisjon.",
	f"Dekning i bevegelse: av blokkene der dronen beveget seg (GPS-fart over {FART_GRENSE:g} m/s), hvor stor del som ga posisjon.",
	"Dekning stille: av blokkene der dronen sto stille, hvor stor del som ga posisjon.",
	"De to er regnet av hver sin gruppe blokker, så de summerer ikke til 100 %. Andel av blokkene ligger mellom dem.",
	"Lengste opphold uten posisjon: lengste tid i et opptak uten en eneste posisjon, også fra start og til slutt. "
	"Samlet: det lengste i noen av gjennomføringene.",
	f"Avvik over {AVVIK_GRENSE_M:g} m: andelen posisjoner med avvik over grensen, et mål på grove feil.",
	"Varians: utvalgsvarians. RMSE: sqrt(snitt av avvik²). 95-persentil: 95 % av avvikene er mindre enn dette.",
	"",
	"Varianten «felt» bruker innstillingene fra testen. De andre variantene står i arket «Innstillinger» "
	"og settes øverst i analyse_forsok.py.",
]


def skriv_bok(fil, tittel, stat, tabeller, per_gj=None):
	"""Skriver én Excel-fil: statistikkark (korrigert y, ukorrigert y, x og y hver for seg),
	eventuelt en oversikt per gjennomføring, vanlige tabeller (navn -> DataFrame) og en forklaring."""
	from openpyxl import Workbook
	from openpyxl.styles import Font, PatternFill, Alignment
	from openpyxl.utils import get_column_letter
	vanlig, fet = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True)
	stor = Font(name="Arial", size=13, bold=True)
	fyll = PatternFill("solid", fgColor="DDE5F0")
	wb = Workbook()
	wb.remove(wb.active)

	def celle(ws, r, k, verdi, font=vanlig, format_=None):
		if isinstance(verdi, (float, np.floating)):
			verdi = None if np.isnan(verdi) else float(verdi)
			format_ = format_ or "0.00"
		elif isinstance(verdi, (np.integer,)):
			verdi = int(verdi)
		c = ws.cell(row=r, column=k, value=verdi)
		c.font = font
		if format_ and verdi is not None:
			c.number_format = format_
		return c

	def hode(ws, r, navn, hoyde=30):
		for k, n in enumerate(navn, start=1):
			c = celle(ws, r, k, n, fet)
			c.fill = fyll
			c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if k > 1 else "left")
		ws.row_dimensions[r].height = hoyde

	def bredder(ws, forste, resten, antall):
		ws.column_dimensions["A"].width = forste
		for k in range(2, antall + 1):
			ws.column_dimensions[get_column_letter(k)].width = resten

	def stat_ark(navn, undertittel, kolonner, y_typer):
		ws = wb.create_sheet(navn)
		celle(ws, 1, 1, tittel, stor)
		celle(ws, 2, 1, undertittel, Font(name="Arial", size=10, italic=True))
		r = 4
		for y in y_typer:
			for _, utvalg in UTVALG:
				d = stat[(stat["y"] == y) & (stat["utvalg"] == utvalg)]
				celle(ws, r, 1, utvalg + (f", {y.lower()}" if len(y_typer) > 1 else ""), fet)
				hode(ws, r + 1, [n for _, n in kolonner])
				for i, (_, rad) in enumerate(d.iterrows()):
					for k, (kol, _) in enumerate(kolonner, start=1):
						celle(ws, r + 2 + i, k, rad[kol], format_="0" if kol == "antall" else
							("0.0" if kol.endswith("_pst") or kol == "lengste_opphold_s" else None))
				r += len(d) + 4
		bredder(ws, 30, 13, len(kolonner))

	stat_ark("Korrigert y", "Avstand mellom systemets posisjon og GPS, med y korrigert for høyden", STAT_KOL, ["Korrigert y"])
	stat_ark("Ukorrigert y", "Avstand mellom systemets posisjon og GPS, uten korreksjon for høyden", STAT_KOL, ["Ukorrigert y"])
	stat_ark("Avvik i x og y", "Avviket i x og i y hver for seg (system minus GPS)", XY_KOL, ["Korrigert y", "Ukorrigert y"])

	if per_gj is not None and len(per_gj):
		ws = wb.create_sheet("Per gjennomføring")
		celle(ws, 1, 1, tittel, stor)
		celle(ws, 2, 1, "Godtatte posisjoner, én rad per gjennomføring og én kolonne per variant. "
			"Full statistikk ligger i fila for hver gjennomføring.", Font(name="Arial", size=10, italic=True))
		g = per_gj[per_gj["utvalg"] == UTVALG[0][1]]
		varianter = list(dict.fromkeys(g["variant"]))
		r = 4
		for y in ("Korrigert y", "Ukorrigert y"):
			for kol, n, fmt in (("median_avvik", "Median avvik [m]", "0.00"), ("p95_avvik", "95-persentil [m]", "0.00"),
					("andel_over_grense_pst", f"Avvik over {AVVIK_GRENSE_M:g} m [%]", "0.0"),
					("varians_avvik", "Varians [m²]", "0.00"), ("antall", "Antall posisjoner", "0"),
					("andel_av_blokker_pst", "Andel av blokkene [%]", "0.0"),
					("dekning_bevegelse_pst", "Dekning i bevegelse [%]", "0.0"),
					("lengste_opphold_s", "Lengste opphold uten posisjon [s]", "0.0")):
				t = g[g["y"] == y].pivot_table(index="gjennomforing", columns="variant", values=kol, sort=False)
				t = t.loc[sorted(t.index, key=str)]
				celle(ws, r, 1, f"{n}, {y.lower()}", fet)
				hode(ws, r + 1, ["Gjennomføring"] + varianter, hoyde=18)
				for i, (gj, rad) in enumerate(t.iterrows()):
					celle(ws, r + 2 + i, 1, str(gj))
					for k, v in enumerate(varianter, start=2):
						celle(ws, r + 2 + i, k, float(rad.get(v, np.nan)), format_=fmt)
				r += len(t) + 4
		bredder(ws, 30, 14, len(varianter) + 1)

	for navn, df in tabeller.items():
		ws = wb.create_sheet(navn[:31])
		hode(ws, 1, [str(k) for k in df.columns])
		for i, rad in enumerate(df.itertuples(index=False), start=2):
			for k, (v, kol) in enumerate(zip(rad, df.columns), start=1):
				celle(ws, i, k, v, format_="0.0000000" if kol in ("lat", "lon") else None)
		ws.freeze_panes = "A2"
		for k, kol in enumerate(df.columns, start=1):
			lengde = max([len(str(kol)) // 2 + 4] + [len(f"{v:.2f}") if isinstance(v, float) else len(str(v))
				for v in df[kol].head(200)]) if len(df) else len(str(kol))
			ws.column_dimensions[get_column_letter(k)].width = min(max(lengde + 2, 10), 60)

	ws = wb.create_sheet("Forklaring")
	for i, tekst in enumerate(FORKLARING, start=1):
		celle(ws, i, 1, tekst)
	ws.column_dimensions["A"].width = 120
	wb.save(fil)


def beskriv(inn):
	return (f"{float(inn['fmin']):g}-{float(inn['fmax']):g} Hz, deteksjonsgrense {float(inn['stoy_faktor']):g}, "
		f"lukkekontroll {'på, ' + format(float(inn['lukke_toleranse_us']), 'g') + ' µs' if inn['lukke_kontroll'] else 'av'}, "
		f"blokklengde {float(inn.get('blokk_lengde_s', BLOKK_LENGDE)):g} s")


def skriv_innstillinger(ut, navn, o, varianter, opptak_tabell):
	"""Tekstfil som sier nøyaktig hva kjøringen brukte, og en liten CSV til oversikten."""
	brukt = [r for r in opptak_tabell if "felt_fmin" in r]
	felt = sorted({beskriv(dict(fmin=r["felt_fmin"], fmax=r["felt_fmax"], stoy_faktor=r["felt_stoy_faktor"],
		lukke_kontroll=str(r["felt_lukke_kontroll"]).strip() == "True",
		lukke_toleranse_us=r.get("felt_lukke_toleranse_us", 100.0))) for r in brukt})
	naa = datetime.now().strftime("%Y-%m-%d %H:%M")
	linjer = [f"Kjøring:   {KJORING}", f"Kjørt:     {naa}", f"Oppsett:   {navn} ({o['beskrivelse']})",
		f"Serie:     {o['serie']}", "",
		"Innstillinger", f"  felt:      {' / '.join(felt)}  (fra Stewart-filene)",
		*[f"  {v}: {beskriv(inn)}  (OPPDATERT[\"{o['oppdatert']}\"])" for v, inn in varianter.items() if inn is not None],
		f"  Stewart-program {STEWART_PROGRAM}, korriger lydtid: {KORRIGER_LYDTID}", "",
		"Mikrofonlinja", f"  M2: {o['m2_lat']}, {o['m2_lon']}   kurs M1->M3: {o['kurs']} grader", "",
		"Flylogger og tidsforskjell (flyloggens tid = Pi-tid + tidsforskjell)"]
	linjer += [f"  {t:>7} s  {Path(f).name}" for f, t in o["flylogger"].items()]
	linjer += ["", "Opptak"]
	for r in opptak_tabell:
		linjer.append(f"  {str(r['gjennomforing']):>14}  {r['fil']}  {r.get('merknad', '')}")
	(ut / "innstillinger.txt").write_text("\n".join(linjer) + "\n", encoding="utf-8")
	pd.DataFrame([dict(forsok=Path(o["mappe"]).name, oppsett=navn, kjoring=KJORING, kjort=naa,
		felt=" / ".join(felt), **{v: beskriv(inn) for v, inn in varianter.items() if inn is not None})]).to_csv(
		ut / "data" / "kjoring.csv", index=False)


def skriv_oversikt():
	"""resultater/oversikt.xlsx: én rad per kjøring, oppsett og variant (godtatte posisjoner)."""
	from openpyxl.styles import Font, PatternFill, Alignment
	rader = []
	for k in sorted(Path(RESULTAT_MAPPE).glob("*/*/*/data/kjoring.csv")):
		info = pd.read_csv(k).iloc[0]
		st = pd.read_csv(k.parent / "statistikk_oppsummering.csv")
		st = st[st["utvalg"] == UTVALG[0][1]]
		for v in dict.fromkeys(st["variant"]):
			kor = st[(st["variant"] == v) & (st["y"] == "Korrigert y")].iloc[0].reindex(
				["antall", "andel_av_blokker_pst", "median_avvik", "snitt_avvik", "varians_avvik",
				"andel_over_grense_pst", "dekning_bevegelse_pst"])
			uko = st[(st["variant"] == v) & (st["y"] == "Ukorrigert y")].iloc[0]
			rader.append({"Forsøk": info["forsok"], "Oppsett": info["oppsett"], "Kjøring": info["kjoring"],
				"Kjørt": info["kjort"], "Variant": v, "Innstillinger": info.get(v, ""),
				"Antall posisjoner": int(kor["antall"]) if pd.notna(kor["antall"]) else 0, "Andel av blokkene [%]": kor["andel_av_blokker_pst"],
				"Median avvik [m]": kor["median_avvik"], "Snitt avvik [m]": kor["snitt_avvik"],
				"Varians [m²]": kor["varians_avvik"], f"Avvik over {AVVIK_GRENSE_M:g} m [%]": kor["andel_over_grense_pst"],
				"Dekning i bevegelse [%]": kor["dekning_bevegelse_pst"],
				"Median avvik, ukorrigert y [m]": uko["median_avvik"]})
	fil = Path(RESULTAT_MAPPE) / "oversikt.xlsx"
	with pd.ExcelWriter(fil, engine="openpyxl") as w:
		pd.DataFrame(rader).to_excel(w, sheet_name="Oversikt", index=False, startrow=1)
		ws = w.sheets["Oversikt"]
		ws["A1"] = "Godtatte posisjoner, alle gjennomføringene samlet. Avvik med korrigert y der ikke annet står."
		ws["A1"].font = Font(name="Arial", size=10, italic=True)
		for rad in ws.iter_rows(min_row=2):
			for c in rad:
				c.font = Font(name="Arial", size=10, bold=(c.row == 2))
				if isinstance(c.value, float):
					c.number_format = "0.00"
		for c in ws[2]:
			c.fill = PatternFill("solid", fgColor="DDE5F0")
			c.alignment = Alignment(wrap_text=True, vertical="center")
		ws.row_dimensions[2].height = 30
		for bokstav, b in zip("ABCDEFGHIJKLMN", (10, 20, 16, 16, 11, 58, 11, 11, 11, 11, 11, 11, 11, 14)):
			ws.column_dimensions[bokstav].width = b
		ws.freeze_panes = "A3"


# -----------------------------------------------------------------------------
# Hovedprogram
# -----------------------------------------------------------------------------
def main():
	valg = sys.argv[1] if len(sys.argv) > 1 else VALGT
	if valg in OPPSETT:
		kjor = [valg]
	else:
		# En forsøksmappe: alle oppsettene som bruker den
		kjor = [n for n, o in OPPSETT.items() if Path(o["mappe"]).resolve() == Path(valg).resolve()]
		if not kjor:
			raise SystemExit(f"'{valg}' er verken et oppsett eller en forsøksmappe i OPPSETT.\n"
				f"Oppsett: {', '.join(OPPSETT)}\n"
				f"Forsøksmapper: {', '.join(sorted({o['mappe'] for o in OPPSETT.values()}))}")
	for navn in kjor:
		o = OPPSETT[navn]
		mangler = [k for k in ("serie", "m2_lat", "m2_lon", "kurs") if o.get(k) is None]
		if not o["flylogger"]:
			mangler.append("flylogger")
		if mangler:
			melding = f"Oppsettet '{navn}' mangler {', '.join(mangler)}. Fyll inn verdiene i OPPSETT øverst i filen."
			if len(kjor) == 1:
				raise SystemExit(melding)
			print(f"HOPPER OVER: {melding}\n")
			continue
		kjor_oppsett(navn)


def kjor_oppsett(navn):
	o = OPPSETT[navn]
	ut = Path(RESULTAT_MAPPE) / Path(o["mappe"]).name / navn / KJORING
	if ut.exists():		# samme kjøringsnavn: forrige resultat erstattes
		shutil.rmtree(ut)
	(ut / "data").mkdir(parents=True)
	(ut / "gjennomforinger").mkdir()
	mellomlager = Path(RESULTAT_MAPPE) / ".mellomlagring" / navn
	varianter = {"felt": None, "oppdatert": OPPDATERT[o["oppdatert"]]}
	for T in EKSTRA_BLOKKLENGDER:
		varianter[f"oppdatert_{T:g}s"] = dict(OPPDATERT[o["oppdatert"]], blokk_lengde_s=float(T))
	print(f"=== {o['beskrivelse']} ===\nResultater: {ut}\n")

	logger = les_gps(o)
	brukes, utelatt = finn_opptak(o)

	# Kobling opptak -> flylogg
	opptak, gps_opptak, opptak_tabell = [], {}, []
	for fil, hode in brukes:
		felt = pd.read_csv(fil, comment="#")
		blk = felt[~felt["status"].astype(str).str.startswith("markor")]
		a, b = blk["unix_tid_s"].min() - BLOKK_LENGDE / 2, blk["unix_tid_s"].max() + BLOKK_LENGDE / 2
		logg, dekning = finn_flylogg(a, b, logger)
		gj = hode["gjennomforing"]
		if gj in gps_opptak:	# samme gjennomføring tatt opp flere ganger
			gj = f"{gj} ({fil.stem.split('_')[-1]})"
		rad = dict(gjennomforing=gj, serie=hode["serie"], mappe=str(fil.parent.relative_to(o["mappe"])), fil=fil.name, notat=hode.get("notat", ""),
			start_pi_utc=pd.to_datetime(a, unit="s").strftime("%H:%M:%S"),
			varighet_s=round(b - a, 1), m=float(hode["m"]), n=float(hode["n"]),
			hoyde_over_mik_m=float(hode["hoyde_over_mik_m"]), temperatur=float(hode["temperatur"]),
			felt_fmin=hode["fmin"], felt_fmax=hode["fmax"], felt_stoy_faktor=hode["stoy_faktor"],
			felt_lukke_kontroll=hode["lukke_kontroll"],
			felt_lukke_toleranse_us=hode.get("lukke_toleranse_us", 100.0), felt_program=hode.get("program", ""))
		if logg is None or dekning < 0.9:
			rad.update(flylogg="", tidsforskjell_s=np.nan, gps_dekning=round(dekning, 2),
				merknad="ikke dekket av flyloggene, sjekk tidsforskjellen")
			opptak_tabell.append(rad)
			print(f"  {gj:>6}: HOPPES OVER: {fil.relative_to(o['mappe'])} er ikke dekket av noen flylogg i oppsettet "
				f"({dekning*100:.0f} % dekket). Mangler flyloggen, eller er tidsforskjellen feil?")
			continue
		l = logger[logg]
		rad.update(flylogg=Path(logg).name, tidsforskjell_s=l["tidsforskjell"], gps_dekning=round(dekning, 2),
			start_flylogg_utc=pd.to_datetime(a + l["tidsforskjell"], unit="s").strftime("%H:%M:%S"), merknad="")
		opptak_tabell.append(rad)
		g = l["gps"]
		m = (g["t"] >= a + l["tidsforskjell"]) & (g["t"] <= b + l["tidsforskjell"])
		gg = g[m].copy()
		gg["tid_s"] = gg["t"] - l["tidsforskjell"] - pd.Timestamp(hode["start_utc"]).timestamp()
		gg.insert(0, "gjennomforing", gj)
		gps_opptak[gj] = gg
		opptak.append(dict(gj=gj, fil=fil, hode=hode, felt=felt, gps=g, tidsforskjell=l["tidsforskjell"]))
		print(f"  {gj:>6}: {fil.relative_to(o['mappe'])} (serie {hode['serie']})\n"
			f"          -> {Path(logg).name} (tidsforskjell {l['tidsforskjell']} s)")
	for fil, hode, grunn in utelatt:
		opptak_tabell.append(dict(gjennomforing=hode.get("gjennomforing"), fil=fil.name, notat=hode.get("notat", ""),
			merknad=f"utelatt: {grunn}"))
		print(f"  {hode.get('gjennomforing'):>6}: utelatt ({grunn})")

	# Varianter
	st = None
	alle_blokker, oppsummering, per_gj, etter_fart = {}, [], [], []
	for variant, inn in varianter.items():
		print(f"\n[{variant}]" + ("  slik det ble lagret under testen" if inn is None else
			f"  reanalyse: {inn['fmin']:g}-{inn['fmax']:g} Hz, støyfaktor {inn['stoy_faktor']:g}, "
			f"lukkekontroll {'på ' + format(inn['lukke_toleranse_us'], 'g') + ' µs' if inn['lukke_kontroll'] else 'av'}, "
			f"blokklengde {inn.get('blokk_lengde_s', BLOKK_LENGDE):g} s"))
		if st is None:
			st = last_stewart(STEWART_PROGRAM)
		cache = mellomlager / variant
		cache.mkdir(parents=True, exist_ok=True)
		deler = []
		T = BLOKK_LENGDE if inn is None else float(inn.get("blokk_lengde_s", BLOKK_LENGDE))
		fart_alle = []
		for op in opptak:
			if inn is None:
				blokker = felt_blokker(op, st, cache)
			else:
				blokker = reanalyser(op["fil"], op["hode"], inn, st, cache)
			if blokker is None:
				continue
			d = sammenlign(blokker, op["gps"], op["tidsforskjell"], op["hode"])
			n_g = 0 if d is None else int((d["lukkekontroll"] == "godtatt").sum())
			n_f = 0 if d is None else int((d["lukkekontroll"] == "forkastet").sum())
			print(f"  {op['gj']:>6}: {n_g} godtatt, {n_f} forkastet av lukkekontrollen (med GPS)")
			if d is None or len(d) == 0:	# ingen posisjoner: telles likevel med i dekningen
				d = pd.DataFrame(columns=["gjennomforing", "tid_s", "lukkekontroll", "fart_gps_ms", "dx",
					"dy_ukorrigert", "dy_korrigert", "avvik_ukorrigert", "avvik_korrigert"]).astype(float)
			d["gjennomforing"] = op["gj"]
			deler.append(d)
			bf = blokk_fart(blokker, op["gps"], op["tidsforskjell"], op["gj"])
			fart_alle.append(bf)
			per_gj += med_dekning(statistikk(d, oppsett=navn, variant=variant,
				gjennomforing=op["gj"]), d, bf, T)
		if not deler:
			continue
		alle = pd.concat(deler, ignore_index=True)
		alle_blokker[variant] = alle
		oppsummering += med_dekning(statistikk(alle, oppsett=navn, variant=variant),
			alle, pd.concat(fart_alle, ignore_index=True), T)
		alle.insert(0, "variant", variant)
		alle.insert(0, "oppsett", navn)
		alle.to_csv(ut / "data" / f"blokker_{variant}.csv", index=False, float_format="%.4f")
		etter_fart += fart_og_avstand(alle, oppsett=navn, variant=variant)

	gps_alle = pd.concat(gps_opptak.values(), ignore_index=True) if gps_opptak else pd.DataFrame()
	if len(gps_alle):
		gps_alle["tid_flylogg_utc"] = pd.to_datetime(gps_alle["t"], unit="s").dt.round("ms").dt.strftime("%Y-%m-%d %H:%M:%S.%f").str[:-3]
		gps_alle = gps_alle[["gjennomforing", "tid_flylogg_utc", "tid_s", "x_m", "y_m", "hoyde_m", "fart_ms", "lat", "lon"]]
		gps_alle.to_csv(ut / "data" / "gps_under_opptak.csv", index=False, float_format="%.6f")

	# Excel
	innst = [("Oppsett", navn), ("Beskrivelse", o["beskrivelse"]), ("Kjørt", datetime.now().strftime("%Y-%m-%d %H:%M")),
		("Forsøksmappe", o["mappe"]), ("Serie", o["serie"]),
		("M2 breddegrad", o["m2_lat"]), ("M2 lengdegrad", o["m2_lon"]), ("Kurs M1->M3 [grader]", o["kurs"]),
		("y_retning", o["y_retning"]), ("Korriger lydtid", KORRIGER_LYDTID),
		("Stewart-program (reanalyse)", STEWART_PROGRAM)]
	innst += [(f"Flylogg: {Path(f).name}", f"tidsforskjell {t} s") for f, t in o["flylogger"].items()]
	for v, inn in varianter.items():
		innst.append((f"Variant: {v}", "slik det ble lagret under testen" if inn is None else
			", ".join(f"{k}={val}" for k, val in inn.items())))
	opps, pergj, fart = pd.DataFrame(oppsummering), pd.DataFrame(per_gj), pd.DataFrame(etter_fart)
	# Statistikken som CSV, så den kan plottes senere
	opps.to_csv(ut / "data" / "statistikk_oppsummering.csv", index=False, float_format="%.4f")
	pergj.to_csv(ut / "data" / "statistikk_per_gjennomforing.csv", index=False, float_format="%.4f")
	fart.to_csv(ut / "data" / "statistikk_fart_og_avstand.csv", index=False, float_format="%.4f")
	pd.DataFrame(opptak_tabell).to_csv(ut / "data" / "opptak.csv", index=False)

	# Excel: én fil med oppsummeringen, og én fil per gjennomføring
	excel = ut / "oppsummering.xlsx"
	skriv_bok(excel, o["beskrivelse"] + ": alle gjennomføringene samlet", opps, {
		"Fart og avstand": fart.drop(columns=["oppsett"], errors="ignore"),
		"Opptak": pd.DataFrame(opptak_tabell),
		"Innstillinger": pd.DataFrame(innst, columns=["Innstilling", "Verdi"])}, per_gj=pergj)
	for gj in (dict.fromkeys(pergj["gjennomforing"]) if len(pergj) else []):
		tabeller = {}
		for v, d in alle_blokker.items():
			d = d[d["gjennomforing"] == gj].drop(columns=["oppsett", "variant", "gjennomforing"])
			if len(d):
				tabeller[f"Blokker {v}"] = d
		if len(gps_alle):
			tabeller["GPS under opptak"] = gps_alle[gps_alle["gjennomforing"] == gj].drop(columns=["gjennomforing"])
		skriv_bok(ut / "gjennomforinger" / f"gjennomforing_{gj}.xlsx", f"{o['beskrivelse']}: gjennomføring {gj}",
			pergj[pergj["gjennomforing"] == gj], tabeller)

	# Oppsummering i terminalen
	pd.set_option("display.width", 200)
	print("\nAlle gjennomføringer samlet (avvik i meter):")
	vis = pd.DataFrame(oppsummering)
	if len(vis):
		print(vis[["variant", "utvalg", "y", "antall", "snitt_dx", "snitt_dy", "snitt_avvik", "median_avvik", "varians_avvik"]]
			.round(2).to_string(index=False))
	skriv_innstillinger(ut, navn, o, varianter, opptak_tabell)
	skriv_oversikt()
	print(f"\nSkrev {ut}/\n      {Path(RESULTAT_MAPPE) / 'oversikt.xlsx'}")


if __name__ == "__main__":
	main()
