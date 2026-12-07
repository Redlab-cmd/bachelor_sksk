"""
Finner GPS-referansen for forsøk 2 og 3: tidsforskjellen mellom Pi-klokka og flyloggene,
kursen på mikrofonlinja og GPS-posisjonen til M2. Med disse kan dronens GPS-posisjon gjøres
om til mikrofonlinjens koordinatsystem (M2 i origo, x langs linja og y ut fra den).

Alt regnes ut fra flyloggene (tid, posisjon, høyde og fart) og Stewart-filene (tiden for
hver blokk og lydnivået på mikrofonene). Ingen verdier er lagt inn for hånd.

Fremgangsmåte
1. Grov tidsforskjell. Flyloggens tid = Pi-tid + tidsforskjell. Lyden er sterkest når
   dronen er nærmest mikrofonene. For hver tidsforskjell fra -900 til +900 s (2 s steg)
   sammenlignes lydnivået med −20·log10(avstanden til dronen), og den med høyest
   korrelasjon velges. M2 er ikke kjent ennå, så her brukes stedet der dronen var da lyden
   var sterkest. Bare tidsforskjeller der flyloggene dekker de fleste blokkene, prøves.
2. Kurs. I hver gjennomføring fløy dronen ut og tilbake. Banen deles i to rette
   strekninger: fra start til vendepunktet (punktet lengst fra start) og fra vendepunktet
   til slutt. I 1.x fløy dronen parallelt med linja, i 2.x rett ut fra den (her legges
   90° til). Kursen er snittet av strekningene, og usikkerheten er standardfeilen.
3. M2. I starten av 2.1 svevde dronen 5 m rett ut fra M2. Posisjonen der den sto stille
   (fart under 0,3 m/s) før den fløy ut, finnes i flyloggen. M2 er punktet 5 m bak dette.
4. Fin tidsforskjell. Som i trinn 1, men med M2 fra trinn 3 og 0,01 s steg rundt den grove
   verdien. Lydens gangtid (avstand/lydfart) trekkes fra. Usikkerheten er standardfeilen
   av tidsforskjellen funnet i hvert opptak for seg (bare opptak der lydnivå og avstand
   henger tydelig sammen, korrelasjon over 0,7).

Bruk: legg fila i mappa som inneholder flyloggene og Stewart-filene (de kan ligge i
undermapper) og kjør
	python finn_referanse.py
Resultatet skrives til skjermen og til referanse_resultater.txt.

Krever numpy og pandas (og matplotlib for figurene).
"""

from pathlib import Path

import numpy as np
import pandas as pd

# INNSTILLINGER

FORSOK_MAPPE = "."
UT_FIL = "referanse_resultater.txt"
LAG_FIGURER = True
FIGUR_MAPPE = "referanse_figurer"

MIK_HOYDE_M = 0.55		# mikrofonene over bakken (GPS-høyden er over startpunktet)
R_JORD = 6371000.0
SVEVEAVSTAND_M = 5.0	# dronen svevde 5 m rett ut fra M2 i starten av 2.1
MIN_STREKNING_M = 10.0	# kortere strekninger brukes ikke til kursen
MIN_KORRELASJON = 0.7	# opptak med svakere sammenheng brukes ikke til usikkerheten

# Flylogger, gruppert etter kontroller. Hver gruppe får sin egen tidsforskjell.
TIDSGRUPPER = {
	"Forsøk 2, 2 m": dict(serie="Forsok2.3_2m", flylogger=[
		"1.1_1.2_1.3_2.1_2.2_Nov-4th-2026-12-19PM-Flight-Airdata.csv",
		"2.3_Nov-4th-2026-12-29PM-Flight-Airdata.csv",
		"2.11_Nov-4th-2026-12-32PM-Flight-Airdata.csv"]),
	"Forsøk 2, 3 m": dict(serie="Forsok2.1_3m", flylogger=[
		"1.1_1.2_1.3_2.1_Nov-4th-2026-12-46PM-Flight-Airdata.csv",
		"2.2_2.3_Nov-4th-2026-01-00PM-Flight-Airdata.csv"]),
	"Forsøk 3, 2 m Mini, kontroller 1": dict(serie="Forsok3.1_2m", flylogger=[
		"1.1_Nov-5th-2026-09-35AM-Flight-Airdata.csv",
		"1.2_Nov-5th-2026-09-45AM-Flight-Airdata.csv",
		"1.3_Nov-5th-2026-09-49AM-Flight-Airdata.csv",
		"1.4_Nov-5th-2026-09-52AM-Flight-Airdata.csv",
		"2.1_Nov-5th-2026-09-55AM-Flight-Airdata.csv",
		"2.3_Nov-5th-2026-09-57AM-Flight-Airdata.csv"]),
	"Forsøk 3, 2 m Mini, kontroller 2": dict(serie="Forsok3.1_2m", flylogger=[
		"2.2_Nov-5th-2026-10-12AM-Flight-Airdata.csv"]),
	"Forsøk 3, 3 m Mini": dict(serie="Forsok3.1_3m", flylogger=[
		"1.1_1.2_1.3_1.4_2.1_Nov-5th-2026-10-38AM-Flight-Airdata.csv",
		"2.2_2.3_Nov-5th-2026-11-04AM-Flight-Airdata.csv",
		"2.3.1_Nov-5th-2026-11-24AM-Flight-Airdata.csv"]),
	"Forsøk 3, Phantom 4": dict(serie="Forsok3.2_2m", flylogger=[
		"1.1_1.2_1.3_1.4_1.5_Nov-5th-2026-12-13PM-Flight-Airdata.csv",
		"2.1_2.1.2__2.3_Nov-5th-2026-12-37PM-Flight-Airdata.csv",
		"2.3_2.1.x_2.1.x2_Nov-5th-2026-12-43PM-Flight-Airdata.csv"]),
}

# Oppsett (serie i Stewart-filene). Hvert oppsett får sin egen kurs.
#   utelat       gjennomføringer som ikke er med i resultatene, og derfor ikke brukt til kursen
#   kurs_utelat  i tillegg ikke brukt til kursen, med grunn
#   m2           hvilken M2-gruppe oppsettet hører til
#   rett_navn    opptak lagret med feil nummer: klokkeslett i filnavnet -> riktig navn
# Alle opptak brukes til tidsforskjellen.
OPPSETT = {
	"Forsok2.3_2m": dict(navn="Forsøk 2, 2 m", m2="Forsøk 2",
		utelat=["2.11"], kurs_utelat={"1.1": "piloten bommet på linja"}, rett_navn={}),
	"Forsok2.1_3m": dict(navn="Forsøk 2, 3 m", m2="Forsøk 2",
		utelat=[], kurs_utelat={"2.1": "dronen drev sidelengs ut fra linja"},
		rett_navn={"124959": "1.3"}),
	"Forsok3.1_2m": dict(navn="Forsøk 3, 2 m Mini", m2="Forsøk 3, Mini",
		utelat=["X.1", "2.x1"], kurs_utelat={}, rett_navn={"095743": "2.3"}),
	"Forsok3.1_3m": dict(navn="Forsøk 3, 3 m Mini", m2="Forsøk 3, Mini",
		utelat=["1.0", "2.3.1"], kurs_utelat={}, rett_navn={}),
	"Forsok3.2_2m": dict(navn="Forsøk 3, Phantom 4", m2="Forsøk 3, Phantom 4",
		utelat=["2.1.2", "2.1.x", "2.1.x2", "1.5"], kurs_utelat={}, rett_navn={"122116": "1.3"}),
}

# M2 fra svevingen i 2.1 i disse oppsettene (snittet hvis flere).
#  - Forsøk 2: bare 2 m. M2 sto på samme sted i 3 m, men der svevde dronen ca. 1,6 m
#    til siden for M2 (se kontrollen nederst i resultatet).
#  - Forsøk 3, Mini: M2 sto på samme sted hele forsøket, bare M1 og M3 ble flyttet.
#  - Phantom 4: egen GPS, som er forskjøvet i forhold til Mini-en.
M2_GRUPPER = {
	"Forsøk 2": ["Forsok2.3_2m"],
	"Forsøk 3, Mini": ["Forsok3.1_2m", "Forsok3.1_3m"],
	"Forsøk 3, Phantom 4": ["Forsok3.2_2m"],
}

HER = Path(__file__).resolve().parent

def sti(p):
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

def les_flylogg(navn):
	"""Airdata-logg -> tid [unix-s], lat, lon, høyde over mikrofonene [m] og fart [m/s]."""
	treff = sorted(sti(FORSOK_MAPPE).rglob(navn))
	if not treff:
		raise SystemExit(f"Fant ikke flyloggen '{navn}'")
	df = pd.read_csv(treff[0], skipinitialspace=True, low_memory=False)
	df.columns = [k.strip() for k in df.columns]
	dato_tid = pd.to_datetime(df["datetime(utc)"])
	ms = pd.to_timedelta(df["time(millisecond)"], unit="ms")
	tid = (dato_tid - ms).max() + ms	# datetime har bare hele sekunder, ms gir 0,1 s
	d = pd.DataFrame({
		"t": (tid - pd.Timestamp("1970-01-01")).dt.total_seconds(),
		"lat": pd.to_numeric(df["latitude"], errors="coerce"),
		"lon": pd.to_numeric(df["longitude"], errors="coerce"),
		"z": pd.to_numeric(df["height_above_takeoff(feet)"], errors="coerce") * 0.3048 - MIK_HOYDE_M,
		"fart": pd.to_numeric(df["speed(mph)"], errors="coerce") * 0.44704,
	})
	d = d.dropna(subset=["lat", "lon"])
	d = d[(d.lat != 0) & (d.lon != 0)].drop_duplicates(subset="t").reset_index(drop=True)
	return {k: d[k].to_numpy() for k in d.columns}

def les_opptak():
	"""Alle Stewart-filene, per serie: tid og lydnivå (snittet av M1, M2 og M3) for hver blokk."""
	ut = {}
	for fil in sorted(sti(FORSOK_MAPPE).rglob("*gjennomforing*.csv")):
		if "resultater" in fil.parts:
			continue
		h = les_hode(fil)
		serie = h.get("serie")
		if serie not in OPPSETT:
			continue
		d = pd.read_csv(fil, comment="#")
		d = d[~d.status.astype(str).str.startswith("markor")]
		if len(d) == 0:
			continue	# tomt opptak
		klokke = fil.stem.split("_")[-1]
		gj = OPPSETT[serie]["rett_navn"].get(klokke, h["gjennomforing"])
		effekt = sum(10 ** (d[f"niva_M{i}_dbfs"].to_numpy(float) / 10) for i in (1, 2, 3)) / 3
		ut.setdefault(serie, []).append(dict(gj=gj, navn=f"{gj} ({klokke})",
			t=d.unix_tid_s.to_numpy(float), niva=10 * np.log10(effekt), c=float(h["lydfart"])))
	return ut

# Koordinater

def til_en(lat, lon, ref):
	"""Lat/lon -> øst og nord [m] fra punktet ref."""
	ost = R_JORD * np.cos(np.radians(ref[0])) * np.sin(np.radians(lon) - np.radians(ref[1]))
	nord = R_JORD * np.sin(np.radians(lat) - np.radians(ref[0]))
	return ost, nord

def fra_en(ost, nord, ref):
	lat = ref[0] + np.degrees(np.arcsin(nord / R_JORD))
	lon = ref[1] + np.degrees(np.arcsin(ost / (R_JORD * np.cos(np.radians(ref[0])))))
	return float(lat), float(lon)

def peiling(ost, nord):
	"""Retning [grader fra nord, med klokka]."""
	return np.degrees(np.arctan2(ost, nord)) % 360

# Tidsforskjell

def dekket(o, l, dt):
	"""Hvilke blokker i opptaket flyloggen dekker med denne tidsforskjellen."""
	t = o["t"] + dt
	return (t > l["t"][0] + 2) & (t < l["t"][-1])

def logg_for(o, logger, dt):
	"""Flyloggen som dekker minst halve opptaket."""
	for l in logger:
		if dekket(o, l, dt).mean() >= 0.5:
			return l
	return None

def nivaa_og_avstand(opptak, logger, m2, dt):
	"""Lydnivå og −20·log10(avstand fra M2 til dronen) for alle blokker flyloggene dekker."""
	avst, niva = [], []
	for o in opptak:
		for l in logger:
			ok = dekket(o, l, dt)
			if ok.sum() < 10:
				continue
			ost, nord = til_en(l["lat"], l["lon"], m2)
			t = o["t"][ok] + dt
			t_ut = t
			for _ in range(2):	# lyden som kom fram ved t, ble sendt ut avstand/lydfart tidligere
				r = np.sqrt(np.interp(t_ut, l["t"], ost) ** 2 + np.interp(t_ut, l["t"], nord) ** 2
					+ np.interp(t_ut, l["t"], l["z"]) ** 2)
				t_ut = t - r / o["c"]
			avst.append(-20 * np.log10(np.maximum(r, 1.0)))
			niva.append(o["niva"][ok])
	if not avst:
		return np.array([]), np.array([])
	return np.concatenate(avst), np.concatenate(niva)

def korrelasjon(opptak, logger, m2, dt):
	a, n = nivaa_og_avstand(opptak, logger, m2, dt)
	return np.corrcoef(a, n)[0, 1] if len(a) > 10 else np.nan

def m2_der_lyden_var_sterkest(opptak, logger, dt):
	"""Grovt anslag for M2: snittposisjonen til dronen i de 5 % sterkeste blokkene."""
	ref = (logger[0]["lat"][0], logger[0]["lon"][0])
	ost, nord, niva = [], [], []
	for o in opptak:
		for l in logger:
			ok = dekket(o, l, dt)
			if ok.sum() >= 10:
				e, n = til_en(l["lat"], l["lon"], ref)
				ost.append(np.interp(o["t"][ok] + dt, l["t"], e))
				nord.append(np.interp(o["t"][ok] + dt, l["t"], n))
				niva.append(o["niva"][ok])
	ost, nord, niva = map(np.concatenate, (ost, nord, niva))
	sterk = niva >= np.quantile(niva, 0.95)
	return fra_en(np.median(ost[sterk]), np.median(nord[sterk]), ref)

def grov_tidsforskjell(opptak, logger):
	dts = np.arange(-900.0, 900.1, 2.0)
	dekning = np.array([sum(dekket(o, l, d).sum() for o in opptak for l in logger) for d in dts])
	r = np.full(len(dts), np.nan)
	for i, d in enumerate(dts):
		if dekning[i] >= 0.8 * dekning.max():	# flyloggene må dekke de fleste blokkene
			r[i] = korrelasjon(opptak, logger, m2_der_lyden_var_sterkest(opptak, logger, d), d)
	i = int(np.nanargmax(r))
	return dts[i], r[i], dts, r

def fin_tidsforskjell(opptak, logger, m2, dt0):
	"""Tidsforskjellen med høyest korrelasjon i dt0 ± 3 s, med 0,01 s steg."""
	dts = np.arange(dt0 - 3, dt0 + 3.005, 0.01)
	r = np.array([korrelasjon(opptak, logger, m2, d) for d in dts])
	i = int(np.nanargmax(r))
	return dts[i], r[i]

# Kurs

def finn_kurs(serie, opptak, grupper, dt):
	"""Kursen fra strekningene ut til vendepunktet og tilbake i 1.x og 2.x."""
	cfg = OPPSETT[serie]
	strekninger = []
	for o in opptak:
		gj = o["gj"]
		if gj[:2] not in ("1.", "2.") or gj in cfg["utelat"] or gj in cfg["kurs_utelat"]:
			continue
		for g in grupper:
			l = logg_for(o, g["logger"], dt[g["navn"]])
			if l is None:
				continue
			ok = (l["t"] >= o["t"][0] + dt[g["navn"]]) & (l["t"] <= o["t"][-1] + dt[g["navn"]])
			ost, nord = til_en(l["lat"][ok], l["lon"][ok], (l["lat"][ok][0], l["lon"][ok][0]))
			snu = int(np.argmax(np.hypot(ost, nord)))	# vendepunktet: lengst fra start
			for a, b, retning in ((0, snu, "ut"), (snu, len(ost) - 1, "tilbake")):
				lengde = np.hypot(ost[b] - ost[a], nord[b] - nord[a])
				if lengde >= MIN_STREKNING_M:
					p = peiling(ost[b] - ost[a], nord[b] - nord[a])
					strekninger.append(dict(opptak=o["navn"], retning=retning, peiling=p, lengde=lengde,
						vinkelrett=gj.startswith("2.")))
			break
	# Utflygingene i 2.x gikk ut på +y-siden, som har peiling kurs − 90. Det gir en første
	# kurs, og bestemmer hvilken vei langs linja som er M1 -> M3.
	ut = [s["peiling"] for s in strekninger if s["vinkelrett"] and s["retning"] == "ut"]
	start = peiling(np.mean(np.sin(np.radians(ut))), np.mean(np.cos(np.radians(ut)))) + 90
	for s in strekninger:
		linje = s["peiling"] + (90 if s["vinkelrett"] else 0)
		# en linje peker begge veier (linje og linje + 180): velg den nærmest start
		s["kurs"] = start + (linje - start + 90) % 180 - 90
	k = np.array([s["kurs"] for s in strekninger])
	sd = float(np.std(k, ddof=1))
	return dict(kurs=float(k.mean() % 360), sd=sd, se=sd / np.sqrt(len(k)), n=len(k), strekninger=strekninger)

# M2

def finn_sveving(serie, opptak, grupper, dt, ref):
	"""Der dronen sto stille (fart under 0,3 m/s) rett før den fløy ut i 2.1."""
	o = next((o for o in opptak if o["gj"] == "2.1"), None)
	for g in grupper:
		l = logg_for(o, g["logger"], dt[g["navn"]]) if o else None
		if l is None:
			continue
		ost, nord = til_en(l["lat"], l["lon"], ref)
		t0 = o["t"][0] + dt[g["navn"]]	# opptaket starter
		i0 = int(np.searchsorted(l["t"], t0))
		# dronen fløy ut: første gang etter opptaksstart den er over 10 m fra der den var da
		bort = (np.hypot(ost - ost[i0], nord - nord[i0]) > 10) & (l["t"] >= t0)
		i_ut = int(np.argmax(bort))
		# gå bakover fra der den fløy ut: finn den siste perioden den sto stille
		slutt = i_ut
		while slutt > 0 and l["fart"][slutt] >= 0.3:
			slutt -= 1
		start = slutt
		while start > 0 and l["fart"][start - 1] < 0.3:
			start -= 1
		stille = np.zeros(len(l["t"]), bool)
		stille[start:slutt + 1] = True
		if stille.sum() < 10 or l["t"][slutt] < t0 - 30:
			return None
		return dict(ost=float(np.median(ost[stille])), nord=float(np.median(nord[stille])),
			sekunder=stille.sum() * 0.1, spredning=float(np.hypot(np.std(ost[stille]), np.std(nord[stille]))))
	return None

def finn_m2(navn, opptak, grupper_for, dt, kurs):
	l0 = grupper_for[M2_GRUPPER[navn][0]][0]["logger"][0]
	ref = (l0["lat"][0], l0["lon"][0])
	punkter = []
	for serie in M2_GRUPPER[navn]:
		s = finn_sveving(serie, opptak[serie], grupper_for[serie], dt, ref)
		if s is None:
			raise SystemExit(f"Fant ikke svevingen i starten av 2.1 for {serie}")
		b = np.radians(kurs[serie]["kurs"])
		# M2 ligger 5 m bak svevepunktet, mot peiling kurs + 90 (motsatt av +y-siden)
		punkter.append(dict(ost=s["ost"] + SVEVEAVSTAND_M * np.cos(b),
			nord=s["nord"] - SVEVEAVSTAND_M * np.sin(b), sveving=s, serie=serie))
	ost = np.mean([p["ost"] for p in punkter])
	nord = np.mean([p["nord"] for p in punkter])
	sprik = np.hypot(punkter[0]["ost"] - punkter[-1]["ost"], punkter[0]["nord"] - punkter[-1]["nord"])
	return dict(m2=fra_en(ost, nord, ref), punkter=punkter, sprik=float(sprik))

# Hovedprogram

def tall(x, des=2):
	return "–" if x is None or not np.isfinite(x) else f"{x:.{des}f}".replace(".", ",")

def main():
	print("Leser flylogger og Stewart-filer ...")
	opptak = les_opptak()
	grupper = [dict(navn=n, serie=g["serie"], logger=[les_flylogg(f) for f in g["flylogger"]])
		for n, g in TIDSGRUPPER.items()]
	grupper_for = {s: [g for g in grupper if g["serie"] == s] for s in OPPSETT}

	print("1. Grov tidsforskjell ...")
	dt, grov = {}, {}
	for g in grupper:
		dt[g["navn"]], r, dts, kurve = grov_tidsforskjell(opptak[g["serie"]], g["logger"])
		grov[g["navn"]] = (dts, kurve)
		print(f"   {g['navn']}: {tall(dt[g['navn']], 0)} s (r = {tall(r, 3)})")

	print("2. Kurs ...")
	kurs = {s: finn_kurs(s, opptak[s], grupper_for[s], dt) for s in OPPSETT}

	print("3. M2 ...")
	m2 = {n: finn_m2(n, opptak, grupper_for, dt, kurs) for n in M2_GRUPPER}

	print("4. Fin tidsforskjell ...")
	fin = {}
	for g in grupper:
		p = m2[OPPSETT[g["serie"]]["m2"]]["m2"]
		d, r = fin_tidsforskjell(opptak[g["serie"]], g["logger"], p, dt[g["navn"]])
		# usikkerhet: tidsforskjellen i hvert opptak for seg
		per_opptak = []
		for o in opptak[g["serie"]]:
			if korrelasjon([o], g["logger"], p, d) > MIN_KORRELASJON:
				per_opptak.append((o["navn"], fin_tidsforskjell([o], g["logger"], p, d)[0]))
		v = np.array([x[1] for x in per_opptak])
		se = np.std(v, ddof=1) / np.sqrt(len(v)) if len(v) > 1 else np.nan
		fin[g["navn"]] = dict(dt=d, r=r, se=se, per_opptak=per_opptak)

	# Rapport
	L = ["GPS-REFERANSE FOR FORSØK 2 OG 3 (finn_referanse.py)", "=" * 70, ""]
	L.append("TIDSFORSKJELL [s]  (flyloggens tid = Pi-tid + tidsforskjell)")
	L.append(f"{'':36s}{'tidsforskjell':>16s}{'r':>7s}")
	for g in grupper:
		f = fin[g["navn"]]
		L.append(f"{g['navn']:36s}{tall(f['dt']):>9s} ± {tall(f['se']):5s}{tall(f['r'], 3):>7s}")
	L.append("  ± er standardfeilen av tidsforskjellen funnet i hvert opptak for seg (opptak med r over")
	L.append(f"  {tall(MIN_KORRELASJON, 1)}). r er korrelasjonen mellom lydnivå og −20·log10(avstand) for alle opptakene.")
	for g in grupper:
		L.append(f"  {g['navn']}: " + ", ".join(f"{n} {tall(v)}" for n, v in fin[g['navn']]["per_opptak"]))
	L.append("")
	L.append("KURS [grader fra nord]  (fra M1 mot M3)")
	L.append(f"{'':26s}{'kurs':>8s}{'sd':>6s}{'se':>6s}{'n':>4s}")
	for s, k in kurs.items():
		L.append(f"{OPPSETT[s]['navn']:26s}{tall(k['kurs'], 1):>8s}{tall(k['sd'], 1):>6s}{tall(k['se'], 1):>6s}"
			f"{k['n']:>4d}")
	L.append("  sd = spredningen mellom strekningene, se = standardfeilen (sd/√n), n = antall strekninger")
	for s, k in kurs.items():
		L.append(f"  {OPPSETT[s]['navn']}:")
		for st in k["strekninger"]:
			L.append(f"    {st['opptak']:15s} {st['retning']:8s} peiling {tall(st['peiling'], 1):>6s}"
				f"  gir kurs {tall(st['kurs'] % 360, 1):>6s}  ({tall(st['lengde'], 1)} m)")
		for gj, grunn in OPPSETT[s]["kurs_utelat"].items():
			L.append(f"    {gj} er ikke brukt: {grunn}")
	L.append("")
	L.append("M2  (5 m rett bak der dronen svevde i starten av 2.1)")
	for n, m in m2.items():
		lat, lon = m["m2"]
		L.append(f"{n}: {lat:.7f}, {lon:.7f}")
		for p in m["punkter"]:
			sv = p["sveving"]
			L.append(f"    fra {OPPSETT[p['serie']]['navn']}: sto stille i {tall(sv['sekunder'], 1)} s, "
				f"spredning {tall(sv['spredning'])} m")
		if len(m["punkter"]) > 1:
			L.append(f"    de to anslagene ligger {tall(m['sprik'])} m fra hverandre")
	L.append("")
	L.append("Kontroll: der dronen svevde i 2.1, i linjekoordinater (bør være x = 0, y = 5) [m]")
	for s in OPPSETT:
		p = m2[OPPSETT[s]["m2"]]["m2"]
		sv = finn_sveving(s, opptak[s], grupper_for[s], dt, p)
		b = np.radians(kurs[s]["kurs"])
		x = sv["ost"] * np.sin(b) + sv["nord"] * np.cos(b)
		y = -sv["ost"] * np.cos(b) + sv["nord"] * np.sin(b)
		L.append(f"  {OPPSETT[s]['navn']}: x = {tall(x)}, y = {tall(y)}")
	L.append("")
	L.append("OPPSUMMERING")
	for s in OPPSETT:
		lat, lon = m2[OPPSETT[s]["m2"]]["m2"]
		tider = ", ".join(f"{g['navn']}: {fin[g['navn']]['dt']:.2f}" for g in grupper_for[s])
		L.append(f"  {s}: m2=({lat:.7f}, {lon:.7f}), kurs={kurs[s]['kurs']:.1f}, tidsforskjell {tider}")

	tekst = "\n".join(L)
	print("\n" + tekst)
	sti(UT_FIL).write_text(tekst + "\n", encoding="utf-8")
	print(f"\nLagret i {sti(UT_FIL)}")
	if LAG_FIGURER:
		lag_figurer(grupper, grov, fin, opptak, m2)

def lag_figurer(grupper, grov, fin, opptak, m2):
	"""Korrelasjonen mot tidsforskjellen, grovt og fint, for hver gruppe."""
	import matplotlib
	matplotlib.use("Agg")
	import matplotlib.pyplot as plt
	mappe = sti(FIGUR_MAPPE)
	mappe.mkdir(exist_ok=True)
	for g in grupper:
		p = m2[OPPSETT[g["serie"]]["m2"]]["m2"]
		d0 = fin[g["navn"]]["dt"]
		fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 4))
		a1.plot(*grov[g["navn"]], lw=1)
		a1.set_xlabel("Tidsforskjell [s]"); a1.set_ylabel("Korrelasjon"); a1.set_title("Grovt (2 s steg)")
		d = np.arange(d0 - 3, d0 + 3, 0.05)
		a2.plot(d, [korrelasjon(opptak[g["serie"]], g["logger"], p, x) for x in d], lw=1)
		a2.axvline(d0, color="k", ls="--", lw=0.8)
		a2.set_xlabel("Tidsforskjell [s]"); a2.set_title(f"Fint: {d0:.2f} s".replace(".", ","))
		fig.suptitle(g["navn"]); fig.tight_layout()
		fig.savefig(mappe / f"tidsforskjell_{g['navn'].replace(', ', '_').replace(' ', '_')}.png", dpi=120)
		plt.close(fig)
	print(f"Figurer lagret i {mappe}")

if __name__ == "__main__":
	main()
