#!/usr/bin/env python3
"""
Reanalyse av forsøk 2

Spiller av WAV-filene fra forsøket gjennom samme program som ble brukt live
(Stewart_flertopp.py = Stewart_test5.py + toppvalget "hovedtopp først, maks ett bytte"),
blokk for blokk som om lyden kom fra lydkortet, med innstillingene under.
Hver gjennomføring lagres som i forsøket (CSV + Excel + oversikt.xlsx), og
posisjonene sammenlignes med dronens GPS-logg (fasit).

Bruk:
	1. Legg denne fila i samme mappe som Stewart_flertopp.py.
	2. Sjekk OPPTAK_MAPPE, FLYLOGG_MAPPE og UT_MAPPE under INNSTILLINGER.
	3. Kjør:  python3 reanalyse_forsok2.py
	   Kontroll av avspillingen (valgfritt):  python3 reanalyse_forsok2.py --kontroll
	   Da kjøres opptakene med de OPPRINNELIGE innstillingene fra CSV-fila, og
	   resultatet sammenlignes blokk for blokk med CSV-fila som ble laget live.
	   Kontrollfilene lagres i UT_MAPPE + "_kontroll".

Det som lagres (UT_MAPPE/<navn på undermappa i OPPTAK_MAPPE>/):
	<opptak>.csv, <opptak>.xlsx, oversikt.xlsx : som i forsøket. To ekstra kolonner per blokk:
		topp_rang (valgt topp i par 1-2, 3-2, 1-3; 1 = høyeste, "1-1-1" = hovedtoppene)
		hovedtopp_lukkefeil_us (lukkefeilen hovedtoppene ville gitt)
	  oversikt.xlsx og arket "Oppsummering" får i tillegg avvikene mot GPS.
	<opptak>_mot_gps.csv : alle blokkene med GPS-fasit og avvik
UT_MAPPE/oppsummering_reanalyse.csv og .xlsx : én rad per gjennomføring, alle mapper.
(UT_MAPPE er "reanalyse forsøk 2" i mappa skriptet ligger i, hvis ikke annet er satt.)

Fasit og avvik (bare blokker med status "gyldig"):
	Tidspunkt: GPS-tid = Pi-tid (midt i blokken) + tidsforskjellen for serien.
	  Fra dette trekkes lydens gangtid fra dronen til mikrofonene,
	  slik at fasiten er der dronen var da lyden ble sendt ut. Gangtiden = sqrt(x² + y² + h²) / lydfart,
	  med GPS-x og -y, h = høyden som ble lagt inn i felt og lydfarten fra CSV-headeren.
	  Regnes to ganger, fordi posisjonen avhenger av tidspunktet.
	  GPS-posisjonen interpoleres lineært til dette tidspunktet.
	Flyloggens tid: datetime(utc) har hele sekunder; brøkdelen for første rad finnes fra
	  sekundskiftene mot time(millisecond) (skrives ut ved start, ca. ± 0,1 s).
	Referansen (M2, kurs og tidsforskjell per serie) leses fra resultatfila til
	  finn_referanse.py (REFERANSE_FIL), slik at reanalysen alltid bruker den samme
	  referansen som tabellene og figurene for forsøk 2.
	Koordinater: M2 i origo, x langs linja fra M1 mot M3 (kursen for serien),
	  y rett ut fra linja.
	  z = høyde over takeoff fra flyloggen - MIK_HOYDE_OVER_BAKKEN_M
	  (antar at dronen tok av fra samme bakkenivå som mikrofonene).
	Avstandsavvik = d (akustisk, 3D fra M2) - d (GPS, 3D fra M2)            [m]
	Vinkelavvik   = vinkel (akustisk, atan2(rho, x)) - vinkel (GPS, atan2(rho, x))  [grader]
	  rho = avstand fra mikrofonlinja = sqrt(y² + z²). Begge avvikene er uavhengige av
	  høydeantakelsen i programmet (y_korr brukes ikke).
	Oppsummering per gjennomføring: median av |avvik| og median med fortegn.

Klokkekontroll: for hvert opptak søkes også den forskyvningen der lydnivået best følger
	-20·log10(GPS-avstand). Den brukes IKKE i beregningen, men skrives ut og lagres som
	kontroll (klokke_kontroll_s). Ved parallelle flyginger (1.x) endres avstanden lite,
	så kontrollen blir usikker der (se klokke_kontroll_korr).
"""

import glob
import re
import sys
import shutil
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")	# Ingen vinduer under avspilling
from openpyxl import load_workbook

import Stewart_flertopp as S

HER = Path(__file__).resolve().parent

def sti(p):
	"""Relativ sti regnes fra mappa skriptet ligger i."""
	p = Path(p)
	return p if p.is_absolute() else HER / p

# INNSTILLINGER

# Relative stier regnes fra mappa denne fila ligger i (uansett hvor skriptet startes fra).
# Mappa med opptakene. Skriptet går gjennom alle undermappene (f.eks. 2026-11-04_Forsok2_2m
# og den for 3 m) og kjører alle WAV-filene som har en CSV-fil med samme navn ved siden av seg.
# Resultatene lagres i en undermappe med samme navn under UT_MAPPE.
OPPTAK_MAPPE = "opptak"
FLYLOGG_MAPPE = "Flightlogs"	# Mappe med Airdata-CSV-filene fra dronen (alle flygingene)
UT_MAPPE = "reanalyse forsøk 2"	# Resultatene havner her
OVERSKRIV = True		# True = slett UT_MAPPE før kjøring (ellers stopper skriptet hvis den finnes)

# Programinnstillinger for reanalysen
PROGRAM = {
	"BLOKK_LENGDE": 0.1,		# [s]
	"STOY_FAKTOR": 0.0,		# 0 = alle blokker analyseres
	"FMIN": 1000.0,			# [Hz]
	"FMAX": 6000.0,			# [Hz]
	"LUKKE_KONTROLL": True,
	"LUKKE_TOLERANSE_US": 100.0,	# [us]
	"ANTALL_TOPPER": 3,
	"TOPP_VALG": "hovedtopp_forst",
	"MAKS_BYTT": 1,
	"MEDIAN_ANTALL": 1,		# Som i forsøket (av)
	"SOKEVINDU_FAKTOR": 1.2,	# Som i forsøket
	"TOPP_GRENSE_FAKTOR": 1.02,	# Som i forsøket
}

# Fasit (GPS): resultatfila fra finn_referanse.py. M2, kurs og tidsforskjell for hver serie
# leses fra delen OPPSUMMERING nederst i fila. Relativ sti regnes fra mappa denne fila
# ligger i. Finnes den ikke der, letes det etter en fil med samme navn i undermappene.
REFERANSE_FIL = "referanse_resultater.txt"
R_JORD = 6371000.0		# [m]
MIK_HOYDE_OVER_BAKKEN_M = 0.55	# Mikrofonenes høyde over bakken [m]
KLOKKE_ADVARSEL_S = 0.5		# Advarsel hvis klokkekontrollen avviker mer enn dette [s]

# Retting av gjennomføringsnummer som ble skrevet feil under forsøket.
# Nøkkel = filnavnet uten endelse, verdi = riktig gjennomføring.
GJENNOMFORING_RETTING = {
	# Begge 3 m-opptakene 12:48:21 og 12:49:59 ble lagret som 1.2. Flyloggen viser at
	# dronen fløy parallelt ca. 17 m ut i det første og ca. 31 m ut i det andre,
	# som 1.2 og 1.3 i 2 m-serien. Fjern linja hvis dette ikke stemmer.
	"gjennomforing1.2_M3.011_N3.013_124959": "1.3",
}

# Del 1: Referanse og flylogg (GPS)

REFERANSE = {}	# serie -> dict(m2=(lat, lon), kurs=..., dt=...), fylles av les_referanse()

def les_referanse():
	"""Leser M2, kurs og tidsforskjell for hver serie fra resultatfila til finn_referanse.py.
	Linjene under OPPSUMMERING ser slik ut:
	  Forsok2.3_2m: m2=(60.4649924, 5.4066013), kurs=161.3, tidsforskjell Forsøk 2, 2 m: 271.55"""
	fil = sti(REFERANSE_FIL)
	if not fil.exists():
		treff = sorted(HER.rglob(Path(REFERANSE_FIL).name))
		if not treff:
			sys.exit(f"Fant ikke referansefila {fil}. Kjør finn_referanse.py først, eller sett REFERANSE_FIL.")
		fil = treff[0]
	tekst = fil.read_text(encoding="utf-8")
	if "OPPSUMMERING" not in tekst:
		sys.exit(f"Fant ikke OPPSUMMERING i {fil}")
	monster = re.compile(r"^\s*(\S+): m2=\(([-\d.]+), ([-\d.]+)\), kurs=([-\d.]+), tidsforskjell (.+)$")
	for linje in tekst.split("OPPSUMMERING", 1)[1].splitlines():
		m = monster.match(linje)
		if not m:
			continue
		tider = [float(t) for t in re.findall(r":\s*(-?\d+(?:\.\d+)?)(?=,|$)", m.group(5))]
		REFERANSE[m.group(1)] = dict(m2=(float(m.group(2)), float(m.group(3))),
			kurs=float(m.group(4)), dt=tider)
	if not REFERANSE:
		sys.exit(f"Fant ingen referanseverdier under OPPSUMMERING i {fil}")
	print(f"Referanse fra {fil}:")
	for serie, r in REFERANSE.items():
		print(f"  {serie}: M2 = {r['m2'][0]:.7f}, {r['m2'][1]:.7f}, kurs = {r['kurs']:.1f}, "
			f"tidsforskjell = {', '.join(f'{t:.2f}' for t in r['dt'])} s")
	return fil


def les_flylogg(fil):
	"""
	Leser en Airdata-CSV og regner om til mikrofonkoordinater.
	Returnerer DataFrame med unix-tid t, og x, y (horisontalt), z, rho, d og vinkel.
	"""
	d = pd.read_csv(fil, low_memory=False)
	d.columns = [k.strip() for k in d.columns]
	# Tidspunkt for hver rad: datetime(utc) har bare hele sekunder, mens time(millisecond)
	# teller jevnt. Første rad ligger derfor et sted inne i sitt sekund. Den brøkdelen
	# finnes fra radene der sekundet skifter: starttiden T0 må oppfylle
	# sekund_i <= T0 + ms_i < sekund_i + 1 for alle rader. Midten av intervallet brukes.
	sekund = (pd.to_datetime(d["datetime(utc)"], utc=True)
		- pd.Timestamp("1970-01-01", tz="UTC")).dt.total_seconds().to_numpy()
	ms = ((d["time(millisecond)"] - d["time(millisecond)"].iloc[0]) / 1000.0).to_numpy()
	lav, hoy = np.max(sekund - ms), np.min(sekund + 1.0 - ms)
	t0 = lav
	t = t0 + ms

	g = pd.DataFrame({"t": t, "lat": d["latitude"].to_numpy(float), "lon": d["longitude"].to_numpy(float),
		"z": (d["height_above_takeoff(feet)"] * 0.3048 - MIK_HOYDE_OVER_BAKKEN_M).to_numpy(float)})
	# Rader uten GPS-posisjon (0 eller tom) og rader med samme tid fjernes
	g = g.dropna(subset=["lat", "lon"])
	g = g[(g["lat"] != 0) & (g["lon"] != 0)]
	g = g.drop_duplicates(subset="t").reset_index(drop=True)
	g.attrs["fil"] = Path(fil).name
	g.attrs["startkorreksjon_s"] = round(t0 - sekund[0], 2)	# Første rad = datetime + dette
	g.attrs["startkorreksjon_usikkerhet_s"] = round(abs(hoy - lav) / 2 + 0.05, 2)
	return g

def til_mikrofonkoordinater(g, m2, kurs):
	"""Regner flyloggen om til mikrofonkoordinater med M2 = m2 (lat, lon) i origo, x langs
	linja fra M1 mot M3 (kurs) og y rett ut."""
	lat_m, lon_m = np.radians(m2[0]), np.radians(m2[1])
	ost = R_JORD * np.cos(lat_m) * np.sin(np.radians(g.lon) - lon_m)
	nord = R_JORD * np.sin(np.radians(g.lat) - lat_m)
	b = np.radians(kurs)
	k = pd.DataFrame({"t": g.t, "x": ost * np.sin(b) + nord * np.cos(b),
		"y": -ost * np.cos(b) + nord * np.sin(b), "z": g.z})
	k["rho"] = np.hypot(k.y, k.z)		# |y| brukes, siden systemet ikke kan skille sidene
	k["d"] = np.sqrt(k.x**2 + k.y**2 + k.z**2)
	k["vinkel"] = np.degrees(np.arctan2(k.rho, k.x))
	k.attrs.update(g.attrs)
	return k

def finn_flylogg(flylogger, t_start, t_slutt):
	"""Flyloggen som dekker mest av opptaket (i GPS-tid). Returnerer (logg, andel dekket)."""
	beste, beste_andel = None, 0.0
	for g in flylogger:
		overlapp = min(t_slutt, g.t.iloc[-1]) - max(t_start, g.t.iloc[0])
		andel = max(overlapp, 0.0) / (t_slutt - t_start)
		if andel > beste_andel:
			beste, beste_andel = g, andel
	return beste, beste_andel

def klokkekontroll(df, g, dt0):
	"""
	Forskyvningen (rundt dt0, tidsforskjellen som brukes) der lydnivået best følger
	-20·log10(GPS-avstand). Bare til kontroll. Returnerer (forskyvning [s], korrelasjon).
	"""
	niva = 10 * np.log10(np.mean(10 ** (df[["niva_M1_dbfs", "niva_M2_dbfs", "niva_M3_dbfs"]].to_numpy(float) / 10), axis=1))
	beste = (np.nan, -np.inf)
	for o in np.arange(dt0 - 3.0, dt0 + 3.0001, 0.05):
		avstand = np.interp(df.unix_tid_s + o, g.t, g.d)
		k = np.corrcoef(niva, -20 * np.log10(avstand))[0, 1]
		if k > beste[1]:
			beste = (float(o), float(k))
	return beste

# Del 2: Sammenligning med GPS

def sammenlign_med_gps(opptaker, flylogger, hdr):
	"""
	Kalles etter siste blokk, før filene lagres. Lager <opptak>_mot_gps.csv og
	regner ut oppsummeringen som legges i oversikt.xlsx og Excel-fila.
	"""
	df = pd.DataFrame(opptaker.rader, columns=S.KOLONNER)
	for k in S.KOLONNER[2:]:
		if k != "topp_rang":
			df[k] = pd.to_numeric(df[k], errors="coerce")

	ref = REFERANSE.get(hdr.get("serie"))
	if ref is None:
		sys.exit(f"Fant ikke serien {hdr.get('serie')} i referansefila ({opptaker.navn}.csv)")
	if len(ref["dt"]) != 1:
		sys.exit(f"Serien {hdr['serie']} har {len(ref['dt'])} tidsforskjeller i referansefila, forventet én")
	m2, kurs, dt0 = ref["m2"], ref["kurs"], ref["dt"][0]
	t_gps = df.unix_tid_s + dt0
	g, andel = finn_flylogg(flylogger, t_gps.iloc[0], t_gps.iloc[-1])
	oppsummering = {"flylogg": g.attrs["fil"] if g is not None else "", "flylogg_dekning_pct": round(100 * andel, 1),
		"klokke_forskyvning_s": dt0, "m2_lat": m2[0], "m2_lon": m2[1],
		"kurs_grader": kurs}
	if g is None or andel < 0.99:
		print(f"  ADVARSEL: ingen flylogg dekker hele opptaket (beste dekning {100 * andel:.0f} %)")
	if g is not None:
		g = til_mikrofonkoordinater(g, m2, kurs)
		# Tidspunktet lyden ble sendt ut: GPS-tid da blokka ble tatt opp minus lydens gangtid
		# fra dronen til mikrofonene.
		if "lydfart" not in hdr:
			sys.exit(f"Fant ikke lydfart i headeren til {opptaker.navn}.csv, så gangtiden kan ikke regnes ut.")
		c = float(hdr["lydfart"])
		hh = float(hdr["hoyde_over_mik_m"])
		t_opptak = t_gps.to_numpy(float)
		t_ut = t_opptak.copy()
		for _ in range(2):
			gx, gy = np.interp(t_ut, g.t, g.x), np.interp(t_ut, g.t, g.y)
			t_ut = t_opptak - np.sqrt(gx**2 + gy**2 + hh**2) / c
		# GPS-fasit på tidspunktet lyden ble sendt ut (utenfor loggen: tom)
		# Bare innenfor loggen og med under 1 s mellom GPS-punktene rundt tidspunktet
		gt = g.t.to_numpy()
		i = np.clip(np.searchsorted(gt, t_ut), 1, len(gt) - 1)
		inne = (t_ut >= gt[0]) & (t_ut <= gt[-1]) & (gt[i] - gt[i - 1] < 1.0)
		for k, ny in [("x", "gps_x_m"), ("rho", "gps_y_m"), ("z", "gps_z_m"), ("d", "gps_d_m"),
				("vinkel", "gps_vinkel_grader")]:
			df[ny] = np.where(inne, np.interp(t_ut, g.t, g[k]), np.nan)
		gyldig = df.status == "gyldig"
		df["avstandsavvik_m"] = np.where(gyldig, df.d_m - df.gps_d_m, np.nan)
		df["vinkelavvik_grader"] = np.where(gyldig, df.vinkel_grader - df.gps_vinkel_grader, np.nan)

		a_d = df.avstandsavvik_m.dropna()
		a_v = df.vinkelavvik_grader.dropna()
		kontroll, korr = klokkekontroll(df, g, dt0)
		oppsummering.update({
			"gyldige_med_fasit": int(len(a_d)),
			"median_abs_vinkelavvik_grader": round(float(np.median(np.abs(a_v))), 2) if len(a_v) else np.nan,
			"median_vinkelavvik_grader": round(float(np.median(a_v)), 2) if len(a_v) else np.nan,
			"median_abs_avstandsavvik_m": round(float(np.median(np.abs(a_d))), 2) if len(a_d) else np.nan,
			"median_avstandsavvik_m": round(float(np.median(a_d)), 2) if len(a_d) else np.nan,
			"klokke_kontroll_s": round(kontroll, 2), "klokke_kontroll_korr": round(korr, 2),
		})
		if abs(kontroll - dt0) > KLOKKE_ADVARSEL_S:
			print(f"  MERK: klokkekontrollen ga {kontroll:.2f} s (korrelasjon {korr:.2f}), "
				f"brukt {dt0:.2f} s")
	df.to_csv(opptaker.mappe / f"{opptaker.navn}_mot_gps.csv", index=False, float_format="%.4f")
	opptaker.ekstra = oppsummering
	return oppsummering

class ReanalyseOpptaker(S.AvspillingsOpptaker):
	"""Som opptakeren i programmet, men legger avvikene mot GPS til i oversikt og Excel."""
	ekstra = {}

	def skriv_oversikt_excel(self, rad):
		rad = dict(rad)
		rad.update(self.ekstra)
		super().skriv_oversikt_excel(rad)

	def skriv_excel(self, varighet, oppsummering):
		super().skriv_excel(varighet, oppsummering)
		fil = self.mappe / f"{self.navn}.xlsx"
		wb = load_workbook(fil)
		ark = wb["Oppsummering"]
		ark.append([])
		ark.append(["Sammenligning med GPS (bare gyldige blokker)"])
		for nokkel, verdi in self.ekstra.items():
			ark.append([nokkel, S.excel_verdi(verdi, 3)])
		wb.save(fil)

# Del 3: Kjøring

def finn_opptak(mappe):
	"""Alle (wav, csv)-par i mappa, sortert etter gjennomføring."""
	mappe = sti(mappe)
	if not mappe.is_dir():
		print(f"ADVARSEL: fant ikke mappa {mappe}, hopper over")
		return []
	par = []
	for wav in sorted(Path(mappe).glob("*.wav")):
		csv = wav.with_suffix(".csv")
		if csv.exists():
			par.append((wav, csv))
		else:
			print(f"ADVARSEL: fant ikke {csv.name}, hopper over {wav.name}")
	return sorted(par, key=lambda p: GJENNOMFORING_RETTING.get(p[0].stem, S.les_header(p[1]).get("gjennomforing", "")))

def lydmapper():
	"""Alle undermapper av OPPTAK_MAPPE som inneholder WAV-filer, sortert etter navn."""
	rot = sti(OPPTAK_MAPPE)
	if not rot.is_dir():
		sys.exit(f"Fant ikke opptaksmappa {rot}")
	mapper = sorted(p for p in rot.iterdir() if p.is_dir() and any(p.glob("*.wav")))
	if not mapper:
		sys.exit(f"Fant ingen undermapper med WAV-filer i {rot}")
	return mapper

def sett_innstillinger(innst):
	for nokkel, verdi in innst.items():
		if not hasattr(S, nokkel):
			raise AttributeError(f"Stewart_flertopp har ingen innstilling {nokkel}")
		setattr(S, nokkel, verdi)

def reanalyse():
	ut = sti(UT_MAPPE)
	if ut.exists() and any(ut.iterdir()):
		if not OVERSKRIV:
			sys.exit(f"{ut} finnes og er ikke tom. Sett OVERSKRIV = True eller velg en annen UT_MAPPE.")
		shutil.rmtree(ut)
	les_referanse()
	flylogger = [les_flylogg(f) for f in sorted(sti(FLYLOGG_MAPPE).rglob("*.csv"))]
	if not flylogger:
		sys.exit(f"Fant ingen flylogger i {FLYLOGG_MAPPE}")
	for g in flylogger:
		print(f"Flylogg {g.attrs['fil']}: første rad = datetime(utc) + {g.attrs['startkorreksjon_s']:.2f} s "
			f"(± {g.attrs['startkorreksjon_usikkerhet_s']:.2f} s)")
	print(f"Innstillinger: {PROGRAM}")
	print(f"Resultatene lagres i {ut}")
	print(f"Opptaksmapper: {', '.join(p.name for p in lydmapper())}\n")

	rader = []
	for mappe in lydmapper():
		for wav, csv in finn_opptak(mappe):
			sett_innstillinger(PROGRAM)
			hdr = S.les_header(csv)
			gj = GJENNOMFORING_RETTING.get(wav.stem, hdr["gjennomforing"])
			notat = hdr.get("notat", "")
			if gj != hdr["gjennomforing"]:
				notat = (notat + " " if notat else "") + f"gjennomføring rettet fra {hdr['gjennomforing']} til {gj}"
			print(f"{Path(mappe).name} / gjennomføring {gj} (m = {hdr['m']}, n = {hdr['n']})"
				+ (f"  [rettet fra {hdr['gjennomforing']}]" if gj != hdr["gjennomforing"] else ""))
			resultat = {}
			ut_fil = S.kjor_fra_wav(str(wav), str(csv), str(ut / Path(mappe).name),
				opptaker_klasse=ReanalyseOpptaker,
				for_stopp=lambda o: resultat.update(sammenlign_med_gps(o, flylogger, hdr)),
				gjennomforing=gj, notat=notat)
			o = pd.read_csv(ut_fil, comment="#")
			blokker = len(o)
			gyldige = int((o.status == "gyldig").sum())
			rad = {"mappe": Path(mappe).name, "gjennomforing": gj, "fil": Path(ut_fil).name,
				"m": float(hdr["m"]), "n": float(hdr["n"]), "hoyde_over_mik_m": float(hdr["hoyde_over_mik_m"]),
				"blokker": blokker,
				**{s: int((o.status == s).sum()) for s in ["gyldig", "ugyldig", "inkonsistent", "falsk_topp", "ikke_detektert"]},
				"gyldige_hovedtopper": int(((o.status == "gyldig") & (o.topp_rang == "1-1-1")).sum()),
				"gyldige_etter_bytte": int(((o.status == "gyldig") & (o.topp_rang != "1-1-1")).sum()),
				"gyldige_per_s": round(gyldige / (blokker * S.BLOKK_LENGDE), 2)}
			rad.update(resultat)
			rader.append(rad)
	oppsummering = pd.DataFrame(rader)
	oppsummering.to_csv(ut / "oppsummering_reanalyse.csv", index=False)
	oppsummering.to_excel(ut / "oppsummering_reanalyse.xlsx", index=False)
	print("\n" + oppsummering.to_string(index=False))

# Del 4: Kontroll av avspillingen

def kontroll():
	"""
	Kjører opptakene med de OPPRINNELIGE innstillingene (fra CSV-headeren, én topp) og
	sammenligner blokk for blokk med CSV-fila som ble laget live. Blokker som live-
	programmet hoppet over (Pi-en hang etter) finnes bare i avspillingen, så radene
	pares ut fra lydnivåene (samme blokk = samme nivå på alle tre mikrofoner).
	"""
	ut = sti(UT_MAPPE + "_kontroll")	# Egen mappe, blandes ikke med reanalysen
	if ut.exists():
		shutil.rmtree(ut)
	niva = ["niva_M1_dbfs", "niva_M2_dbfs", "niva_M3_dbfs"]
	for mappe in lydmapper():
		for wav, csv in finn_opptak(mappe):
			hdr = S.les_header(csv)
			sett_innstillinger({
				"BLOKK_LENGDE": float(hdr["blokk_lengde"]), "STOY_FAKTOR": float(hdr["stoy_faktor"]),
				"FMIN": float(hdr["fmin"]), "FMAX": float(hdr["fmax"]),
				"LUKKE_KONTROLL": hdr["lukke_kontroll"] == "True",
				"LUKKE_TOLERANSE_US": float(hdr["lukke_toleranse_us"]),
				"MEDIAN_ANTALL": int(hdr["median_antall"]), "SOKEVINDU_FAKTOR": float(hdr["sokevindu_faktor"]),
				"TOPP_GRENSE_FAKTOR": float(hdr["topp_grense_faktor"]), "ANTALL_TOPPER": 1})
			ny = pd.read_csv(S.kjor_fra_wav(str(wav), str(csv), str(ut / Path(mappe).name)), comment="#")
			gml = pd.read_csv(csv, comment="#")
			gml = gml[~gml.status.str.startswith("markor")].reset_index(drop=True)
			a, b = gml[niva].to_numpy(float), ny[niva].to_numpy(float)
			lik_status, lik_dt, paret, forskyvning = 0, 0, 0, 0
			for i in range(len(gml)):
				# Nivåene har 0,1 dB oppløsning, så nabo-blokker kan få likt nivå. Ved likhet
				# velges blokka nærmest forventet plass (forrige parings forskyvning)
				kand = range(max(0, i + forskyvning - 6), min(len(ny), i + forskyvning + 7))
				j = min(kand, key=lambda j: (round(np.abs(a[i] - b[j]).sum(), 3), abs(j - i - forskyvning)))
				if np.abs(a[i] - b[j]).max() > 0.15:
					continue
				forskyvning = j - i
				paret += 1
				lik_status += gml.status[i] == ny.status[j]
				dt_g = gml.loc[i, ["dt12_us", "dt32_us", "dt13_us"]].to_numpy(float)
				dt_n = ny.loc[j, ["dt12_us", "dt32_us", "dt13_us"]].to_numpy(float)
				lik_dt += bool(np.all(np.isnan(dt_g) & np.isnan(dt_n) | (np.abs(dt_g - dt_n) < 0.2)))
			print(f"{Path(mappe).name} / {GJENNOMFORING_RETTING.get(wav.stem, hdr['gjennomforing'])} ({wav.stem[-6:]}): "
				f"{paret}/{len(gml)} blokker paret, "
				f"lik status {lik_status}/{paret}, like tidsforskjeller (< 0,2 us) {lik_dt}/{paret}")

if __name__ == "__main__":
	if "--kontroll" in sys.argv:
		kontroll()
	else:
		reanalyse()
