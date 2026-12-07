
"""
Implementering ved bruk av Stewarts teorem, for forsøk 2 (drone i bevegelse)

ENDRINGER fra Stewart_test5.py (etteranalyse 16.11.2026):
	- Nye innstillinger: BLOKK_LENGDE 0.1, FMIN/FMAX 1000-6000 Hz, LUKKE_TOLERANSE_US 100,
	  STOY_FAKTOR 0 (alle blokker analyseres).
	- Flertoppsvalg: GCC-PHAT gir de ANTALL_TOPPER høyeste toppene per par (innenfor
	  fysisk grense). Kombinasjonen (dt12, dt32, dt13) velges etter TOPP_VALG:
		"min_lukke"       : minst |dt12 - dt32 - dt13| av alle kombinasjoner
		"hovedtopp_forst" : høyeste topper hvis de går opp, ellers bytte i maks MAKS_BYTT par
	  ANTALL_TOPPER = 1 gir nøyaktig samme oppførsel som Stewart_test5.py.
	- Behandlingen av én blokk er flyttet til behandle_blokk(), som brukes både i sanntid
	  og av kjor_fra_wav(), som spiller av en lagret WAV-fil blokk for blokk som om den kom
	  fra lydkortet.
	- sounddevice/soundfile er valgfrie ved import (trengs bare i sanntid / for WAV-lagring).
	- To nye kolonner: topp_rang (valgt topp i par 1-2, 3-2, 1-3; 1 = høyeste) og
	  hovedtopp_lukkefeil_us.

Posisjonerer ved bruk av 3 mikrofoner, GCC-PHAT og Stewarts teorem

Mikrofoner på en linje, M2 trenger ikke stå midt mellom de to yttergående
mikrofonene
	M1 = (-m, 0, 0), M2 = (0, 0, 0), M3 = (n, 0, 0)

Sammenheng med figur ABC, med et punkt X på BC fra notater
B = M1, X = M2, C = M3, A = dronen
m = BX, n = XC, a = m + n
c_side = AB = r1, b = AC = r3, p = AX = d

Hva som skjer:
Opptak fra 3 mikrofoner -> GCC-PHAT (tidsforskjeller) -> lukkekontroll -> Stewart -> (x, y, z)

Forsøk 2 (slik programmet er laget for å brukes):
	1. Sjekk klokka på Pi-en HVER GANG den er skrudd på. Tidsstemplene skal
	   sammenlignes med dronens logg, så klokka må stemme.
	   - Pi-en husker ikke tiden når den er avslått (uten RTC-batteri), og
	     starter derfor på feil tid hvis den ikke har internett.
	   - Koble til hotspot på mobilen (med mobildata) og vent ca. 1 minutt.
	     Pi-en stiller da klokka selv.
	   - Kjør "timedatectl" i terminalen: det skal stå
	     "System clock synchronized: yes".
	   - Sammenlign klokka programmet skriver ut ved oppstart med mobilen.
	   Når klokka er stilt, holder den seg presis nok resten av dagen selv uten
	   hotspot, så lenge Pi-en ikke skrus av. Skrus den av: gjør dette på nytt.
	2. Sett M og N under innstillinger, og start programmet (stille i 2 s).
	3. Skriv inn gjennomføring (f.eks. 1.1) og dronens høyde over mikrofonene
	   i feltene nederst i vinduet (trykk Enter i feltet).
	4. Trykk mellomrom (eller "Start opptak") når dronen starter.
	5. Trykk P (eller "Markør") hver gang dronen passerer et punkt.
	6. Trykk mellomrom igjen for å stoppe. Opptaket stopper IKKE av seg selv.
	7. Skriv inn neste gjennomføring, trykk mellomrom. Gjenta.
	8. Ny mikrofonavstand: flytt M1 og M3 (la M2 stå), endre M og N,
	   start programmet på nytt. Bruk samme SERIE_NAVN, så havner alt
	   i samme oversikt.xlsx (samme dag).

Tid i filene:
	tidsstempel_utc	: klokkeslett (UTC) midt i blokken, fra da lydkortet leverte
			  den (ikke fra når beregningen var ferdig)
	unix_tid_s	: samme tidspunkt som sekunder siden 1970 (enkelt å regne med)
	tid_s		: sekunder siden opptaket startet

Høyde (h = dronens høyde over mikrofonene):
	Med tre mikrofoner på en linje gir Stewart d (3D-avstand fra M2), x (langs
	mikrofonlinja) og rho = sqrt(y² + z²) (avstand fra mikrofonlinja).
	d og x påvirkes ikke av høyden. Programmet plotter rho som y (antar z = 0).
	Med kjent h er den horisontale avstanden y_korr = sqrt(rho² - h²), og
	hoydefeil_y = y - y_korr. Er rho < h, passer målingen ikke med høyden
	(y_korr blir tom, og blokken telles som "under_hoyde").

Begreper i filene (status for hver blokk):
	blokk		: 0,2 s lyd, ett deteksjonsforsøk
	ikke_detektert	: lyden i frekvensbåndet var under støygrensen
	detektert	: lyden i frekvensbåndet var over støygrensen. Er da en av:
	  gyldig	: Stewart ga en gyldig posisjon
	  ugyldig	: Stewart ga ingen gyldig posisjon (f.eks. kilden nær mikrofonlinja)
	  falsk_topp	: en tidsforskjell var større enn fysisk mulig (refleksjon/støy)
	  inkonsistent	: dt12 - dt32 - dt13 var lenger fra 0 enn LUKKE_TOLERANSE_US,
			  dvs. de tre parene har ikke målt samme lydvei (sannsynlig refleksjon)

Lukkekontroll (Scheuing & Yang, IEEE TASLP 2008, "zero-sum condition"):
	For ekte ankomsttider er (t1 - t2) - (t3 - t2) - (t1 - t3) = 0, dvs.
	dt12 - dt32 - dt13 = 0. Dette gjelder uansett mikrofonplassering, lydfart
	og faste kanalforsinkelser, så toleransen trenger bare dekke
	estimeringsstøy. dt13 måles direkte med GCC-PHAT mellom M1 og M3.
	Lukkefeilen logges for alle detekterte blokker (kolonnen lukkefeil_us),
	så toleransen kan vurderes i etterkant. Kjør gjerne med
	LUKKE_KONTROLL = False først, så får alle blokker posisjon og lukkefeil.

Filen delt i 7 deler

	Del 1 : Geometri
	Del 2 : GCC-PHAT og frekvensbånd
	Del 3 : Løsning basert på Stewart
	Del 4 : Samlet funksjon (opptak inn, posisjon ut)
	Del 5 : Plott i sanntid (posisjon, frekvensspekter, felt og knapper)
	Del 6 : Opptak og oppsummering
	Del 7 : Sanntid fra lydkortet

Med m = n = L blir alt nøyaktig likt som implementasjon ved bruk av Apollonius
"""

import csv
import itertools
import queue
import shutil
import time
from datetime import datetime, timezone
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
try:
	import sounddevice as sd	# Bare nødvendig i sanntid
except (ImportError, OSError):
	sd = None
try:
	import soundfile as sf		# Til WAV-lagring/-lesing
except ImportError:
	sf = None
from matplotlib.widgets import Button, TextBox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# Innstillinger (endres før hver test)

# Mikrofonoppsettet
M = 3.011 		# Målt avstand fra M2 til M1 [m] (BX), alltid positiv
N = 3.013			# Målt avstand fra M2 til M3 [m] (XC), alltid positiv
MIK_KANALER = [0, 1, 2] # Innganger for M1, M2, M3 (0 = inngang 1 på lydkortet)

# Omgivelser
TEMPERATUR = 4.0	# Lufttemperatur [celsius], brukes for å regne ut lydfarten

# Lydkort
DEVICE_NAVN = "UMC1820" # Del av navnet til lydkortet
FS = 48000		# Samplingfrekvensen [Hz]
BLOKK_LENGDE = 0.1	# Lengde på hver analyseblokk [s]  (var 0.2)

# Deteksjon
KALIBRERING_TID = 2.0	# Hvor lenge støynivået måles [s]
STOY_FAKTOR = 0.0	# (var 2.0, 0 = alle blokker analyseres) Grensen for deteksjon = STOY_FAKTOR * støynivået (amplitude)
MEDIAN_ANTALL = 1	# Median over så mange blokker (1 = av, anbefalt under testing)
SOKEVINDU_FAKTOR = 1.2	# GCC-PHAT leter i et vindu 20 % større enn det fysisk mulige
TOPP_GRENSE_FAKTOR = 1.02	# Tidsforskjell over 102 % av fysisk grense = falsk topp
KLIPP_NIVA = 0.99	# Samples over dette (av fullt utslag 1.0) regnes som klipping
DOD_MIK_DB = 10.0	# Advarsel hvis en mikrofon er så mange dB svakere enn de andre

# Lukkekontroll (forkaster blokker der de tre tidsforskjellene ikke henger sammen)
LUKKE_KONTROLL = True		# True = forkast inkonsistente blokker, False = bare logg lukkefeilen
LUKKE_TOLERANSE_US = 100.0	# (var 1000 i denne fila, 100 i forsøk 2) Største tillatte |dt12 - dt32 - dt13| [us] (100 us = ca. 3,4 cm gangforskjell)

# Flertoppsvalg (nytt)
ANTALL_TOPPER = 3	# Antall GCC-PHAT-topper per par som vurderes (1 = som Stewart_test5)
TOPP_VALG = "hovedtopp_forst"	# "hovedtopp_forst" (anbefalt) eller "min_lukke"
MAKS_BYTT = 1		# Bare for "hovedtopp_forst": hvor mange par som kan bytte topp

# Frekvensbånd dronen letes etter i [Hz]. None = ingen grense
FMIN = 1000.0		# Laveste frekvens som brukes (var 150)
FMAX = 6000.0		# Høyeste frekvens som brukes (var 10000)

# Plott
PLOT_X_MAKS = 22.0	# Posisjonsplottet viser x fra -PLOT_X_MAKS til PLOT_X_MAKS [m]
PLOT_Y_MAKS = 105.0	# Posisjonsplottet viser y fra 0 til PLOT_Y_MAKS [m]
SPOR_LENGDE = 300	# Antall tidligere posisjoner som vises som spor (300 blokker = 1 min)
SPEKTER_NFFT = 2048	# FFT-Lengde for spekteret (større = finere frekvensoppløsning)

# Opptak
SERIE_NAVN = "Forsok2.1_3m"	# Mappenavn sammen med datoen. Samme navn for alle mikrofonavstandene
START_GJENNOMFORING = "1.1"	# Det som står i feltet "gjennomføring" når programmet starter
START_HOYDE = 0.0	# Dronens høyde over mikrofonene [m] når programmet starter
OPPTAK_MAPPE = "opptak"	# Mappe filene lagres i (lages automatisk)
LAGRE_LYD = True	# Lagre råopptaket som WAV i tillegg til posisjonene
EXCEL_BARE_GYLDIGE = True	# True = Data-arket i Excel har bare blokker med posisjon (CSV har alle)
MIN_LEDIG_GB = 1.0	# Starter ikke opptak hvis det er mindre ledig plass enn dette

# Del 1 : Geometri

C = 343.0	# Standard lydfart [m/s] ved ca 20 grader celsius (brukes når c ikke oppgis)

def speed_of_sound(temp_c):
	"""Lydfart i luft som funksjon av temperatur."""
	return 331.3 + 0.606 * temp_c

def linear_array_stewart(m, n):
	"""
	Tre mikrofoner på x-aksen, M2 i origo:
		M1 = (-m, 0, 0), M2 = (0, 0, 0), M3 = (n, 0, 0)
	m og n kan være forskjellige.
	Returnerer en (3, 3)-matrise, en rad per mikrofon: (x, y, z).
	"""
	return np.array([
		[-m, 0.0, 0.0],	# M1 (B)
		[0.0, 0.0, 0.0], # M2 (X, referanse)
		[n, 0.0, 0.0],	# M3 (C)
	])

def distances(source, mics):
	"""Avstand fra et punkt (dronen) til hver mikrofon."""
	return np.linalg.norm(mics - np.asarray(source, dtype=float), axis=1)

def true_tdoa(source, mics, ref=1, c=C):
	"""
	Tidsforskjellene t_i - t_ref man SKAL få for en kjent posisjon.
	Brukes ikke i sanntid lenger, men er nyttig i et sammenligningsskript.
	"""
	r = distances(source, mics)
	return (r - r[ref]) / c

def hoyde_korreksjon(rho, h):
	"""
	Horisontal avstand fra mikrofonlinja når dronen er h meter over mikrofonene.

	Stewart gir rho = sqrt(y² + z²), avstanden fra mikrofonlinja. Med z = h er
	y_korr = sqrt(rho² - h²). Returnerer nan hvis rho < h (målingen passer ikke
	med høyden) eller rho mangler.
	"""
	if np.isnan(rho) or rho < h:
		return np.nan
	return float(np.sqrt(rho**2 - h**2))

def utc_tekst(unix_tid):
	"""Unix-tid [s] til tekst i UTC med millisekunder, f.eks. 2026-11-03 14:30:12.345"""
	return datetime.fromtimestamp(unix_tid, timezone.utc).strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]

# Del 2 : GCC-PHAT og frekvensbånd

def frekvensmaske(n, fs, fmin=None, fmax=None):
	"""
	Lager en maske (True/False) for frekvensene i en rfft med lengde n.
	True for frekvenser mellom fmin og fmax, False ellers.
	fmin = None eller fmax = None betyr ingen grense i den retningen.
	"""
	freqs = np.fft.rfftfreq(n, d=1.0 / fs)
	maske = np.ones_like(freqs, dtype=bool)
	if fmin is not None:
		maske &= freqs >= fmin
	if fmax is not None:
		maske &= freqs <= fmax
	return maske

def band_niva(signals, fs, fmin=None, fmax=None):
	"""
	Lydnivå (RMS) for hver mikrofon, bare innenfor frekvensbåndet fmin - fmax.

	signals : array (n_mics, n_samples)
	Returnerer en array med ett nivå per mikrofon.
	"""
	n_samples = signals.shape[-1]
	X = np.fft.rfft(signals, axis=-1)		# Til frekvensdomenet
	X[..., ~frekvensmaske(n_samples, fs, fmin, fmax)] = 0	# Fjern alt utenfor båndet
	filtrert = np.fft.irfft(X, n=n_samples, axis=-1)	# Tilbake til tidsdomenet
	return np.sqrt(np.mean(filtrert ** 2, axis=-1))

def gcc_phat(sig, ref, fs, max_tau=None, interp=16, fmin=None, fmax=None):
	"""
	Estimerer tidsforskjellen tau = t_sig - t_ref mellom to signaler.
	tau > 0 betyr at lyden kom SENERE til 'sig' enn til 'ref'.

	sig, ref	: 1D-arrays med lydsampler fra to mikrofoner
	fs		: samplingfrekvens [Hz]
	max_tau		: største fysisk mulige forsinkelse [s] (avstand mellom mik / c)
	interp		: oppsamplingsfaktor for finere tidsoppløsning
	fmin, fmax	: frekvensbåndet som brukes [Hz]. None = ingen grense.
	"""
	# 1: Lengde på FFT-en, med null padding for å unngå sirkulær korrelasjon
	n_fft = len(sig) + len(ref)

	# 2: Fouriertransform av begge signalene
	SIG = np.fft.rfft(sig, n=n_fft)
	REF = np.fft.rfft(ref, n=n_fft)

	# 3: Kryssspektrum
	R = SIG * np.conj(REF)

	# 4: PHAT-vekting: beholder bare fasen
	R /= np.abs(R) + 1e-15

	# 5: Bruk bare frekvensene i båndet fmin-fmax
	R[~frekvensmaske(n_fft, fs, fmin, fmax)] = 0

	# 6: Tilbake til tidsdomenet, med oppsampling

	cc = np.fft.irfft(R, n=interp * n_fft)

	# 7: Bare fysisk mulige forsinkelser, med forsinkelse 0 i midten
	max_shift = interp * n_fft // 2
	if max_tau is not None:
		max_shift = min(int(np.ceil(interp * fs * max_tau)), max_shift)
	cc = np.concatenate((cc[-max_shift:], cc[:max_shift + 1]))

	# 8: Finn toppen
	k = int(np.argmax(cc))

	# 9-10: Parabeltilpasning og omregning til sekunder
	return _topp_til_tau(cc, k, max_shift, interp, fs)

def _topp_til_tau(cc, k, max_shift, interp, fs):
	"""Parabeltilpasning rundt indeks k (sub-sample nøyaktighet), returnerer tau [s]."""
	delta = 0.0
	if 0 < k < len(cc) -1:
		y0, y1, y2 = cc[k - 1], cc[k], cc[k+1]
		denom = y0 - 2 * y1 + y2
		if denom != 0:
			delta = 0.5 * (y0 - y2) / denom
	return ((k - max_shift) + delta) / (interp * fs)

def gcc_phat_topper(sig, ref, fs, max_tau=None, interp=16, fmin=None, fmax=None, antall=3):
	"""
	Som gcc_phat, men returnerer de 'antall' høyeste lokale toppene i søkevinduet,
	høyeste først: liste med (tau [s], høyde). Første element er det gcc_phat gir.
	"""
	n_fft = len(sig) + len(ref)
	R = np.fft.rfft(sig, n=n_fft) * np.conj(np.fft.rfft(ref, n=n_fft))
	R /= np.abs(R) + 1e-15
	R[~frekvensmaske(n_fft, fs, fmin, fmax)] = 0
	cc = np.fft.irfft(R, n=interp * n_fft)
	max_shift = interp * n_fft // 2
	if max_tau is not None:
		max_shift = min(int(np.ceil(interp * fs * max_tau)), max_shift)
	cc = np.concatenate((cc[-max_shift:], cc[:max_shift + 1]))

	k_maks = int(np.argmax(cc))
	# Lokale maksima i det indre av vinduet
	lokale = np.where((cc[1:-1] >= cc[:-2]) & (cc[1:-1] > cc[2:]))[0] + 1
	lokale = [int(k) for k in lokale[np.argsort(-cc[lokale])] if k != k_maks]
	indekser = [k_maks] + lokale[:max(antall - 1, 0)]
	return [(_topp_til_tau(cc, k, max_shift, interp, fs), float(cc[k])) for k in indekser]

def estimate_tdoas(signals, fs, ref=1, max_taus=None, fmin=None, fmax=None):
	"""
	GCC-PHAT mellom hver mikrofon og referansemikrofonen.

	signals		: array (n_mics, n_samples), en rad per mikrofon
	max_taus	: søkevindu [s] for hver mikrofon (eget for hvert par), eller None
	fmin, fmax	: frekvensbåndet som brukes i GCC-PHAT
	Returnerer [t_i - t_ref] for alle mikrofoner (ref plassen er 0)
	For 3 mikrofoner med ref = 1: [t1 - t2, 0, t3 - t2].
	"""
	tdoas = np.zeros(signals.shape[0])
	for i in range(signals.shape[0]):
		if i != ref:
			max_tau = None if max_taus is None else max_taus[i]
			tdoas[i] = gcc_phat(signals[i], signals[ref], fs, max_tau=max_tau, fmin=fmin, fmax=fmax)
	return tdoas

# Del 3: Stewart

def solve_stewart(tdoas, m, n, c=C, eps=1e-12):
	"""Finner dronens posisjon fra to tidsforskjeller med Stewarts teorem.

	tdoas : [t1 - t2, 0, t3 - t2] i sekunder (fra estimate_tdoas med ref = 1)
	m	: avstand fra M2 til M1 [m] (BX)
	n	: avstand fra M2 til M3 [m] (XC)

	Stewart: r3²*m + r1²*n = a(d²+mn), a = m+n
	med r1 = d + delta1 og r3 = d + delta2 faller d² leddene bort, og
	d = (a*m*n - n*delta1² - m*delta2²) / (2(n*delta1 + m*delta2))
	x = (r1² - r3² - m² + n²) / (2a)
	p = sqrt(d² - x²) 		(=sqrt(y² + z²), avstand fra x-aksen)

	Med m = n = L blir dette nøyaktig likt Apollonius teorem
	Med 3 mikrofoner på en linje antar vi z = 0 og y >=0
	"""

	a = m + n
	delta1 = tdoas[0] * c # Delta1 = r1 - d
	delta2 = tdoas[2] * c # Delta2 = r3 - d

	denom = 2.0 * (n * delta1 + m * delta2)
	if abs(denom) < eps:
		return {"valid": False, "reason": "n*delta1 + m*delta2 er omtrent lik 0, avstanden er ubestemt",
			"position": np.full(3, np.nan)}

	d = (a * m * n - n * delta1**2 - m * delta2**2) / denom
	r1 = d + delta1
	r3 = d + delta2

	x = (r1**2 - r3**2 - m**2 + n**2) / (2.0 * a)
	rho_sq = d**2 - x**2
	rho = np.sqrt(max(rho_sq, 0.0))

	return{
		"valid": bool(d > 0 and rho_sq >= -1e-9),
		"position": np.array([x, rho, 0.0]),	# z = 0
		"d": d, "r1": r1, "r3": r3,
		"angle_deg": np.degrees(np.arctan2(rho, x)),
	}

# Del 4: Samlet

def locate_drone(signals, fs, m, n, c=C, fmin=None, fmax=None):
	"""
	Tar inn opptak fra de tre mikrofonene og returnerer dronens posisjon.

	signals		: array (3, n_samples), radene i rekkefølgen M1, M2, M3
	fs		: samplingsfrekvens [Hz]
	m, n		: avstand fra M2 til M1 og fra M2 til M3 [m]
	c		: lydfart [m/s], f.eks. speed_of_sound(temperatur)
	fmin, fmax	: frekvensbåndet som brukes i GCC-PHAT [Hz]. None = ingen grense

	Returnerer samme dict som solve_stewart, pluss de målte
	tidsforskjellene under nøkkelen "tdoas", dt13 under "dt13" og
	lukkefeilen dt12 - dt32 - dt13 under "lukkefeil" (alle i sekunder),
	og flaggene "falsk_topp" og "inkonsistent".
	"""
	#1, sjekker at opptaket har riktig form
	signals = np.asarray(signals, dtype=float)
	if signals.ndim != 2 or signals.shape[0] != 3:
		raise ValueError(
			f"signals må ha formen (3, n_samples), fikk {signals.shape}")

	#2 Fysisk grense for hvert par: lyden kan ikke bruke lengre tid mellom to
	#  mikrofoner enn avstanden mellom dem delt på lydfarten (M1-M2: m/c, M3-M2: n/c)
	grenser = np.array([m / c, 0.0, n / c])
	grense13 = (m + n) / c	# M1-M3

	#3: GCC-PHAT med litt større søkevindu enn grensen (SOKEVINDU_FAKTOR), så en
	#   topp utenfor grensen synes, i stedet for at kanten av vinduet velges.
	#   NYTT: de ANTALL_TOPPER høyeste toppene per par (par 1-2, 3-2 og 1-3)
	par = [(0, 1, grenser[0]), (2, 1, grenser[2]), (0, 2, grense13)]
	kandidater = [gcc_phat_topper(signals[i], signals[j], fs, max_tau=SOKEVINDU_FAKTOR * g,
		fmin=fmin, fmax=fmax, antall=ANTALL_TOPPER) for i, j, g in par]
	hoved = [k[0][0] for k in kandidater]	# Høyeste topp i hvert par (= Stewart_test5)
	tdoas = np.array([hoved[0], 0.0, hoved[1]])
	dt13 = hoved[2]
	ekstra = {"dt13": dt13, "lukkefeil": tdoas[0] - tdoas[2] - dt13,
		"hovedtopp_lukkefeil": tdoas[0] - tdoas[2] - dt13, "topp_rang": "1-1-1"}

	#4: Falsk topp: tidsforskjellen er større enn fysisk mulig (med litt slingringsmonn).
	#   NYTT: topper utenfor grensen fjernes fra kandidatene. Har et par ingen topper
	#   igjen, er blokken falsk topp (med ANTALL_TOPPER = 1 er dette som før)
	grense_par = [TOPP_GRENSE_FAKTOR * g for _, _, g in par]
	kandidater = [[(r, tau) for r, (tau, _) in enumerate(k) if abs(tau) <= gp]
		for k, gp in zip(kandidater, grense_par)]
	if any(len(k) == 0 for k in kandidater):
		return {"valid": False, "falsk_topp": True, "inkonsistent": False, "tdoas": tdoas,
			"reason": "tidsforskjell større enn fysisk mulig (falsk topp)",
			"position": np.full(3, np.nan), **ekstra}

	#4a: NYTT: velg kombinasjon av topper ut fra lukkefeilen dt12 - dt32 - dt13
	tol = LUKKE_TOLERANSE_US * 1e-6
	komb = []
	for (r12, t12), (r32, t32), (r13, t13) in itertools.product(*kandidater):
		feil = t12 - t32 - t13
		bytt = (r12 > 0) + (r32 > 0) + (r13 > 0)
		komb.append((abs(feil), feil, bytt, (r12, r32, r13), t12, t32, t13))
	if TOPP_VALG == "hovedtopp_forst":
		komb = [k for k in komb if k[2] <= MAKS_BYTT]
		komb.sort(key=lambda k: (k[0] > tol, k[2], k[0]))
	else:	# "min_lukke"
		komb.sort(key=lambda k: k[0])
	if not komb:
		# Hovedtoppen var utenfor fysisk grense i flere par enn MAKS_BYTT tillater,
		# så ingen tillatt kombinasjon finnes: behandles som falsk topp (som i Stewart_test5)
		return {"valid": False, "falsk_topp": True, "inkonsistent": False, "tdoas": tdoas,
			"reason": "tidsforskjell større enn fysisk mulig (falsk topp)",
			"position": np.full(3, np.nan), **ekstra}
	_, feil, _, rang, t12, t32, t13 = komb[0]
	tdoas = np.array([t12, 0.0, t32])
	dt13 = t13
	ekstra.update({"dt13": dt13, "lukkefeil": feil,
		"topp_rang": "-".join(str(r + 1) for r in rang)})

	#4b: Lukkekontroll: de tre tidsforskjellene må henge sammen innenfor toleransen
	if LUKKE_KONTROLL and abs(ekstra["lukkefeil"]) * 1e6 > LUKKE_TOLERANSE_US:
		return {"valid": False, "falsk_topp": False, "inkonsistent": True, "tdoas": tdoas,
			"reason": "dt12 - dt32 - dt13 for langt fra 0 (sannsynlig refleksjon)",
			"position": np.full(3, np.nan), **ekstra}

	#5: Stewart: fra tidsforskjeller til posisjon
	result = solve_stewart(tdoas, m, n, c=c)

	#6: Legg ved de målte tidsforskjellene og lukkefeilen
	result["tdoas"] = tdoas
	result["falsk_topp"] = False
	result["inkonsistent"] = False
	result.update(ekstra)
	return result

# Del 5: Plott i sanntid

def retning_fjernfelt(tdoas, m, n, c=C):
	"""
	Retningen til lydkilden, regnet ut uten avstanden d.
	Når kilden er langt unna (sammenlignet med m og n), er
	r1 - r3 = (m + n)*cos(theta) -> theta = arccos((delta1 - delta2) / (m + n))
	Denne er mer robust enn posisjonen fra Stewart langt unna, men har en
	systematisk feil når kilden er nær (sammenlignet med m og n).
	"""
	delta1 = tdoas[0] * c
	delta2 = tdoas[2] * c
	cos_theta = np.clip((delta1 - delta2) / (m + n), -1.0, 1.0)
	return np.degrees(np.arccos(cos_theta))

def spekter(signals, fs, n_fft=SPEKTER_NFFT):
	"""
	Effektspekteret til en blokk i dB, som gjennomsnitt over mikrofonene.

	Bruker Welchs metode: blokken deles i biter på n_fft samples med 50%
	overlapp, hver bit ganges med et Hann-vindu, og |FFT|² midles over
	alle bitene og alle mikrofonene.

	Returnerer (frekvenser [Hz], nivå [dB]).
	"""

	signals = np.atleast_2d(signals)
	n_samples = signals.shape[-1]
	n_fft = min(n_fft, n_samples)
	steg = n_fft // 2
	vindu = np.hanning(n_fft)
	starter = range(0, n_samples - n_fft + 1, steg)

	effekt = np.zeros(n_fft // 2 + 1)
	for s in starter:
		X = np.fft.rfft(signals[:, s:s + n_fft] * vindu, axis=-1)
		effekt += np.mean(np.abs(X) ** 2, axis=0)
	effekt /= len(starter) * np.sum(vindu ** 2)

	freqs = np.fft.rfftfreq(n_fft, d=1.0 / fs)
	return freqs, 10 * np.log10(effekt + 1e-20)

def les_tall(tekst):
	"""Gjør om tekst fra et felt til et tall. Godtar både komma og punktum."""
	return float(tekst.strip().replace(",", "."))

def filnavn_trygg(tekst):
	"""Bytter ut tegn som ikke passer i filnavn med _ (bokstaver, tall, . og - beholdes)."""
	return "".join(t if t.isalnum() or t in ".-" else "_" for t in tekst.strip())

# Matplotlib bruker P til panorering som standard. Her brukes P til markør.
plt.rcParams["keymap.pan"] = [k for k in plt.rcParams["keymap.pan"] if k != "p"]

class Plott:
	"""
	Et vindu med to plott og kontroller nederst:
		øverst: mikrofonene, retningen og posisjonen til dronen (ukorrigert y)
		nederst: frekvensspekteret, med støynivået og søkebåndet
		kontroller: felt for gjennomføring, høyde og notat, opptaksknapp,
			markørknapp og ny støymåling
	"""

	def __init__(self, m, n, opptaker, c=C, fs=48000, fmin=None, fmax=None,
			x_maks=PLOT_X_MAKS, y_maks=PLOT_Y_MAKS):
		self.opptaker = opptaker
		self.m = m
		self.n = n
		self.c = c
		self.x_maks = x_maks
		self.y_maks = y_maks
		self.historikk = []
		self.y_satt = False
		self.ny_stoy = False	# Settes når "Ny støymåling" trykkes, leses av hovedløkka
		self.lukket = False	# Settes når vinduet lukkes, så programmet avslutter ordentlig
		self.kalibrerer = False	# True mens støyen måles (da kan ikke opptak startes)
		self.melding = ""	# Melding til brukeren (feil i feltene osv.)

		plt.ion()	# Interaktiv modus: vinduet oppdateres uten å stoppe programmet
		self.fig, (self.ax, self.ax_spek) = plt.subplots(
			2, 1, figsize=(9, 12), gridspec_kw={"height_ratios": [4, 1.5]})

		# Posisjonsplott. Ulik skala på aksene (100 m lengde mot 44 m bredde)
		ax = self.ax
		ax.set_xlim(-x_maks, x_maks)
		ax.set_ylim(-0.02 * y_maks, y_maks)
		ax.set_aspect("auto")
		ax.set_xlabel("x [m]")
		ax.set_ylabel("y [m] (ukorrigert, z = 0)")
		ax.grid(True, alpha=0.3)

		mik_x = [-m, 0, n]
		ax.plot(mik_x, [0, 0, 0], "ks", markersize=6, label="Mikrofoner")
		for navn, xm in zip(["M1", "M2", "M3"], mik_x):
			ax.annotate(navn, (xm, 0), textcoords="offset points",
				xytext=(0, -12), ha="center", fontsize=8)

		self.retning, = ax.plot([], [], "--", color="tab:orange",
				label="Retning (fjernfelt)")
		self.spor, = ax.plot([], [], "o", color="tab:blue", alpha=0.3,
				markersize=4, label="Tidligere posisjoner")
		self.punkt, = ax.plot([], [], "o", color="tab:red", markersize=8,
				zorder=3, label="Posisjon (Stewart)")
		# Tallene for siste blokk står over plottet (dekker ikke posisjonene)
		#   (som tittel, så tight_layout setter av plass til to linjer)
		self.tekst = ax.set_title("Venter på første blokk\n ", loc="left",
				family="monospace", fontsize=9)
		ax.legend(loc="upper right", fontsize=8, framealpha=0.6)

		# Frekvensspekter
		axs = self.ax_spek
		f_lav, f_hoy = 50, fs / 2
		axs.set_xscale("log")
		axs.set_xlim(f_lav, f_hoy)
		axs.set_xticks([100, 300, 1000, 3000, 10000, 20000])
		axs.set_xticklabels(["100", "300", "1k", "3k", "10k", "20k"])
		axs.set_xlabel("Frekvens [Hz]")
		axs.set_ylabel("Nivå [dB]")
		axs.grid(True, which="both", alpha=0.3)

		# Søkebåndet (FMIN-FMAX) som et grønt felt
		axs.axvspan(fmin if fmin is not None else f_lav,
			fmax if fmax is not None else f_hoy,
			color="tab:green", alpha=0.15, label="Søkebånd")

		self.stoy_linje, = axs.plot([], [], color="gray",
					label="Støy (kalibrering)")
		self.spek_linje, = axs.plot([], [], color="tab:blue", lw=1,
					label="Nåværende blokk")
		axs.legend(loc="upper right")

		self.fig.tight_layout(rect=[0, 0.1, 1, 1]) # Gir plass nederst til kontrollene

		# Felt for gjennomføring, høyde og notat: skriv inn og trykk Enter
		self.boks_gj = TextBox(self.fig.add_axes([0.15, 0.06, 0.10, 0.03]),
			"gjennomføring ", initial=opptaker.gjennomforing)
		self.boks_h = TextBox(self.fig.add_axes([0.43, 0.06, 0.06, 0.03]),
			"høyde over mik [m] ", initial=f"{opptaker.hoyde:g}")
		self.boks_notat = TextBox(self.fig.add_axes([0.56, 0.06, 0.19, 0.03]),
			"notat ", initial="")
		self.bokser = [self.boks_gj, self.boks_h, self.boks_notat]
		for boks in self.bokser:
			boks.on_submit(self.les_felter)

		# Knapper til høyre
		self.knapp = Button(self.fig.add_axes([0.78, 0.065, 0.2, 0.03]), "Start opptak")
		self.knapp.on_clicked(self.veksle_opptak)
		self.markor_knapp = Button(self.fig.add_axes([0.78, 0.03, 0.2, 0.03]), "Markør (P)")
		self.markor_knapp.on_clicked(self.markor)
		self.stoy_knapp = Button(self.fig.add_axes([0.78, 0.0, 0.2, 0.027]), "Ny støymåling")
		self.stoy_knapp.on_clicked(self.be_om_stoymaling)

		# Statuslinje nederst til venstre
		self.opptak_tekst = self.fig.text(0.02, 0.015, "", fontsize=10, weight="bold")

		# Mellomrom starter og stopper opptak, P setter markør (ikke mens du skriver i et felt)
		self.fig.canvas.mpl_connect("key_press_event", self.tast)
		# Lukkes vinduet, stoppes opptaket og filene lagres før programmet avslutter
		self.fig.canvas.mpl_connect("close_event", self.vindu_lukket)

		self.vis_opptak()
		plt.show(block=False)

	def les_felter(self, _=None):
		"""
		Leser gjennomføring, høyde og notat fra feltene. Returnerer True hvis de er gyldige.
		Feltene kan ikke endres mens et opptak går.
		"""
		if self.opptaker.aktiv:
			self.melding = "Feltene kan ikke endres under opptak"
			return False
		gjennomforing = filnavn_trygg(self.boks_gj.text)
		if not gjennomforing:
			self.melding = "Skriv inn gjennomføring, f.eks. 1.1"
			return False
		try:
			h = les_tall(self.boks_h.text)
		except ValueError:
			self.melding = "Høyden må være et tall, f.eks. 5 eller 2,5"
			return False
		if h < 0:
			self.melding = "Høyden over mikrofonene kan ikke være negativ"
			return False
		self.opptaker.gjennomforing = gjennomforing
		self.opptaker.hoyde = h
		self.opptaker.notat = self.boks_notat.text.strip()
		self.melding = ""
		return True

	def oppdater(self, res):
		"""Tegner resultatet fra locate_drone i posisjonsplottet (ukorrigert y)."""
		tdoas = res["tdoas"]
		lukke_us = res.get("lukkefeil", np.nan) * 1e6
		h = self.opptaker.hoyde

		# 1 Retningslinje fra M2, alltid (selv om avstanden er ugyldig)
		theta = retning_fjernfelt(tdoas, self.m, self.n, self.c)
		lengde = 2 * max(self.x_maks, self.y_maks)
		self.retning.set_data([0, lengde * np.cos(np.radians(theta))],
				[0, lengde * np.sin(np.radians(theta))])

		# 2 Posisjon fra Stewart, bare hvis gyldig
		if res["valid"]:
			x, y, _ = res["position"]
			self.punkt.set_data([x], [y])
			self.historikk = (self.historikk + [(x, y)])[-SPOR_LENGDE:]
			hx, hy = zip(*self.historikk)
			self.spor.set_data(hx, hy)
			y_korr = hoyde_korreksjon(y, h)
			korr = "rho < h" if np.isnan(y_korr) else f"{y_korr:6.2f} m"
			status = "gyldig" + (" (utenfor plottet)"
				if abs(x) > self.x_maks or y > self.y_maks else "")
			linje1 = (f"x = {x:6.2f} m   y = {y:6.2f} m   y_korr = {korr} (h = {h:g} m)"
				f"   d = {res['d']:6.2f} m")
			vinkel = f"{res['angle_deg']:5.1f}°"
		else:
			self.punkt.set_data([], [])
			if res.get("falsk_topp"):
				status = "falsk topp"
			elif res.get("inkonsistent"):
				status = "inkonsistent"
			else:
				status = "ugyldig"
			linje1 = "x = -   y = -   y_korr = -   d = -"
			vinkel = "-"

		# 3 Tekst over plottet: posisjon på første linje, vinkler og kvalitet på andre
		self.tekst.set_text(
			f"{linje1}\n"
			f"vinkel = {vinkel}   fjernfelt = {theta:5.1f}°   "
			f"lukke = {lukke_us:6.1f} us (tol {LUKKE_TOLERANSE_US:g})   {status}")

		self.tegn()

	def sett_stoyspekter(self, freqs, db):
		"""Tegner støyspekteret fra kalibreringen og setter y-aksen ut fra det."""
		self.stoy_linje.set_data(freqs[1:], db[1:]) # Hopper over 0 Hz (logaritmisk akse)
		self.ax_spek.set_ylim(db[1:].min() - 10, db[1:].max() + 50)
		self.y_satt = True

	def oppdater_spekter(self, freqs, db):
		"""Oppdaterer spekteret til nåværende blokk, Tegnes ved neste tegn()."""
		self.spek_linje.set_data(freqs[1:], db[1:])

		lav, hoy = self.ax_spek.get_ylim()
		if not self.y_satt:
			self.ax_spek.set_ylim(db[1:].min() - 10, db[1:].max() + 30)
			self.y_satt = True
		elif db[1:].max() > hoy:
			# Utvid y-aksen oppover hvis lyden blir sterkere enn plass til
			self.ax_spek.set_ylim(lav, db[1:].max() + 5)

	def veksle_opptak(self, event=None):
		"""Kalles når knappen klikkes eller mellomrom trykkes."""
		if not self.opptaker.aktiv:
			if self.kalibrerer:
				self.melding = "Vent til støymålingen er ferdig"
				self.tegn()
				return
			# Les feltene rett før start, så det som står der blir brukt
			if not self.les_felter():
				print(f"\nKan ikke starte opptak: {self.melding}\n")
				self.tegn()
				return
			self.historikk = []
			self.spor.set_data([], [])
		self.opptaker.veksle()
		self.tegn()

	def be_om_stoymaling(self, event=None):
		"""Kalles når "Ny støymåling" klikkes. Selve målingen gjøres i hovedløkka."""
		if self.opptaker.aktiv:
			self.melding = "Stopp opptaket før ny støymåling"
		else:
			self.ny_stoy = True
			self.melding = "Ny støymåling: slå av lydkilden og vær stille"
		self.tegn()

	def markor(self, event=None):
		"""Kalles når P trykkes eller "Markør" klikkes: logger tidspunktet (f.eks. dronen ved et punkt)."""
		if not self.opptaker.aktiv:
			self.melding = "Markør kan bare settes under opptak"
		else:
			self.opptaker.skriv_markor(time.time())
		self.tegn()

	def vindu_lukket(self, event=None):
		"""Kalles når vinduet lukkes. Hovedløkka avslutter og lagrer filene."""
		self.lukket = True

	def tast(self, event):
		if any(boks.capturekeystrokes for boks in self.bokser):
			return	# Brukeren skriver i et felt
		if event.key == " ":
			self.veksle_opptak()
		elif event.key in ("p", "P"):
			self.markor()

	def vis_opptak(self):
		"""Viser tydelig om opptaket går: rød tekst, rød bakgrunn og knappetekst."""
		o = self.opptaker
		if o.aktiv:
			t = int(o.varighet())
			self.opptak_tekst.set_text(f"REC {t // 60:02d}:{t % 60:02d}   "
				f"gjennomføring {o.gjennomforing}   h = {o.hoyde:g} m   "
				f"markører {len(o.markorer)}\n"
				f"detektert {o.antall_detektert}, gyldige {o.antall_gyldige}, "
				f"inkonsistente {o.antall_inkonsistent}")
			self.opptak_tekst.set_color("red")
			self.fig.patch.set_facecolor("#ffe0e0")
			self.knapp.label.set_text("Stopp opptak")
		else:
			if self.melding:
				self.opptak_tekst.set_text(self.melding)
				self.opptak_tekst.set_color("darkorange")
			else:
				self.opptak_tekst.set_text("Klar. Sjekk gjennomføring og høyde, trykk mellomrom")
				self.opptak_tekst.set_color("gray")
			self.fig.patch.set_facecolor("white")
			self.knapp.label.set_text("Start opptak")

	def tegn(self):
		"""Oppdaterer vinduet. Kalles også når en blokk hoppes over,
		så vinduet ikke fryser."""
		self.vis_opptak()
		self.fig.canvas.draw_idle()
		self.fig.canvas.flush_events()

# Del 6: Opptak og oppsummering

# Kolonnene i CSV-fila og i arket "Data", en rad per blokk.
# tidsstempel_utc / unix_tid_s = midt i blokken, fra da lydkortet leverte den
# tid_s = sekunder siden opptaket startet
# y_m = rho, avstand fra mikrofonlinja (antar z = 0, det som plottes)
# y_korr_m = sqrt(y² - h²), horisontal avstand fra mikrofonlinja med høyden h
# hoydefeil_y_m = y_m - y_korr_m (feilen i y fordi høyden ikke er tatt med)
# d_m = 3D-avstand fra M2 (påvirkes ikke av høyden)
# d_horisontal_m = sqrt(x² + y_korr²), avstand fra M2 langs bakken
# vinkel_fjernfelt_grader = retningen uten avstanden, mer robust langt unna
# lukkefeil_us = dt12 - dt32 - dt13 (skal være nær 0 for en konsistent blokk)
# niva_M*_dbfs = lydnivå i frekvensbåndet per mikrofon (0 dBFS = fullt utslag),
#   for alle blokker, også ikke detekterte. Viser om én mikrofon er skjermet/har vindstøy
# Markører (P) står i CSV-fila som egne rader med status "markor_<nr>"
KOLONNER = ["status", "tidsstempel_utc", "unix_tid_s", "tid_s",
	"x_m", "y_m", "y_korr_m", "hoydefeil_y_m", "d_m", "d_horisontal_m",
	"vinkel_grader", "vinkel_fjernfelt_grader",
	"dt12_us", "dt32_us", "dt13_us", "lukkefeil_us",
	"niva_M1_dbfs", "niva_M2_dbfs", "niva_M3_dbfs",
	"topp_rang", "hovedtopp_lukkefeil_us"]

def min_maks(verdier):
	"""Minste og største verdi, nan hvis lista er tom."""
	if len(verdier) == 0:
		return np.nan, np.nan
	return float(np.min(verdier)), float(np.max(verdier))

def excel_verdi(verdi, desimaler=3):
	"""Tall til Excel: avrundet, og tom celle for nan. Tekst og heltall som de er."""
	if isinstance(verdi, (float, np.floating)):
		return None if np.isnan(verdi) else round(float(verdi), desimaler)
	return verdi

def tilpass_kolonner(ark):
	"""Gjør hver kolonne i et Excel-ark omtrent så bred som innholdet."""
	for kolonne in ark.columns:
		bredde = max(len(str(c.value)) if c.value is not None else 0 for c in kolonne)
		ark.column_dimensions[get_column_letter(kolonne[0].column)].width = min(bredde + 2, 40)

class Opptaker:
	"""
	Holder styr på om vi tar opp, og skriver filene for hvert opptak:
		<mappe>/<navn>.wav	: råopptaket fra M1, M2, M3 (hvis LAGRE_LYD)
		<mappe>/<navn>.csv	: en rad per blokk og markør, innstillingene øverst
		<mappe>/<navn>.xlsx	: oppsummering, data og markører for opptaket
		<mappe>/oversikt.xlsx	: en rad per opptak, for hele serien

	<mappe> = OPPTAK_MAPPE/<dato>_<SERIE_NAVN>
	<navn> = gjennomforing<gjennomføring>_M<M>_N<N>_<klokkeslett>
	"""

	def __init__(self, c):
		self.c = c
		self.aktiv = False
		self.mappe = None
		self.navn = ""
		self.info = {}
		self.lydfil = None
		self.csvfil = None
		self.skriver = None
		self.starttid = 0.0		# time.monotonic() ved start, til klokka i vinduet
		self.start_unix = 0.0		# time.time() ved start, til tid_s
		self.wav_start_utc = ""		# Starten av første blokk i WAV-fila (UTC)

		# Gjennomføring, høyde og notat, settes fra feltene i vinduet
		self.gjennomforing = START_GJENNOMFORING
		self.hoyde = START_HOYDE
		self.notat = ""

		# Støynivå og grense fra siste støymåling, settes av hovedløkka
		self.stoynivaa = np.nan
		self.grense = np.nan
		self.stoy_kanal_dbfs = np.full(3, np.nan)	# Støy per mikrofon [dBFS], fra siste støymåling

		self.nullstill()

	def nullstill(self):
		"""Tømmer tellerne og listene før et nytt opptak."""
		self.antall_blokker = 0		# Alle blokker i opptaket
		self.antall_detektert = 0	# Over støygrensen
		self.antall_gyldige = 0		# Over støygrensen og gyldig posisjon
		self.antall_under_hoyde = 0	# Gyldige, men rho < h (passer ikke med høyden)
		self.ds = []		# Avstand fra M2 for gyldige posisjoner (til minste/største d)
		self.rader = []		# Alle radene, til Excel-fila når opptaket stopper
		self.markorer = []	# (nr, tidsstempel_utc, unix_tid_s, tid_s) for hver markør
		self.antall_falsk_topp = 0	# Detektert, men tidsforskjell større enn fysisk mulig
		self.antall_inkonsistent = 0	# Detektert, men dt12 - dt32 - dt13 for langt fra 0
		self.lukkefeil = []		# Lukkefeil [us] for alle blokker der den ble regnet ut
		self.antall_klippet = 0		# Blokker der minst én mikrofon klippet
		self.antall_hoppet_over = 0	# Blokker som ikke ble analysert fordi Pi-en hang etter
		self.mik_nivaer = []		# Nivå per mikrofon for detekterte blokker

	def varighet(self):
		"""Hvor mange sekunder opptaket har gått (0 hvis ikke opptak)."""
		return time.monotonic() - self.starttid if self.aktiv else 0.0

	def start(self):
		# 1: Mappe for testserien: dato + SERIE_NAVN
		naa = datetime.now()
		self.mappe = Path(OPPTAK_MAPPE) / f"{naa:%Y-%m-%d}_{SERIE_NAVN}"
		self.mappe.mkdir(parents=True, exist_ok=True)

		# 2: Sjekk at det er nok plass
		ledig_gb = shutil.disk_usage(self.mappe).free / 1e9
		if ledig_gb < MIN_LEDIG_GB:
			print(f"\nBare {ledig_gb:.1f} GB ledig, starter ikke opptak. \n")
			return

		# 3: Filnavn: gjennomføring, mikrofonavstand og klokkeslett (overskriver aldri noe)
		self.navn = f"gjennomforing{self.gjennomforing}_M{M:g}_N{N:g}_{naa:%H%M%S}"

		# 4: WAV-fil, 3 kanaler, 24 bit (samme oppløsning som lydkortet)
		if LAGRE_LYD:
			self.lydfil = sf.SoundFile(self.mappe / f"{self.navn}.wav", mode="w",
					samplerate=FS, channels=3, subtype="PCM_24")

		# 5: Innstillinger
		start_unix = time.time()
		self.info = {
			"serie": SERIE_NAVN, "gjennomforing": self.gjennomforing, "notat": self.notat,
			"start": f"{naa:%Y-%m-%d %H:%M:%S}",	# Lokal tid
			"start_utc": utc_tekst(start_unix),
			"hoyde_over_mik_m": self.hoyde,
			"m": M, "n": N, "temperatur": TEMPERATUR, "lydfart": round(self.c, 2),
			"fmin": FMIN, "fmax": FMAX, "stoy_faktor": STOY_FAKTOR,
			"stoynivaa": round(self.stoynivaa, 6), "grense": round(self.grense, 6),
			"lukke_kontroll": LUKKE_KONTROLL, "lukke_toleranse_us": LUKKE_TOLERANSE_US,
			"program": Path(__file__).name,
			"fs": FS, "blokk_lengde": BLOKK_LENGDE, "median_antall": MEDIAN_ANTALL,
			"sokevindu_faktor": SOKEVINDU_FAKTOR, "topp_grense_faktor": TOPP_GRENSE_FAKTOR,
			"antall_topper": ANTALL_TOPPER, "topp_valg": TOPP_VALG, "maks_bytt": MAKS_BYTT,
			# Støy per mikrofon fra siste støymåling [dBFS] (0 dBFS = fullt utslag)
			**{f"stoy_M{i + 1}_dbfs": round(float(v), 1)
				for i, v in enumerate(self.stoy_kanal_dbfs)},
		}

		# 6: CSV-fil: innstillingene øverst (linjer som starter med #), så kolonnene
		self.csvfil = open(self.mappe / f"{self.navn}.csv", "w", newline="", encoding="utf-8")
		for nokkel, verdi in self.info.items():
			self.csvfil.write(f"# {nokkel} = {verdi}\n")
		self.skriver = csv.writer(self.csvfil)
		self.skriver.writerow(KOLONNER)

		# 7: Nullstill tellerne og start klokka
		self.nullstill()
		self.starttid = time.monotonic()
		self.start_unix = start_unix
		self.wav_start_utc = ""
		self.aktiv = True
		print(f"\n=== OPPTAK STARTET: {self.mappe.name}/{self.navn} ===\n")

	def oppsummer(self):
		"""
		Nøkkeltall for opptaket. Alle nøklene er alltid med (nan hvis det
		mangler data), så kolonnene i oversikt.xlsx blir like for alle opptak.
		Ingen sammenligning med fasit (dronen beveger seg). Det gjøres i etterkant.
		"""
		d_min, d_maks = min_maks(self.ds)

		# Nivå per mikrofon (median over detekterte blokker) i dB relativt til den sterkeste
		if self.mik_nivaer:
			niva = np.median(np.array(self.mik_nivaer), axis=0)
			mik_db = 20 * np.log10(niva / niva.max() + 1e-12)
		else:
			mik_db = np.full(3, np.nan)

		# Lukkefeil: median og 95-persentil av |dt12 - dt32 - dt13| over alle
		# detekterte blokker (også forkastede), til å vurdere LUKKE_TOLERANSE_US
		if self.lukkefeil:
			abs_lukke = np.abs(np.array(self.lukkefeil))
			lukke_median = float(np.median(abs_lukke))
			lukke_p95 = float(np.percentile(abs_lukke, 95))
		else:
			lukke_median = lukke_p95 = np.nan

		return {
			"antall_blokker": self.antall_blokker,
			"antall_detektert": self.antall_detektert,
			"antall_gyldige": self.antall_gyldige,
			"antall_under_hoyde": self.antall_under_hoyde,
			"antall_falsk_topp": self.antall_falsk_topp,
			"antall_inkonsistent": self.antall_inkonsistent,
			"antall_klippet": self.antall_klippet,
			"antall_hoppet_over": self.antall_hoppet_over,
			"antall_markorer": len(self.markorer),
			"mik_db": mik_db,
			"d_min_m": d_min,
			"d_maks_m": d_maks,
			"lukkefeil_median_us": lukke_median,
			"lukkefeil_p95_us": lukke_p95,
		}

	def stopp(self):
		if not self.aktiv:
			return
		varighet = self.varighet()
		self.aktiv = False

		# 1: Lukk filene
		if self.lydfil is not None:
			self.lydfil.close()
			self.lydfil = None
		self.csvfil.close()

		# 2: Regn ut nøkkeltallene
		self.info["wav_start_utc"] = self.wav_start_utc	# Start av første blokk i WAV-fila
		oppsummering = self.oppsummer()

		# 3: Excel-fil for dette opptaket, og en rad i oversikt.xlsx.
		#    Feiler lagringen (f.eks. fila er låst), skrives en advarsel i stedet
		#    for at programmet krasjer. WAV og CSV er allerede lagret.
		o = oppsummering
		try:
			self.skriv_excel(varighet, oppsummering)
		except Exception as feil:
			print(f"\nADVARSEL: Kunne ikke lagre {self.navn}.xlsx ({feil}). "
				f"Dataene finnes i CSV-fila.\n")
		rad = {
			"fil": self.navn, "gjennomforing": self.gjennomforing, "notat": self.notat,
			"start": self.info["start"], "start_utc": self.info["start_utc"],
			"varighet_s": round(varighet, 1), "hoyde_over_mik_m": self.hoyde,
			"m": M, "n": N,
			"fmin": FMIN, "fmax": FMAX, "temperatur": TEMPERATUR,
			"blokker": o["antall_blokker"], "detektert": o["antall_detektert"],
			"gyldige": o["antall_gyldige"], "under_hoyde": o["antall_under_hoyde"],
			"falsk_topp": o["antall_falsk_topp"],
			"inkonsistent": o["antall_inkonsistent"],
			"klippet": o["antall_klippet"], "hoppet_over": o["antall_hoppet_over"],
			"markorer": o["antall_markorer"],
			"d_min_m": o["d_min_m"], "d_maks_m": o["d_maks_m"],
			"lukke_kontroll": LUKKE_KONTROLL, "lukke_toleranse_us": LUKKE_TOLERANSE_US,
			"lukkefeil_median_us": o["lukkefeil_median_us"],
			"lukkefeil_p95_us": o["lukkefeil_p95_us"],
			"program": self.info["program"], "fs": FS, "blokk_lengde": BLOKK_LENGDE,
			"median_antall": MEDIAN_ANTALL, "sokevindu_faktor": SOKEVINDU_FAKTOR,
			"topp_grense_faktor": TOPP_GRENSE_FAKTOR,
			"stoy_M1_dbfs": self.info["stoy_M1_dbfs"], "stoy_M2_dbfs": self.info["stoy_M2_dbfs"],
			"stoy_M3_dbfs": self.info["stoy_M3_dbfs"],
		}
		try:
			self.skriv_oversikt_excel(rad)
		except Exception as feil:
			print(f"\nADVARSEL: Kunne ikke oppdatere oversikt.xlsx ({feil}). "
				f"Er den åpen i et annet program? Opptaket er lagret i egne filer.\n")

		# 4: Oppsummering i terminalen
		print("\n=== OPPTAK STOPPET ===")
		print(f"Opptak:      {self.navn}   ({varighet:.1f} s, h = {self.hoyde:g} m)")
		print(f"Blokker:     {o['antall_blokker']}   detektert {o['antall_detektert']}"
			f"   gyldige {o['antall_gyldige']}   falsk topp {o['antall_falsk_topp']}"
			f"   inkonsistent {o['antall_inkonsistent']}")
		print(f"Avstand d:   minste {o['d_min_m']:.2f} m   største {o['d_maks_m']:.2f} m"
			f"   (gyldige blokker)")
		if o["antall_under_hoyde"]:
			print(f"MERK: {o['antall_under_hoyde']} gyldige blokker hadde rho < h "
				f"(passer ikke med høyden {self.hoyde:g} m), y_korr er tom for dem.")
		print(f"Markører:    {o['antall_markorer']}")
		print(f"Lukkefeil:   median {o['lukkefeil_median_us']:.1f} us   "
			f"95 % {o['lukkefeil_p95_us']:.1f} us   "
			f"(toleranse {LUKKE_TOLERANSE_US:g} us, kontroll {'på' if LUKKE_KONTROLL else 'av'})")
		if o["antall_klippet"]:
			print(f"ADVARSEL: {o['antall_klippet']} blokker med klipping. Skru ned gain.")
		if o["antall_hoppet_over"]:
			print(f"ADVARSEL: {o['antall_hoppet_over']} blokker ble ikke analysert "
				f"(Pi-en hang etter). De er med i WAV-fila.")
		svak = [f"M{i + 1}" for i, db in enumerate(o["mik_db"]) if db < -DOD_MIK_DB]
		if svak:
			print(f"ADVARSEL: {', '.join(svak)} er mer enn {DOD_MIK_DB:g} dB svakere enn "
				f"de andre. Sjekk kabel, +48V og gain.")
		print("\nSkriv inn neste gjennomføring (og høyde) og trykk mellomrom.\n")

	def skriv_excel(self, varighet, oppsummering):
		"""Lager <navn>.xlsx med arkene Oppsummering, Data og Markører."""
		wb = Workbook()
		fet = Font(bold=True)

		# Ark 1: oppsummering og innstillinger
		ark = wb.active
		ark.title = "Oppsummering"
		o = oppsummering
		ark.append(["Opptak", self.navn])
		ark.append(["Gjennomføring", self.gjennomforing])
		ark.append(["Start (UTC)", self.info["start_utc"]])
		ark.append(["Varighet [s]", round(varighet, 1)])
		ark.append(["Høyde over mikrofonene [m]", self.hoyde])
		ark.append(["Blokker", self.antall_blokker])
		ark.append(["Detektert", self.antall_detektert])
		ark.append(["  herav gyldige", self.antall_gyldige])
		ark.append(["    herav rho < h (y_korr tom)", self.antall_under_hoyde])
		ark.append(["  herav falsk topp", self.antall_falsk_topp])
		ark.append(["  herav inkonsistent", self.antall_inkonsistent])
		ark.append(["Blokker med klipping", self.antall_klippet])
		ark.append(["Blokker hoppet over", self.antall_hoppet_over])
		ark.append(["Nivå M1 / M2 / M3 [dB rel. sterkeste]"]
			+ [excel_verdi(v, 1) for v in o["mik_db"]])
		ark.append(["|Lukkefeil| median / 95 % [us]",
			excel_verdi(o["lukkefeil_median_us"], 1), excel_verdi(o["lukkefeil_p95_us"], 1)])
		ark.append(["Minste / største d, gyldige blokker [m]",
			excel_verdi(o["d_min_m"], 2), excel_verdi(o["d_maks_m"], 2)])
		ark.append(["Markører", len(self.markorer)])
		ark.append([])
		ark.append(["Innstillinger"])
		ark.cell(row=ark.max_row, column=1).font = fet
		for navn, verdi in self.info.items():
			ark.append([navn, excel_verdi(verdi, 6)])
		tilpass_kolonner(ark)

		# Ark 2: en rad per blokk. Med EXCEL_BARE_GYLDIGE bare blokker med posisjon
		#        (alle blokker står uansett i CSV-fila)
		data = wb.create_sheet("Data")
		data.append(KOLONNER)
		for celle in data[1]:
			celle.font = fet
		for rad in self.rader:
			if EXCEL_BARE_GYLDIGE and rad[0] != "gyldig":
				continue
			data.append([excel_verdi(v, 4) for v in rad])
		data.freeze_panes = "A2"	# Overskriften blir stående når du blar
		tilpass_kolonner(data)

		# Ark 3: markørene (P)
		mark = wb.create_sheet("Markører")
		mark.append(["nr", "tidsstempel_utc", "unix_tid_s", "tid_s"])
		for celle in mark[1]:
			celle.font = fet
		for rad in self.markorer:
			mark.append([excel_verdi(v, 4) for v in rad])
		tilpass_kolonner(mark)

		wb.save(self.mappe / f"{self.navn}.xlsx")

	def skriv_oversikt_excel(self, rad):
		"""
		Legger til en rad i oversikt.xlsx (lager fila første gang).
		Verdiene skrives under riktig overskrift etter navn, og nye
		kolonner legges til bakerst hvis de ikke finnes fra før.
		"""
		fil = self.mappe / "oversikt.xlsx"
		fet = Font(bold=True)
		if fil.exists():
			wb = load_workbook(fil)
			ark = wb.active
			overskrift = [c.value for c in ark[1]]
		else:
			wb = Workbook()
			ark = wb.active
			ark.title = "Oversikt"
			overskrift = []
			ark.freeze_panes = "B2"	# Overskrift og filnavn blir stående

		for nokkel in rad:
			if nokkel not in overskrift:
				overskrift.append(nokkel)
				ark.cell(row=1, column=len(overskrift), value=nokkel).font = fet

		ark.append([excel_verdi(rad.get(nokkel), 6) for nokkel in overskrift])
		tilpass_kolonner(ark)
		wb.save(fil)

	def veksle(self):
		"""Starter opptak hvis det er av, stopper hvis det er på."""
		if self.aktiv:
			self.stopp()
		else:
			self.start()

	def skriv_lyd(self, blokk, t_blokk=None):
		"""
		Skriver de tre mikrofonkanalene i en blokk til WAV-fila.
		t_blokk: unix-tid midt i blokken. Starten av første blokk lagres som wav_start_utc,
		så WAV-fila kan legges på samme tidslinje som dronens logg.
		"""
		if self.aktiv and self.lydfil is not None:
			if not self.wav_start_utc and t_blokk is not None:
				self.wav_start_utc = utc_tekst(t_blokk - BLOKK_LENGDE / 2)
			self.lydfil.write(blokk[:, MIK_KANALER])	#form (n_samples, 3)

	def skriv_markor(self, unix_tid):
		"""Logger en markør (P): nummer og tidspunkt, i CSV-fila og arket Markører."""
		if not self.aktiv:
			return
		nr = len(self.markorer) + 1
		tid = unix_tid - self.start_unix
		rad = (nr, utc_tekst(unix_tid), unix_tid, tid)
		self.markorer.append(rad)
		tomme = [""] * (len(KOLONNER) - 4)
		self.skriver.writerow([f"markor_{nr}", rad[1], f"{unix_tid:.3f}", f"{tid:.2f}"] + tomme)
		self.csvfil.flush()
		print(f"\n*** MARKØR {nr}: {rad[1]} UTC ({tid:.1f} s ut i opptaket) ***\n")

	def skriv_rad(self, status, res=None, mik_niva=None, klippet=False, t_blokk=None):
		"""
		Skriver en rad i CSV-fila og teller blokken.
		status	: "gyldig", "ugyldig", "falsk_topp", "inkonsistent" eller "ikke_detektert"
		res	: resultatet fra Stewart (med tidsforskjellene under "tdoas")
		mik_niva: lydnivå i frekvensbåndet for M1, M2, M3
		klippet	: True hvis minst én mikrofon klippet i blokken
		t_blokk	: unix-tid midt i blokken (fra da lydkortet leverte den)
		"""
		if not self.aktiv:
			return
		self.antall_blokker += 1
		if klippet:
			self.antall_klippet += 1

		x = y = d = vinkel = y_korr = hoydefeil = d_hor = vinkel_ff = np.nan
		dt = res["tdoas"] * 1e6 if res is not None else np.full(3, np.nan)
		dt13 = res.get("dt13", np.nan) * 1e6 if res is not None else np.nan
		lukke = res.get("lukkefeil", np.nan) * 1e6 if res is not None else np.nan
		if not np.isnan(lukke):
			self.lukkefeil.append(lukke)
		if status != "ikke_detektert":
			self.antall_detektert += 1
			if mik_niva is not None:
				self.mik_nivaer.append(mik_niva)
		if status == "falsk_topp":
			self.antall_falsk_topp += 1
		elif status == "inkonsistent":
			self.antall_inkonsistent += 1
		elif status != "ikke_detektert":
			# Gyldig eller ugyldig: tidsforskjellene henger sammen, så retningen er brukbar
			vinkel_ff = retning_fjernfelt(res["tdoas"], M, N, self.c)
		if status == "gyldig":
			x, y, _ = res["position"]	# y = rho (antar z = 0)
			d = res["d"]
			vinkel = res["angle_deg"]
			self.antall_gyldige += 1
			self.ds.append(d)

			# Høydekorreksjon: y_korr = sqrt(y² - h²), d_hor = sqrt(x² + y_korr²)
			y_korr = hoyde_korreksjon(y, self.hoyde)
			if np.isnan(y_korr):
				self.antall_under_hoyde += 1
			hoydefeil = y - y_korr
			d_hor = np.hypot(x, y_korr)

		# Tid: fra lydkortet hvis den finnes, ellers nå
		if t_blokk is None:
			t_blokk = time.time()
		tidsstempel = utc_tekst(t_blokk)
		tid = t_blokk - self.start_unix

		# Nivå per mikrofon i dBFS (nan hvis nivået ikke er målt)
		if mik_niva is not None:
			niva_db = 20 * np.log10(np.asarray(mik_niva, dtype=float) + 1e-12)
		else:
			niva_db = np.full(3, np.nan)

		rang = res.get("topp_rang", "") if res is not None else ""
		hoved_lukke = res.get("hovedtopp_lukkefeil", np.nan) * 1e6 if res is not None else np.nan
		self.rader.append([status, tidsstempel, t_blokk, tid,
			x, y, y_korr, hoydefeil, d, d_hor, vinkel, vinkel_ff,
			dt[0], dt[2], dt13, lukke, niva_db[0], niva_db[1], niva_db[2], rang, hoved_lukke])

		# Unix-tid i ms, posisjoner i mm-oppløsning, vinkler med to desimaler,
		# tidsforskjeller og nivåer med en
		rad = [
			tidsstempel, f"{t_blokk:.3f}", f"{tid:.3f}",
			f"{x:.3f}", f"{y:.3f}", f"{y_korr:.3f}", f"{hoydefeil:.3f}",
			f"{d:.3f}", f"{d_hor:.3f}", f"{vinkel:.2f}", f"{vinkel_ff:.2f}",
			f"{dt[0]:.1f}", f"{dt[2]:.1f}", f"{dt13:.1f}", f"{lukke:.1f}",
			f"{niva_db[0]:.1f}", f"{niva_db[1]:.1f}", f"{niva_db[2]:.1f}",
			rang, f"{hoved_lukke:.1f}",
		]
		self.skriver.writerow([status] + rad)
		self.csvfil.flush()	# Skriv til disk med en gang, så ingenting går tapt ved krasj

# Del 7: Sanntid

def finn_lydkort(navn):
	"""Finner indeksen til lydkortet som har 'navn' i navnet sitt."""
	for i, dev in enumerate(sd.query_devices()):
		if navn in dev["name"] and dev["max_input_channels"] > 0:
			return i, dev
	raise RuntimeError(
			f"Fant ikke lydkort med navn '{navn}' i navnet. "
			f"Kjør 'python3 -m sounddevice' for å se tilgjengelige lydkort.")

def sjekk_innstillinger(m, n, fmin, fmax, fs):
	"""Stopper programmet hvis avstandene eller frekvensbåndet ikke gir mening."""
	if len(MIK_KANALER) != 3 or len(set(MIK_KANALER)) != 3:
		raise ValueError(f"MIK_KANALER må ha tre forskjellige kanaler (er {MIK_KANALER})")
	if m <=0 or n <=0:
		raise ValueError(f"M og N må være større enn 0 (er {m} og {n})")
	if fmin is not None and fmin < 0:
		raise ValueError(f"FMIN kan ikke være negativ (er {fmin})")
	if fmax is not None and fmax > fs / 2:
		raise ValueError(f"FMAX kan ikke være over fs/2 = {fs / 2:.0f} Hz (er {fmax})")
	if fmin is not None and fmax is not None and fmin >= fmax:
		raise ValueError(f"FMIN ({fmin}) må være mindre enn FMAX ({fmax})")
	if START_HOYDE < 0:
		raise ValueError(f"START_HOYDE kan ikke være negativ (er {START_HOYDE})")
	if LUKKE_TOLERANSE_US is None or LUKKE_TOLERANSE_US <= 0:
		raise ValueError(f"LUKKE_TOLERANSE_US må være et positivt antall mikrosekunder (er {LUKKE_TOLERANSE_US})")

def kalibrer_stoy(blokker, plott, n_blokker):
	"""
	Måler støynivået i frekvensbåndet mens det er stille.
	Leser n_blokker, regner ut lydnivået i båndet for hver,
	og bruker medianen som støynivå. Returnerer (støynivå, grense for deteksjon).
	Tegner også støyspekteret i plottet.
	"""
	# Kast blokker som lå i køen fra før, så bare ny lyd brukes
	while not blokker.empty():
		blokker.get_nowait()

	nivaer = []
	nivaer_kanal = []	# Nivå per mikrofon, for å oppdage en død mikrofon
	spektre = []
	while len(nivaer) < n_blokker:
		try:
			blokk, _ = blokker.get(timeout=1.0)
		except queue.Empty:
			print("Ingen lyd mottatt fra lydkortet det siste sekundet")
			plott.tegn()
			continue

		signals = blokk[:, MIK_KANALER].T
		niva_kanal = band_niva(signals, FS, FMIN, FMAX)
		nivaer.append(niva_kanal.max())
		nivaer_kanal.append(niva_kanal)

		freqs, db = spekter(signals, FS)
		spektre.append(db)
		plott.oppdater_spekter(freqs, db)
		plott.tegn()

	# Støyspekteret: medianen for hver frekvens over alle kalibreringsblokkene
	plott.sett_stoyspekter(freqs, np.median(spektre, axis=0))

	stoy = float(np.median(nivaer))
	stoy_kanal = np.median(np.array(nivaer_kanal), axis=0)
	return stoy, STOY_FAKTOR * stoy, stoy_kanal

def mal_stoy(blokker, plott, opptaker):
	"""Måler støyen og lagrer nivå og grense i opptakeren."""
	n_kal = int(np.ceil(KALIBRERING_TID / BLOKK_LENGDE))
	print(f"\nMåler støynivået i {KALIBRERING_TID} s. Lydkilden av, vær stille ...")
	plott.melding = "Måler støy ... vær stille"
	plott.kalibrerer = True
	plott.tegn()
	try:
		stoy, grense, stoy_kanal = kalibrer_stoy(blokker, plott, n_kal)
	finally:
		plott.kalibrerer = False
	opptaker.stoynivaa, opptaker.grense = stoy, grense
	opptaker.stoy_kanal_dbfs = 20 * np.log10(stoy_kanal + 1e-12)	# Lagres i filene for hvert opptak
	plott.melding = ""
	print(f"Støynivå: {stoy:.5f}	Grense for deteksjon: {grense:.5f}")

	# Støynivå per mikrofon. Med lik gain skal de være omtrent like. En mikrofon
	# uten strøm (+48V), med løs kabel eller lav gain er mye svakere enn de andre
	db = 20 * np.log10(stoy_kanal / stoy_kanal.max() + 1e-12)
	print("Støy per mikrofon (dB rel. sterkeste): "
		+ "   ".join(f"M{i + 1} = {v:5.1f}" for i, v in enumerate(db)))
	svak = [f"M{i + 1}" for i, v in enumerate(db) if v < -DOD_MIK_DB]
	if svak:
		print(f"ADVARSEL: {', '.join(svak)} er mer enn {DOD_MIK_DB:g} dB svakere enn de andre. "
			f"Sjekk kabel, +48V og gain før du tar opp.")
		plott.melding = f"Sjekk {', '.join(svak)}: mye svakere enn de andre"
	print()
	print("Sjekk gjennomføring og høyde nederst i vinduet og trykk mellomrom.\n")
	return grense

def kjor_sanntid():
	"""Leser lyd fortløpende og skriver ut posisjonen for hver blokk."""
	sjekk_innstillinger(M, N, FMIN, FMAX, FS)

	device, info = finn_lydkort(DEVICE_NAVN)
	n_kanaler = info["max_input_channels"]
	if max(MIK_KANALER) >= n_kanaler or min(MIK_KANALER) < 0:
		raise ValueError(f"MIK_KANALER {MIK_KANALER} passer ikke med lydkortet, "
			f"som har kanal 0 til {n_kanaler - 1}")
	blokk_samples = int(FS * BLOKK_LENGDE)
	c = speed_of_sound(TEMPERATUR)

	print(f"Lydkort: {info['name']} ({n_kanaler} innganger)")
	print(f"fs = {FS} Hz, blokk = {BLOKK_LENGDE} s, "
		f"m = {M} m, n = {N} m, c = {c:.1f} m/s")
	print(f"Frekvensbånd: {FMIN} - {FMAX} Hz, opptaket stopper bare når du trykker")
	print(f"Lukkekontroll: {'på' if LUKKE_KONTROLL else 'av (bare logging)'}, "
		f"toleranse {LUKKE_TOLERANSE_US:g} us")

	# Klokka brukes til å sammenligne med dronens logg, så den må stemme
	naa = time.time()
	print(f"\nKLOKKA PÅ PI-EN: {datetime.fromtimestamp(naa):%Y-%m-%d %H:%M:%S} lokal tid, "
		f"{utc_tekst(naa)[:-4]} UTC")
	print("Sjekk mot mobilen at den stemmer (synkroniser via nett før testen).\n")
	print("Mellomrom = start/stopp opptak, P = markør. Trykk Ctrl+C for å avslutte. \n")

	blokker = queue.Queue()
	opptaker = Opptaker(c)
	plott = Plott(M, N, opptaker, c, fs=FS, fmin=FMIN, fmax=FMAX)

	def callback(indata, frames, tid_info, status):
		# Kjøres av lydkortet hver gang en ny blokk er klar.
		# Skal være rask, så den bare legger en kopi i køen, sammen med
		# klokkeslettet midt i blokken (blokken er ferdig nå, og startet
		# BLOKK_LENGDE sekunder siden).
		if status:
			print("Lydkort-status:", status)
		t_midt = time.time() - frames / (2 * FS)
		blokker.put((indata.copy(), t_midt))
	try:
		with sd.InputStream(device=device, channels=n_kanaler, samplerate=FS,
			blocksize=blokk_samples, dtype="float32", callback=callback):

			# Mål støynivået før vi begynner å posisjonere
			grense = mal_stoy(blokker, plott, opptaker)

			historikk_tdoa = []	# De siste tidsforskjellene, til medianfilteret

			while True:
				# Vinduet lukket: avslutt (opptaket stoppes og lagres i finally)
				if plott.lukket:
					print("\nVinduet ble lukket, avslutter.")
					break

				# Ny støymåling hvis knappen er trykket (bare når opptak er av)
				if plott.ny_stoy and not opptaker.aktiv:
					plott.ny_stoy = False
					grense = mal_stoy(blokker, plott, opptaker)
					historikk_tdoa = []

				# Vent på neste blokk (timeout gjør at Ctrl+C alltid virker)
				try:
					blokk, t_blokk = blokker.get(timeout=1.0)
				except queue.Empty:
					print("Ingen lyd mottatt fra lydkortet det siste sekundet")
					plott.tegn()
					continue
				opptaker.skriv_lyd(blokk, t_blokk)

				# Hopp over gamle blokker hvis beregningen henger etter,
				# men skriv dem til lydfila først, og tell dem
				while not blokker.empty():
					blokk, t_blokk = blokker.get_nowait()
					opptaker.skriv_lyd(blokk, t_blokk)
					if opptaker.aktiv:
						opptaker.antall_hoppet_over += 1

				# Plukk ut de tre mikrofonkanalene: form (3, n_samples)
				signals = blokk[:, MIK_KANALER].T

				# Frekvensspekteret vises for alle blokker, også de som ikke detekteres
				freqs, db = spekter(signals, FS)
				plott.oppdater_spekter(freqs, db)

				historikk_tdoa = behandle_blokk(signals, t_blokk, opptaker, grense,
					historikk_tdoa, c, plott)
	finally:
		opptaker.stopp()

def behandle_blokk(signals, t_blokk, opptaker, grense, historikk_tdoa, c, plott=None):
	"""
	Behandler én blokk (form (3, n_samples)): klipping, deteksjon, GCC-PHAT,
	falsk topp/lukkekontroll, medianfilter, Stewart og logging.
	Brukes både i sanntid og når en WAV-fil spilles av (plott = None).
	Returnerer oppdatert historikk_tdoa (til medianfilteret).
	"""
	tegn = plott.tegn if plott is not None else (lambda: None)
	oppdater = plott.oppdater if plott is not None else (lambda res: None)

	# Klipping: signalet har nådd fullt utslag på minst én mikrofon.
	# Da blir tidsforskjellene upålitelige, og gain bør skrus ned
	klipp = (np.abs(signals) >= KLIPP_NIVA).sum(axis=1)
	klippet = bool(klipp.any())
	if klippet:
		print("KLIPPING på " + ", ".join(f"M{i + 1}" for i in range(3) if klipp[i])
			+ ". Skru ned gain.")

	# Deteksjon: lyden i frekvensbåndet må være over grensen
	niva_kanal = band_niva(signals, FS, FMIN, FMAX)
	if niva_kanal.max() < grense:
		if opptaker.aktiv:
			print(f"Ikke detektert: nivå {niva_kanal.max():.5f} "
				f"(grense {grense:.5f})")
		opptaker.skriv_rad("ikke_detektert", mik_niva=niva_kanal, klippet=klippet, t_blokk=t_blokk)
		tegn()
		return historikk_tdoa

	res = locate_drone(signals, FS, M, N, c=c, fmin=FMIN, fmax=FMAX)

	# Falsk topp: forkastes, og slippes ikke inn i medianfilteret
	if res["falsk_topp"]:
		dt_us = res["tdoas"] * 1e6
		print(f"Falsk topp (større enn fysisk mulig), forkastet "
			f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
			f"dt13 = {res['dt13'] * 1e6:7.1f} us")
		opptaker.skriv_rad("falsk_topp", res, niva_kanal, klippet, t_blokk)
		oppdater(res)
		return historikk_tdoa

	# Inkonsistent (lukkekontrollen): forkastes, og slippes ikke inn i medianfilteret
	if res["inkonsistent"]:
		dt_us = res["tdoas"] * 1e6
		print(f"Inkonsistent (lukkefeil {res['lukkefeil'] * 1e6:7.1f} us), forkastet "
			f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
			f"dt13 = {res['dt13'] * 1e6:7.1f} us")
		opptaker.skriv_rad("inkonsistent", res, niva_kanal, klippet, t_blokk)
		oppdater(res)
		return historikk_tdoa

	tdoas_ra = res["tdoas"]		# Før medianfilteret
	# dt13 og lukkefeilen gjelder den rå blokken, og tas med videre
	ekstra = {"dt13": res["dt13"], "lukkefeil": res["lukkefeil"],
		"topp_rang": res.get("topp_rang", ""),
		"hovedtopp_lukkefeil": res.get("hovedtopp_lukkefeil", np.nan)}

	# Medianfilter: bruk medianen av de siste tidsforskjellene (1 = av)
	historikk_tdoa = (historikk_tdoa + [tdoas_ra])[-MEDIAN_ANTALL:]
	tdoas_median = np.median(historikk_tdoa, axis=0)
	res = solve_stewart(tdoas_median, M, N, c=c)
	res["tdoas"] = tdoas_median
	res["falsk_topp"] = False
	res["inkonsistent"] = False
	res.update(ekstra)

	dt_us = res["tdoas"] * 1e6
	oppdater(res)

	opptaker.skriv_rad("gyldig" if res["valid"] else "ugyldig", res,
		niva_kanal, klippet, t_blokk)

	if res["valid"]:
		x, y, z = res["position"]
		print(f"x = {x:7.2f} m y = {y:7.2f} m | d = {res['d']:7.2f} m "
			f"vinkel = {res['angle_deg']:6.1f} grader "
			f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
			f"lukke = {res['lukkefeil'] * 1e6:6.1f} us")
	else:
		print(f"Ingen gyldig løsning "
			f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
			f"lukke = {res['lukkefeil'] * 1e6:6.1f} us")
	return historikk_tdoa


# Avspilling: kjør en lagret WAV-fil gjennom programmet som om den kom fra lydkortet

class AvspillingsOpptaker(Opptaker):
	"""Som Opptaker, men tid og navn hentes fra det opprinnelige opptaket, og WAV lagres ikke."""

	def start_avspilling(self, mappe, navn, start_unix, start_lokal):
		self.mappe = Path(mappe)
		self.mappe.mkdir(parents=True, exist_ok=True)
		self.navn = navn
		self.lydfil = None
		self.info = {
			"serie": SERIE_NAVN, "gjennomforing": self.gjennomforing, "notat": self.notat,
			"start": start_lokal, "start_utc": utc_tekst(start_unix),
			"hoyde_over_mik_m": self.hoyde,
			"m": M, "n": N, "temperatur": TEMPERATUR, "lydfart": round(self.c, 2),
			"fmin": FMIN, "fmax": FMAX, "stoy_faktor": STOY_FAKTOR,
			"stoynivaa": round(self.stoynivaa, 6), "grense": round(self.grense, 6),
			"stoynivaa_kilde": getattr(self, "stoy_kilde", ""),
			"lukke_kontroll": LUKKE_KONTROLL, "lukke_toleranse_us": LUKKE_TOLERANSE_US,
			"program": Path(__file__).name + " (avspilling)",
			"fs": FS, "blokk_lengde": BLOKK_LENGDE, "median_antall": MEDIAN_ANTALL,
			"sokevindu_faktor": SOKEVINDU_FAKTOR, "topp_grense_faktor": TOPP_GRENSE_FAKTOR,
			"antall_topper": ANTALL_TOPPER, "topp_valg": TOPP_VALG, "maks_bytt": MAKS_BYTT,
			**{f"stoy_M{i + 1}_dbfs": round(float(v), 1) for i, v in enumerate(self.stoy_kanal_dbfs)},
		}
		self.csvfil = open(self.mappe / f"{self.navn}.csv", "w", newline="", encoding="utf-8")
		for nokkel, verdi in self.info.items():
			self.csvfil.write(f"# {nokkel} = {verdi}\n")
		self.skriver = csv.writer(self.csvfil)
		self.skriver.writerow(KOLONNER)
		self.nullstill()
		self.starttid = time.monotonic()
		self.start_unix = start_unix
		self.wav_start_utc = utc_tekst(start_unix)
		self.aktiv = True

def les_header(csvfil):
	"""Leser innstillingene (linjene som starter med #) fra en CSV-fil fra programmet."""
	info = {}
	with open(csvfil, encoding="utf-8") as fil:
		for linje in fil:
			if not linje.startswith("#"):
				break
			nokkel, _, verdi = linje[1:].partition("=")
			info[nokkel.strip()] = verdi.strip()
	return info

def kjor_fra_wav(wavfil, csvfil, ut_mappe="avspilt", stille=True,
		opptaker_klasse=None, for_stopp=None, gjennomforing=None, notat=None):
	"""
	Spiller av en lagret WAV-fil blokk for blokk gjennom samme behandling som i sanntid
	(behandle_blokk), med innstillingene i denne fila. m, n, høyde, temperatur,
	gjennomføring og starttid hentes fra CSV-fila til det opprinnelige opptaket.
	Tidsstempel for blokk k: start_utc + (k + 0.5) * BLOKK_LENGDE.
	opptaker_klasse: valgfri underklasse av AvspillingsOpptaker.
	gjennomforing, notat: overstyrer feltene fra CSV-fila (f.eks. feil gjennomføring skrevet inn).
	for_stopp: valgfri funksjon(opptaker) som kalles etter siste blokk, før filene lagres.
	Støygrensen: med STOY_FAKTOR = 0 er grensen 0. Ellers brukes stoynivaa fra den
	opprinnelige fila (målt i det opprinnelige frekvensbåndet).
	"""
	global M, N, TEMPERATUR, SERIE_NAVN
	import contextlib, io
	hdr = les_header(csvfil)
	M, N = float(hdr["m"]), float(hdr["n"])
	TEMPERATUR = float(hdr["temperatur"])
	SERIE_NAVN = hdr.get("serie", SERIE_NAVN) + "_avspilt"
	sjekk_innstillinger(M, N, FMIN, FMAX, FS)
	c = speed_of_sound(TEMPERATUR)

	if sf is not None:
		lyd, fs = sf.read(wavfil, dtype="float64", always_2d=True)
	else:
		from scipy.io import wavfile
		fs, lyd = wavfile.read(wavfil)
		lyd = lyd.astype(np.float64) / (2 ** 31 if lyd.dtype == np.int32 else 2 ** 15)
	if fs != FS:
		raise ValueError(f"WAV-fila har fs = {fs}, programmet bruker FS = {FS}")

	opptaker = (opptaker_klasse or AvspillingsOpptaker)(c)
	opptaker.gjennomforing = gjennomforing or hdr["gjennomforing"]	# Kan rettes ved avspilling
	opptaker.hoyde = float(hdr["hoyde_over_mik_m"])
	opptaker.notat = hdr.get("notat", "") if notat is None else notat
	opptaker.stoynivaa = float(hdr["stoynivaa"])
	opptaker.grense = STOY_FAKTOR * opptaker.stoynivaa
	opptaker.stoy_kanal_dbfs = np.array([float(hdr.get(f"stoy_M{i}_dbfs", "nan")) for i in (1, 2, 3)])

	opptaker.stoy_kilde = (f"støymåling i det opprinnelige opptaket ({hdr['fmin']}-{hdr['fmax']} Hz), "
		f"ikke målt på nytt; grense = STOY_FAKTOR * stoynivaa")
	start_unix = datetime.strptime(hdr["start_utc"], "%Y-%m-%d %H:%M:%S.%f").replace(
		tzinfo=timezone.utc).timestamp()
	navn = f"gjennomforing{opptaker.gjennomforing}_M{M:g}_N{N:g}_{hdr['start'][-8:].replace(':', '')}"
	opptaker.start_avspilling(ut_mappe, navn, start_unix, hdr["start"])

	blokk_samples = int(FS * BLOKK_LENGDE)
	historikk_tdoa = []
	utskrift = contextlib.redirect_stdout(io.StringIO()) if stille else contextlib.nullcontext()
	with utskrift:
		for k in range(lyd.shape[0] // blokk_samples):
			signals = lyd[k * blokk_samples:(k + 1) * blokk_samples, :3].T
			t_blokk = start_unix + (k + 0.5) * BLOKK_LENGDE
			historikk_tdoa = behandle_blokk(signals, t_blokk, opptaker, opptaker.grense,
				historikk_tdoa, c, plott=None)
		if for_stopp is not None:
			for_stopp(opptaker)	# F.eks. sammenligning med GPS før filene lukkes
		opptaker.stopp()
	return opptaker.mappe / f"{opptaker.navn}.csv"

if __name__ == "__main__":
	import sys
	if len(sys.argv) >= 4 and sys.argv[1] == "--avspill":
		# python3 Stewart_flertopp.py --avspill <wav> <csv fra opptaket> [utmappe]
		ut = kjor_fra_wav(sys.argv[2], sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else "avspilt")
		print(f"Skrev {ut}")
		sys.exit(0)
	try:
		kjor_sanntid()
	except KeyboardInterrupt:
		print("\nStoppet.")

