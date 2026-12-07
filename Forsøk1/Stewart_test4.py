
"""
Implementering ved bruk av Stewarts teorem, klar for test 1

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

Test 1 (slik programmet er laget for å brukes):
	1. Sett M og N under innstillinger, og start programmet (stille i 2 s).
	2. Skriv inn kildens posisjon (x og y) i feltene nederst i vinduet.
	3. Start lydkilden og trykk mellomrom (eller "Start opptak").
	4. Opptaket stopper av seg selv etter OPPTAK_MAKS_TID sekunder.
	5. Flytt kilden, skriv inn ny posisjon, trykk mellomrom. Gjenta.
	6. Ny mikrofonavstand: flytt M1 og M3 (la M2 stå), endre M og N,
	   start programmet på nytt. Bruk samme SERIE_NAVN, så havner alt
	   i samme oversikt.xlsx (samme dag).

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
	Del 5 : Plott i sanntid (posisjon, frekvensspekter og fasit-felt)
	Del 6 : Opptak og oppsummering
	Del 7 : Sanntid fra lydkortet

Med m = n = L blir alt nøyaktig likt som implementasjon ved bruk av Apollonius
"""

import csv
import queue
import shutil
import time
from datetime import datetime
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import sounddevice as sd
import soundfile as sf
from matplotlib.widgets import Button, TextBox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# Innstillinger (endres før hver test)

# Mikrofonoppsettet
M = 5.012 		# Målt avstand fra M2 til M1 [m] (BX), alltid positiv
N = 5.006			# Målt avstand fra M2 til M3 [m] (XC), alltid positiv
MIK_KANALER = [0, 1, 2] # Innganger for M1, M2, M3 (0 = inngang 1 på lydkortet)

# Omgivelser
TEMPERATUR = 11.0	# Lufttemperatur [celsius], brukes for å regne ut lydfarten

# Lydkort
DEVICE_NAVN = "UMC1820" # Del av navnet til lydkortet
FS = 48000		# Samplingfrekvensen [Hz]
BLOKK_LENGDE = 0.2	# Lengde på hver analyseblokk [s]

# Deteksjon
KALIBRERING_TID = 2.0	# Hvor lenge støynivået måles [s]
STOY_FAKTOR = 3.0	# Grensen for deteksjon = STOY_FAKTOR * støynivået (amplitude)
MEDIAN_ANTALL = 1	# Median over så mange blokker (1 = av, anbefalt under testing)
SOKEVINDU_FAKTOR = 1.2	# GCC-PHAT leter i et vindu 20 % større enn det fysisk mulige
TOPP_GRENSE_FAKTOR = 1.02	# Tidsforskjell over 102 % av fysisk grense = falsk topp
KLIPP_NIVA = 0.99	# Samples over dette (av fullt utslag 1.0) regnes som klipping
DOD_MIK_DB = 10.0	# Advarsel hvis en mikrofon er så mange dB svakere enn de andre

# Lukkekontroll (forkaster blokker der de tre tidsforskjellene ikke henger sammen)
LUKKE_KONTROLL = True		# True = forkast inkonsistente blokker, False = bare logg lukkefeilen
LUKKE_TOLERANSE_US = 100.0	# Største tillatte |dt12 - dt32 - dt13| [us] (100 us = ca. 3,4 cm gangforskjell)

# Frekvensbånd dronen letes etter i [Hz]. None = ingen grense
FMIN = 1000.0		# Laveste frekvens som brukes
FMAX = 10000.0		# Høyeste frekvens som brukes

# Plott
PLOT_MAKS = 20.0	# Hvor mange meter posisjonsplottet viser i hver retning
SPOR_LENGDE = 20	# Antall tidligere posisjoner som vises som spor
SPEKTER_NFFT = 2048	# FFT-Lengde for spekteret (større = finere frekvensoppløsning)

# Opptak
SERIE_NAVN = "Utetest1_5m"	# Mappenavn sammen med datoen. Samme navn for alle mikrofonavstandene
START_X = -8.0		# Posisjonen som står i fasit-feltene når programmet starter [m]
START_Y = 2.0
OPPTAK_MAPPE = "opptak"	# Mappe filene lagres i (lages automatisk)
LAGRE_LYD = True	# Lagre råopptaket som WAV i tillegg til posisjonene
OPPTAK_MAKS_TID = 60.0	# Hvert opptak stopper av seg selv etter så mange sekunder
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
	Brukes som fasit når man tester med en kilde på et oppmålt punkt.
	"""
	r = distances(source, mics)
	return (r - r[ref]) / c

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

	# 9: Parabeltilpasning rundt toppen (sub-sample nøyaktighet)
	delta = 0.0
	if 0 < k < len(cc) -1:
		y0, y1, y2 = cc[k - 1], cc[k], cc[k+1]
		denom = y0 - 2 * y1 + y2
		if denom != 0:
			delta = 0.5 * (y0 - y2) / denom

	# 10: Gjør om fra indeks til sekunder
	return ((k - max_shift) + delta) / (interp * fs)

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
	#   topp utenfor grensen synes, i stedet for at kanten av vinduet velges
	tdoas = estimate_tdoas(signals, fs, ref=1, max_taus=SOKEVINDU_FAKTOR * grenser,
		fmin=fmin, fmax=fmax)

	#3b: dt13 = t1 - t3 måles direkte mellom M1 og M3, til lukkekontrollen.
	#    For ekte ankomsttider er dt12 - dt32 - dt13 = 0, uansett mikrofonplassering
	#    og lydfart. Er summen ulik 0, har minst ett par valgt en refleksjonstopp.
	dt13 = gcc_phat(signals[0], signals[2], fs, max_tau=SOKEVINDU_FAKTOR * grense13,
		fmin=fmin, fmax=fmax)
	ekstra = {"dt13": dt13, "lukkefeil": tdoas[0] - tdoas[2] - dt13}

	#4: Falsk topp: tidsforskjellen er større enn fysisk mulig (med litt slingringsmonn).
	#   Det skyldes typisk refleksjoner eller støy, og blokken forkastes
	if np.any(np.abs(tdoas) > TOPP_GRENSE_FAKTOR * grenser) or \
			abs(dt13) > TOPP_GRENSE_FAKTOR * grense13:
		return {"valid": False, "falsk_topp": True, "inkonsistent": False, "tdoas": tdoas,
			"reason": "tidsforskjell større enn fysisk mulig (falsk topp)",
			"position": np.full(3, np.nan), **ekstra}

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

class Plott:
	"""
	Et vindu med to plott og kontroller nederst:
		øverst: mikrofonene, fasit, retningen og posisjonen til dronen
		nederst: frekvensspekteret, med støynivået og søkebåndet
		kontroller: felt for fasit (x, y, notat), opptaksknapp og ny støymåling
	"""

	def __init__(self, m, n, opptaker, c=C, fs=48000, fmin=None, fmax=None, maks=PLOT_MAKS):
		self.opptaker = opptaker
		self.m = m
		self.n = n
		self.c = c
		self.maks = maks
		self.historikk = []
		self.y_satt = False
		self.ny_stoy = False	# Settes når "Ny støymåling" trykkes, leses av hovedløkka
		self.lukket = False	# Settes når vinduet lukkes, så programmet avslutter ordentlig
		self.kalibrerer = False	# True mens støyen måles (da kan ikke opptak startes)
		self.melding = ""	# Melding til brukeren (feil i feltene osv.)

		plt.ion()	# Interaktiv modus: vinduet oppdateres uten å stoppe programmet
		self.fig, (self.ax, self.ax_spek) = plt.subplots(
			2, 1, figsize=(9, 10), gridspec_kw={"height_ratios": [3, 2]})

		# Posisjonsplott
		ax = self.ax
		ax.set_xlim(-maks, maks)
		ax.set_ylim(-0.5, maks)
		ax.set_aspect("equal")
		ax.set_xlabel("x [m]")
		ax.set_ylabel("y [m]")
		ax.grid(True, alpha=0.3)

		mik_x = [-m, 0, n]
		ax.plot(mik_x, [0, 0, 0], "ks", markersize=8, label="Mikrofoner")
		for navn, xm in zip(["M1", "M2", "M3"], mik_x):
			ax.annotate(navn, (xm, 0), textcoords="offset points",
				xytext=(0, -15), ha="center")
		self.fasit_punkt, = ax.plot([opptaker.fasit_x], [opptaker.fasit_y], "o",
				mfc="none", mec="tab:green", mew=2, markersize=16, zorder=2, label="Fasit")

		self.retning, = ax.plot([], [], "--", color="tab:orange",
				label="Retning (fjernfelt)")
		self.spor, = ax.plot([], [], "o", color="tab:blue", alpha=0.3,
				markersize=4, label="Tidligere posisjoner")
		self.punkt, = ax.plot([], [], "o", color="tab:red", markersize=8,
				zorder=3, label="Posisjon (Stewart)")
		self.tekst = ax.text( 0.02, 0.97, "", transform=ax.transAxes, va="top",
				family="monospace",
				bbox=dict(facecolor="white", alpha=0.8))
		ax.legend(loc="upper right")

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

		# Felt for fasit: skriv inn tallet og trykk Enter (komma eller punktum)
		self.boks_x = TextBox(self.fig.add_axes([0.10, 0.055, 0.08, 0.035]),
			"x [m] ", initial=f"{opptaker.fasit_x:g}")
		self.boks_y = TextBox(self.fig.add_axes([0.26, 0.055, 0.08, 0.035]),
			"y [m] ", initial=f"{opptaker.fasit_y:g}")
		self.boks_notat = TextBox(self.fig.add_axes([0.42, 0.055, 0.32, 0.035]),
			"notat ", initial="")
		self.bokser = [self.boks_x, self.boks_y, self.boks_notat]
		for boks in self.bokser:
			boks.on_submit(self.les_fasit)

		# Knapper til høyre
		self.knapp = Button(self.fig.add_axes([0.78, 0.05, 0.2, 0.04]), "Start opptak")
		self.knapp.on_clicked(self.veksle_opptak)
		self.stoy_knapp = Button(self.fig.add_axes([0.78, 0.005, 0.2, 0.04]), "Ny støymåling")
		self.stoy_knapp.on_clicked(self.be_om_stoymaling)

		# Statuslinje nederst til venstre
		self.opptak_tekst = self.fig.text(0.02, 0.015, "", fontsize=11, weight="bold")

		# Mellomrom starter og stopper opptak (ikke mens du skriver i et felt)
		self.fig.canvas.mpl_connect("key_press_event", self.tast)
		# Lukkes vinduet, stoppes opptaket og filene lagres før programmet avslutter
		self.fig.canvas.mpl_connect("close_event", self.vindu_lukket)

		self.vis_opptak()
		plt.show(block=False)

	def les_fasit(self, _=None):
		"""
		Leser x, y og notat fra feltene. Returnerer True hvis de er gyldige.
		Fasit kan ikke endres mens et opptak går.
		"""
		if self.opptaker.aktiv:
			self.melding = "Fasit kan ikke endres under opptak"
			return False
		try:
			x = les_tall(self.boks_x.text)
			y = les_tall(self.boks_y.text)
		except ValueError:
			self.melding = "x og y må være tall, f.eks. 2 eller -1,5"
			return False
		if y <= 0:
			self.melding = "y må være større enn 0 (Stewart antar kilden foran mikrofonene)"
			return False
		self.opptaker.fasit_x = x
		self.opptaker.fasit_y = y
		self.opptaker.notat = self.boks_notat.text.strip()
		self.fasit_punkt.set_data([x], [y])
		self.melding = ""
		return True

	def oppdater(self, res):
		"""Tegner resultatet fra locate_drone i posisjonsplottet."""
		tdoas = res["tdoas"]
		dt_us = tdoas * 1e6
		dt13_us = res.get("dt13", np.nan) * 1e6
		lukke_us = res.get("lukkefeil", np.nan) * 1e6
		fx, fy = self.opptaker.fasit_x, self.opptaker.fasit_y

		# 1 Retningslinje fra M2, alltid (selv om avstanden er ugyldig)
		theta = retning_fjernfelt(tdoas, self.m, self.n, self.c)
		lengde = 2 * self.maks
		self.retning.set_data([0, lengde * np.cos(np.radians(theta))],
				[0, lengde * np.sin(np.radians(theta))])

		# 2 Posisjon fra Stewart, bare hvis gyldig
		if res["valid"]:
			x, y, _ = res["position"]
			self.punkt.set_data([x], [y])
			self.historikk = (self.historikk + [(x, y)])[-SPOR_LENGDE:]
			hx, hy = zip(*self.historikk)
			self.spor.set_data(hx, hy)
			utenfor = " (utenfor plottet)" if abs(x) > self.maks or y > self.maks else ""
			feil = np.hypot(x - fx, y - fy)
			linje1 = (f"d      = {res['d']:8.2f} m{utenfor}\n"
				f"vinkel = {res['angle_deg']:8.1f} grader\n"
				f"feil   = {feil:8.2f} m")
		else:
			self.punkt.set_data([], [])
			grunn = "inkonsistent" if res.get("inkonsistent") else "ugyldig"
			linje1 = f"d      = {grunn}\nvinkel = -\nfeil   = -"

		# 3 Tekstboks med tallene
		self.tekst.set_text(
			f"{linje1}\n"
			f"dt12   = {dt_us[0]:8.1f} us\n"
			f"dt32   = {dt_us[2]:8.1f} us\n"
			f"dt13   = {dt13_us:8.1f} us\n"
			f"lukke  = {lukke_us:8.1f} us (tol {LUKKE_TOLERANSE_US:g})")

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
			# Les fasit fra feltene rett før start, så det som står der blir brukt
			if not self.les_fasit():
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

	def vindu_lukket(self, event=None):
		"""Kalles når vinduet lukkes. Hovedløkka avslutter og lagrer filene."""
		self.lukket = True

	def tast(self, event):
		if any(boks.capturekeystrokes for boks in self.bokser):
			return	# Brukeren skriver i et felt
		if event.key == " ":
			self.veksle_opptak()

	def vis_opptak(self):
		"""Viser tydelig om opptaket går: rød tekst, rød bakgrunn og knappetekst."""
		o = self.opptaker
		if o.aktiv:
			t = int(o.varighet())
			igjen = max(int(OPPTAK_MAKS_TID) - t, 0)
			self.opptak_tekst.set_text(f"REC {t // 60:02d}:{t % 60:02d} "
				f"({igjen} s igjen)   {o.posisjon_navn()}   "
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
				self.opptak_tekst.set_text("Klar. Skriv inn posisjon, trykk mellomrom")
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
# feil_* = målt - fasit (fasit = den teoretiske verdien ut fra oppmålt posisjon)
# lukkefeil_us = dt12 - dt32 - dt13 (skal være nær 0 for en konsistent blokk)
# feil_d_m = målt avstand fra M2 - fasit avstand fra M2
# niva_M*_dbfs = lydnivå i frekvensbåndet per mikrofon (0 dBFS = fullt utslag),
#   for alle blokker, også ikke detekterte. Viser om én mikrofon er skjermet/har vindstøy
KOLONNER = ["status", "tid_s", "x_m", "y_m", "d_m", "vinkel_grader",
	"dt12_us", "dt32_us", "dt13_us", "lukkefeil_us",
	"feil_x_m", "feil_y_m", "feil_m", "feil_d_m", "vinkelfeil_grader",
	"niva_M1_dbfs", "niva_M2_dbfs", "niva_M3_dbfs"]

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

def statistikk(verdier):
	"""
	Gjennomsnitt, median og varians. nan hvis det mangler data.
	Variansen er utvalgsvarians (deler på n - 1).
	Medianen påvirkes ikke av enkeltmålinger som er helt feil, det gjør snittet.
	"""
	v = np.asarray(verdier, dtype=float)
	if len(v) == 0:
		return np.nan, np.nan, np.nan
	if len(v) == 1:
		return float(v[0]), float(v[0]), np.nan
	return float(v.mean()), float(np.median(v)), float(np.var(v, ddof=1))

class Opptaker:
	"""
	Holder styr på om vi tar opp, og skriver filene for hvert opptak:
		<mappe>/<navn>.wav	: råopptaket fra M1, M2, M3 (hvis LAGRE_LYD)
		<mappe>/<navn>.csv	: en rad per blokk, innstillingene øverst
		<mappe>/<navn>.xlsx	: oppsummering og data for opptaket
		<mappe>/oversikt.xlsx	: en rad per opptak, for hele serien

	<mappe> = OPPTAK_MAPPE/<dato>_<SERIE_NAVN>
	<navn> = x<fasit x>_y<fasit y>_M<M>_N<N>_<klokkeslett>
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
		self.starttid = 0.0

		# Fasit og notat, settes fra feltene i vinduet
		self.fasit_x = START_X
		self.fasit_y = START_Y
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
		self.xs = []		# Gyldige posisjoner
		self.ys = []
		self.ds = []		# Avstand fra M2 for gyldige posisjoner
		self.vinkler = []	# Vinkel til gyldige posisjoner (fra Stewart)
		self.dt12 = []		# Tidsforskjeller for detekterte blokker (ikke falske topper/inkonsistente)
		self.dt32 = []
		self.rader = []		# Alle radene, til Excel-fila når opptaket stopper
		self.antall_falsk_topp = 0	# Detektert, men tidsforskjell større enn fysisk mulig
		self.antall_inkonsistent = 0	# Detektert, men dt12 - dt32 - dt13 for langt fra 0
		self.lukkefeil = []		# Lukkefeil [us] for alle blokker der den ble regnet ut
		self.antall_klippet = 0		# Blokker der minst én mikrofon klippet
		self.antall_hoppet_over = 0	# Blokker som ikke ble analysert fordi Pi-en hang etter
		self.mik_nivaer = []		# Nivå per mikrofon for detekterte blokker

	def posisjon_navn(self):
		return f"x{self.fasit_x:+.2f}_y{self.fasit_y:.2f}"

	def fasit_d(self):
		"""Teoretisk avstand fra M2 til kilden, ut fra fasit."""
		return float(np.hypot(self.fasit_x, self.fasit_y))

	def fasit_vinkel(self):
		"""Teoretisk vinkel til kilden [grader], ut fra fasit (0 = mot M3, 90 = rett fram)."""
		return float(np.degrees(np.arctan2(self.fasit_y, self.fasit_x)))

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

		# 3: Filnavn: posisjon, mikrofonavstand og klokkeslett (overskriver aldri noe)
		self.navn = f"{self.posisjon_navn()}_M{M:g}_N{N:g}_{naa:%H%M%S}"

		# 4: WAV-fil, 3 kanaler, 24 bit (samme oppløsning som lydkortet)
		if LAGRE_LYD:
			self.lydfil = sf.SoundFile(self.mappe / f"{self.navn}.wav", mode="w",
					samplerate=FS, channels=3, subtype="PCM_24")

		# 5: Innstillinger og fasit, inkludert tidsforskjellene man SKAL få
		fasit = np.array([self.fasit_x, self.fasit_y, 0.0])
		dt_fasit = true_tdoa(fasit, linear_array_stewart(M, N), c=self.c) * 1e6
		self.info = {
			"serie": SERIE_NAVN, "posisjon": self.posisjon_navn(), "notat": self.notat,
			"start": f"{naa:%Y-%m-%d %H:%M:%S}",
			"m": M, "n": N, "temperatur": TEMPERATUR,
			"fmin": FMIN, "fmax": FMAX, "stoy_faktor": STOY_FAKTOR,
			"stoynivaa": round(self.stoynivaa, 6), "grense": round(self.grense, 6),
			"lukke_kontroll": LUKKE_KONTROLL, "lukke_toleranse_us": LUKKE_TOLERANSE_US,
			"program": Path(__file__).name,
			"fs": FS, "blokk_lengde": BLOKK_LENGDE, "median_antall": MEDIAN_ANTALL,
			"sokevindu_faktor": SOKEVINDU_FAKTOR, "topp_grense_faktor": TOPP_GRENSE_FAKTOR,
			# Støy per mikrofon fra siste støymåling [dBFS] (0 dBFS = fullt utslag)
			**{f"stoy_M{i + 1}_dbfs": round(float(v), 1)
				for i, v in enumerate(self.stoy_kanal_dbfs)},
			"fasit_x": self.fasit_x, "fasit_y": self.fasit_y,
			"fasit_d": round(self.fasit_d(), 4),
			"fasit_dt12_us": round(float(dt_fasit[0]), 2),
			"fasit_dt32_us": round(float(dt_fasit[2]), 2),
			"fasit_dt13_us": round(float(dt_fasit[0] - dt_fasit[2]), 2),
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
		self.aktiv = True
		print(f"\n=== OPPTAK STARTET: {self.mappe.name}/{self.navn} ===\n")

	def oppsummer(self):
		"""
		Nøkkeltall for opptaket. Alle nøklene er alltid med (nan hvis det
		mangler data), så kolonnene i oversikt.xlsx blir like for alle opptak.
		"""
		xs, ys = np.array(self.xs), np.array(self.ys)
		feil = np.hypot(xs - self.fasit_x, ys - self.fasit_y)	# Avstand fra fasit per blokk

		# (fasit, snitt, median, varians) for hver størrelse
		def rad(fasit, verdier):
			return (fasit,) + statistikk(verdier)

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
			"antall_falsk_topp": self.antall_falsk_topp,
			"antall_inkonsistent": self.antall_inkonsistent,
			"antall_klippet": self.antall_klippet,
			"antall_hoppet_over": self.antall_hoppet_over,
			"mik_db": mik_db,
			"x": rad(self.fasit_x, self.xs),
			"y": rad(self.fasit_y, self.ys),
			"d": rad(self.fasit_d(), self.ds),
			"vinkel": rad(self.fasit_vinkel(), self.vinkler),
			"dt12": rad(self.info["fasit_dt12_us"], self.dt12),
			"dt32": rad(self.info["fasit_dt32_us"], self.dt32),
			"median_feil_m": float(np.median(feil)) if len(feil) else np.nan,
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
			"fil": self.navn, "posisjon": self.info["posisjon"], "notat": self.notat,
			"start": self.info["start"], "m": M, "n": N,
			"fmin": FMIN, "fmax": FMAX, "temperatur": TEMPERATUR,
			"blokker": o["antall_blokker"], "detektert": o["antall_detektert"],
			"gyldige": o["antall_gyldige"], "falsk_topp": o["antall_falsk_topp"],
			"inkonsistent": o["antall_inkonsistent"],
			"klippet": o["antall_klippet"], "hoppet_over": o["antall_hoppet_over"],
			"lukke_kontroll": LUKKE_KONTROLL, "lukke_toleranse_us": LUKKE_TOLERANSE_US,
			"lukkefeil_median_us": o["lukkefeil_median_us"],
			"lukkefeil_p95_us": o["lukkefeil_p95_us"],
			"program": self.info["program"], "fs": FS, "blokk_lengde": BLOKK_LENGDE,
			"median_antall": MEDIAN_ANTALL, "sokevindu_faktor": SOKEVINDU_FAKTOR,
			"topp_grense_faktor": TOPP_GRENSE_FAKTOR,
			"stoy_M1_dbfs": self.info["stoy_M1_dbfs"], "stoy_M2_dbfs": self.info["stoy_M2_dbfs"],
			"stoy_M3_dbfs": self.info["stoy_M3_dbfs"],
		}
		# fasit/snitt/median/varians for x, y, avstand d fra M2 og vinkel
		for navn in ["x", "y", "d", "vinkel"]:
			fasit, snitt, median, var = o[navn]
			rad[f"fasit_{navn}"] = fasit
			rad[f"snitt_{navn}"] = snitt
			rad[f"median_{navn}"] = median
			rad[f"varians_{navn}"] = var
		rad["median_posisjonsfeil_m"] = o["median_feil_m"]
		rad["avstandsfeil_median_m"] = o["d"][2] - o["d"][0]	# median d - fasit d
		try:
			self.skriv_oversikt_excel(rad)
		except Exception as feil:
			print(f"\nADVARSEL: Kunne ikke oppdatere oversikt.xlsx ({feil}). "
				f"Er den åpen i et annet program? Opptaket er lagret i egne filer.\n")

		# 4: Oppsummering i terminalen
		print("\n=== OPPTAK STOPPET ===")
		print(f"Opptak:      {self.navn}")
		print(f"Blokker:     {o['antall_blokker']}   detektert {o['antall_detektert']}"
			f"   gyldige {o['antall_gyldige']}   falsk topp {o['antall_falsk_topp']}"
			f"   inkonsistent {o['antall_inkonsistent']}")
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
		print(f"{'':12}{'fasit':>9}{'snitt':>10}{'median':>10}{'varians':>10}")
		for navn, enhet in [("x", "m"), ("y", "m"), ("d", "m"), ("vinkel", "°")]:
			fasit, snitt, median, var = o[navn]
			print(f"{navn + ' [' + enhet + ']':<12}{fasit:>9.2f}{snitt:>10.2f}{median:>10.2f}{var:>10.3f}")
		print(f"Median posisjonsfeil: {o['median_feil_m']:.2f} m")
		print("\nFlytt lydkilden, skriv inn ny posisjon og trykk mellomrom.\n")

	def skriv_excel(self, varighet, oppsummering):
		"""Lager <navn>.xlsx med arkene Oppsummering og Data."""
		wb = Workbook()
		fet = Font(bold=True)

		# Ark 1: oppsummering, fasit og innstillinger
		ark = wb.active
		ark.title = "Oppsummering"
		o = oppsummering
		ark.append(["Opptak", self.navn])
		ark.append(["Varighet [s]", round(varighet, 1)])
		ark.append(["Blokker", self.antall_blokker])
		ark.append(["Detektert", self.antall_detektert])
		ark.append(["  herav gyldige", self.antall_gyldige])
		ark.append(["  herav falsk topp", self.antall_falsk_topp])
		ark.append(["  herav inkonsistent", self.antall_inkonsistent])
		ark.append(["Blokker med klipping", self.antall_klippet])
		ark.append(["Blokker hoppet over", self.antall_hoppet_over])
		ark.append(["Nivå M1 / M2 / M3 [dB rel. sterkeste]"]
			+ [excel_verdi(v, 1) for v in o["mik_db"]])
		ark.append(["|Lukkefeil| median / 95 % [us]",
			excel_verdi(o["lukkefeil_median_us"], 1), excel_verdi(o["lukkefeil_p95_us"], 1)])
		ark.append([])

		# Fasit (teori) og målt side om side. Bare gyldige blokker for x, y, d og
		# vinkel, detekterte blokker (uten falske topper og inkonsistente) for tidsforskjellene
		ark.append(["Sammenligning med fasit"])
		ark.cell(row=ark.max_row, column=1).font = fet
		ark.append(["Størrelse", "Fasit (teori)", "Snitt", "Median",
			"Avvik (median - fasit)", "Varians"])
		for celle in ark[ark.max_row]:
			celle.font = fet
		for navn, tekst in [("x", "x [m]"), ("y", "y [m]"), ("d", "d fra M2 [m]"),
				("vinkel", "vinkel [grader]"), ("dt12", "dt12 [us]"), ("dt32", "dt32 [us]")]:
			fasit, snitt, median, var = o[navn]
			ark.append([tekst, excel_verdi(fasit, 4), excel_verdi(snitt, 4),
				excel_verdi(median, 4), excel_verdi(median - fasit, 4), excel_verdi(var, 6)])
		ark.append(["Median posisjonsfeil [m]", None, None, excel_verdi(o["median_feil_m"], 4)])
		ark.append([])
		ark.append(["Innstillinger"])
		ark.cell(row=ark.max_row, column=1).font = fet
		for navn, verdi in self.info.items():
			ark.append([navn, excel_verdi(verdi, 6)])
		tilpass_kolonner(ark)

		# Ark 2: en rad per blokk
		data = wb.create_sheet("Data")
		data.append(KOLONNER)
		for celle in data[1]:
			celle.font = fet
		for rad in self.rader:
			data.append([excel_verdi(v, 4) for v in rad])
		data.freeze_panes = "A2"	# Overskriften blir stående når du blar
		tilpass_kolonner(data)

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

	def skriv_lyd(self, blokk):
		"""Skriver de tre mikrofonkanalene i en blokk til WAV-fila."""
		if self.aktiv and self.lydfil is not None:
			self.lydfil.write(blokk[:, MIK_KANALER])	#form (n_samples, 3)

	def skriv_rad(self, status, res=None, mik_niva=None, klippet=False):
		"""
		Skriver en rad i CSV-fila og teller blokken.
		status	: "gyldig", "ugyldig", "falsk_topp", "inkonsistent" eller "ikke_detektert"
		res	: resultatet fra Stewart (med tidsforskjellene under "tdoas")
		mik_niva: lydnivå i frekvensbåndet for M1, M2, M3
		klippet	: True hvis minst én mikrofon klippet i blokken
		"""
		if not self.aktiv:
			return
		self.antall_blokker += 1
		if klippet:
			self.antall_klippet += 1

		x = y = d = vinkel = np.nan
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
			self.dt12.append(dt[0])
			self.dt32.append(dt[2])
		if status == "gyldig":
			x, y, _ = res["position"]
			d = res["d"]
			vinkel = res["angle_deg"]
			self.antall_gyldige += 1
			self.xs.append(x)
			self.ys.append(y)
			self.ds.append(d)
			self.vinkler.append(vinkel)

		# Sammenligning med fasit (målt - teoretisk). nan når verdien mangler
		feil_x = x - self.fasit_x
		feil_y = y - self.fasit_y
		feil = np.hypot(feil_x, feil_y)
		feil_d = d - self.fasit_d()
		vinkelfeil = vinkel - self.fasit_vinkel()

		# Nivå per mikrofon i dBFS (nan hvis nivået ikke er målt)
		if mik_niva is not None:
			niva_db = 20 * np.log10(np.asarray(mik_niva, dtype=float) + 1e-12)
		else:
			niva_db = np.full(3, np.nan)

		tid = self.varighet()
		self.rader.append([status, tid, x, y, d, vinkel, dt[0], dt[2], dt13, lukke,
			feil_x, feil_y, feil, feil_d, vinkelfeil, niva_db[0], niva_db[1], niva_db[2]])

		# Posisjoner i mm-oppløsning, vinkler med to desimaler, tidsforskjeller og nivåer med en
		rad = [
			f"{tid:.2f}",
			f"{x:.3f}", f"{y:.3f}", f"{d:.3f}", f"{vinkel:.2f}",
			f"{dt[0]:.1f}", f"{dt[2]:.1f}", f"{dt13:.1f}", f"{lukke:.1f}",
			f"{feil_x:.3f}", f"{feil_y:.3f}", f"{feil:.3f}", f"{feil_d:.3f}", f"{vinkelfeil:.2f}",
			f"{niva_db[0]:.1f}", f"{niva_db[1]:.1f}", f"{niva_db[2]:.1f}",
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
	if OPPTAK_MAKS_TID is None or OPPTAK_MAKS_TID <= 0:
		raise ValueError(f"OPPTAK_MAKS_TID må være et positivt antall sekunder (er {OPPTAK_MAKS_TID})")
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
			blokk = blokker.get(timeout=1.0)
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
	print("Skriv inn kildens posisjon (x, y) nederst i vinduet og trykk mellomrom.\n")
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
	print(f"Frekvensbånd: {FMIN} - {FMAX} Hz, opptakslengde {OPPTAK_MAKS_TID:g} s")
	print(f"Lukkekontroll: {'på' if LUKKE_KONTROLL else 'av (bare logging)'}, "
		f"toleranse {LUKKE_TOLERANSE_US:g} us")
	print("Trykk Ctrl+C for å avslutte. \n")

	blokker = queue.Queue()
	opptaker = Opptaker(c)
	plott = Plott(M, N, opptaker, c, fs=FS, fmin=FMIN, fmax=FMAX)

	def callback(indata, frames, time, status):
		# Kjøres av lydkortet hver gang en ny blokk er klar.
		# Skal være rask, så den bare legger en kopi i køen.
		if status:
			print("Lydkort-status:", status)
		blokker.put(indata.copy())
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

				# Stopp opptaket automatisk etter OPPTAK_MAKS_TID. Sjekkes først i
				# hver runde, så det skjer også når det ikke kommer lyd fra lydkortet
				if opptaker.aktiv and opptaker.varighet() >= OPPTAK_MAKS_TID:
					print(f"\nMaks opptakstid ({OPPTAK_MAKS_TID:g} s) nådd.")
					opptaker.stopp()
					plott.tegn()

				# Ny støymåling hvis knappen er trykket (bare når opptak er av)
				if plott.ny_stoy and not opptaker.aktiv:
					plott.ny_stoy = False
					grense = mal_stoy(blokker, plott, opptaker)
					historikk_tdoa = []

				# Vent på neste blokk (timeout gjør at Ctrl+C alltid virker)
				try:
					blokk = blokker.get(timeout=1.0)
				except queue.Empty:
					print("Ingen lyd mottatt fra lydkortet det siste sekundet")
					plott.tegn()
					continue
				opptaker.skriv_lyd(blokk)

				# Hopp over gamle blokker hvis beregningen henger etter,
				# men skriv dem til lydfila først, og tell dem
				while not blokker.empty():
					blokk = blokker.get_nowait()
					opptaker.skriv_lyd(blokk)
					if opptaker.aktiv:
						opptaker.antall_hoppet_over += 1

				# Blokker som kommer etter at tiden er ute, telles ikke med
				if opptaker.aktiv and opptaker.varighet() >= OPPTAK_MAKS_TID:
					print(f"\nMaks opptakstid ({OPPTAK_MAKS_TID:g} s) nådd.")
					opptaker.stopp()
					plott.tegn()

				# Plukk ut de tre mikrofonkanalene: form (3, n_samples)
				signals = blokk[:, MIK_KANALER].T

				# Klipping: signalet har nådd fullt utslag på minst én mikrofon.
				# Da blir tidsforskjellene upålitelige, og gain bør skrus ned
				klipp = (np.abs(signals) >= KLIPP_NIVA).sum(axis=1)
				klippet = bool(klipp.any())
				if klippet:
					print("KLIPPING på " + ", ".join(f"M{i + 1}" for i in range(3) if klipp[i])
						+ ". Skru ned gain.")

				# Frekvensspekteret vises for alle blokker, også de som ikke detekteres
				freqs, db = spekter(signals, FS)
				plott.oppdater_spekter(freqs, db)

				# Deteksjon: lyden i frekvensbåndet må være over grensen
				niva_kanal = band_niva(signals, FS, FMIN, FMAX)
				if niva_kanal.max() < grense:
					if opptaker.aktiv:
						print(f"Ikke detektert: nivå {niva_kanal.max():.5f} "
							f"(grense {grense:.5f})")
					opptaker.skriv_rad("ikke_detektert", mik_niva=niva_kanal, klippet=klippet)
					plott.tegn()
					continue

				res = locate_drone(signals, FS, M, N, c=c, fmin=FMIN, fmax=FMAX)

				# Falsk topp: forkastes, og slippes ikke inn i medianfilteret
				if res["falsk_topp"]:
					dt_us = res["tdoas"] * 1e6
					print(f"Falsk topp (større enn fysisk mulig), forkastet "
						f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
						f"dt13 = {res['dt13'] * 1e6:7.1f} us")
					opptaker.skriv_rad("falsk_topp", res, niva_kanal, klippet)
					plott.oppdater(res)
					continue

				# Inkonsistent (lukkekontrollen): forkastes, og slippes ikke inn i medianfilteret
				if res["inkonsistent"]:
					dt_us = res["tdoas"] * 1e6
					print(f"Inkonsistent (lukkefeil {res['lukkefeil'] * 1e6:7.1f} us), forkastet "
						f"| dt12 = {dt_us[0]:7.1f} us dt32 = {dt_us[2]:7.1f} us "
						f"dt13 = {res['dt13'] * 1e6:7.1f} us")
					opptaker.skriv_rad("inkonsistent", res, niva_kanal, klippet)
					plott.oppdater(res)
					continue

				tdoas_ra = res["tdoas"]		# Før medianfilteret
				# dt13 og lukkefeilen gjelder den rå blokken, og tas med videre
				ekstra = {"dt13": res["dt13"], "lukkefeil": res["lukkefeil"]}

				# Medianfilter: bruk medianen av de siste tidsforskjellene (1 = av)
				historikk_tdoa = (historikk_tdoa + [tdoas_ra])[-MEDIAN_ANTALL:]
				tdoas_median = np.median(historikk_tdoa, axis=0)
				res = solve_stewart(tdoas_median, M, N, c=c)
				res["tdoas"] = tdoas_median
				res["falsk_topp"] = False
				res["inkonsistent"] = False
				res.update(ekstra)

				dt_us = res["tdoas"] * 1e6
				plott.oppdater(res)

				opptaker.skriv_rad("gyldig" if res["valid"] else "ugyldig", res,
					niva_kanal, klippet)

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
	finally:
		opptaker.stopp()

if __name__ == "__main__":
	try:
		kjor_sanntid()
	except KeyboardInterrupt:
		print("\nStoppet.")

