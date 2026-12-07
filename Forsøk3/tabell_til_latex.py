"""
Skriver om Excel-tabellene fra tabellskriptene til LaTeX-kode som kan limes rett inn i Overleaf.

Skriptet leser Excel-fila slik den er (tittel, overskrifter, avsnittsrader, fet skrift
og merknadene under tabellen) og lager en .tex-fil med samme navn ved siden av den.
Tallene endres ikke. Kjør tabellskriptet først, så denne.

Bruk: sett FILER under og kjør
	python tabell_til_latex.py
eller gi filene som argument:
	python tabell_til_latex.py tabell_avvik_forsok3.xlsx "reanalyse forsøk 2/tabell_blokker.xlsx"

Trenger i preamble i Overleaf:
	\\usepackage{booktabs}
	\\usepackage{multirow}
"""

import re
import sys
from pathlib import Path

from openpyxl import load_workbook

# INNSTILLINGER

# Excel-filene som skal skrives om (relativ sti regnes fra mappa skriptet ligger i)
FILER = [
	"tabell_avvik_forsok3.xlsx",
]

# Skriftstørrelse og avstand mellom kolonnene. Blir tabellen for bred for siden i Overleaf
# (står «Overfull \hbox» i loggen, eller tabellen går ut i margen), bruk "\\footnotesize"
# og/eller mindre kolonneavstand.
SKRIFT = "\\footnotesize"		# "" for vanlig størrelse, "\\small" eller "\\footnotesize"
KOLONNEAVSTAND_PT = 4	# LaTeX bruker 6 hvis ingenting settes
PLASSERING = "htbp"		# hvor LaTeX får plassere tabellen

HER = Path(__file__).resolve().parent

def sti(p):
	p = Path(p)
	return p if p.is_absolute() else HER / p

# Tegn som må skrives annerledes i LaTeX
ERSTATT = {
	"\\": r"\textbackslash{}", "%": r"\%", "&": r"\&", "_": r"\_", "#": r"\#",
	"$": r"\$", "{": r"\{", "}": r"\}",
	"−": r"\textminus{}", "°": r"\textdegree{}",
	"¹": r"\textsuperscript{1}", "²": r"\textsuperscript{2}", "³": r"\textsuperscript{3}",
	"⁴": r"\textsuperscript{4}", "⁵": r"\textsuperscript{5}", "⁶": r"\textsuperscript{6}",
}

def tekst(v):
	if v is None:
		return ""
	if isinstance(v, float):
		v = f"{v:g}".replace(".", ",")
	return "".join(ERSTATT.get(t, t) for t in str(v))

def overskrift(v):
	"""Overskriftscelle, delt på to linjer så tabellen ikke blir for bred:
	enheten i [ ] på egen linje, ellers delt ved mellomrommet nærmest midten."""
	t = str(v or "").strip()
	m = re.match(r"^(.*\S)\s*(\[.*\])$", t)
	if m:
		deler = [m.group(1), m.group(2)]
	elif " " in t and len(t) > 12:
		mellomrom = [i for i, c in enumerate(t) if c == " "]
		i = min(mellomrom, key=lambda i: abs(i - len(t) / 2))
		deler = [t[:i], t[i + 1:]]
	else:
		return tekst(t)
	# [ ] i klammer, så LaTeX ikke tolker dem som en innstilling til \\
	deler = [tekst(d).replace("[", "{[}").replace("]", "{]}") for d in deler]
	return "\\begin{tabular}[c]{@{}c@{}}" + " \\\\ ".join(deler) + "\\end{tabular}"

def tom(v):
	return v is None or str(v).strip() == ""

def les_tabell(fil):
	ws = load_workbook(fil).active
	rader = [list(r) for r in ws.iter_rows()]
	ant_kol = ws.max_column
	sammenslatt = list(ws.merged_cells.ranges)

	def full_bredde(r):	# merknad under tabellen: én celle slått sammen over hele bredden
		return any(m.min_row == r == m.max_row and m.min_col == 1 and m.max_col >= ant_kol for m in sammenslatt)

	tittel = rader[0][0].value or ""
	merknader = [rader[i][0].value for i in range(len(rader)) if i > 0 and full_bredde(i + 1) and not tom(rader[i][0].value)]

	# Overskriftsradene: de første ikke-tomme radene etter tittelen med bare fet, ikke kursiv tekst
	i = 1
	while i < len(rader) and all(tom(c.value) for c in rader[i]):
		i += 1
	hode = []
	while i < len(rader):
		celler = [c for c in rader[i] if not tom(c.value)]
		vertikal = any(m.min_row < i + 1 <= m.max_row for m in sammenslatt)
		er_hode = (celler and all(c.font.bold and not c.font.italic for c in celler) and len(celler) > 1) or vertikal
		if not er_hode:
			break
		hode.append(i)
		i += 1

	kropp = [r for r in range(i, len(rader)) if not full_bredde(r + 1)]
	return ws, rader, sammenslatt, ant_kol, tittel, hode, kropp, merknader

def til_latex(fil):
	ws, rader, sammenslatt, n, tittel, hode, kropp, merknader = les_tabell(fil)
	ut = []
	ut.append(f"\\begin{{table}}[{PLASSERING}]")
	ut.append("\t\\centering")
	if SKRIFT:
		ut.append(f"\t{SKRIFT}")
	bildetekst = re.sub(r"^\s*Tabell\s+\S+\s*:\s*", "", str(tittel))
	ut.append(f"\t\\caption{{{tekst(bildetekst)}}}")
	ut.append(f"\t\\label{{tab:{re.sub(r'[^A-Za-z0-9]+', '-', fil.stem).strip('-').lower()}}}")
	ut.append(f"\t\\setlength{{\\tabcolsep}}{{{KOLONNEAVSTAND_PT}pt}}")
	ut.append(f"\t\\begin{{tabular}}{{l{'c' * (n - 1)}}}")
	ut.append("\t\t\\toprule")

	# Overskrift
	ant_hode = len(hode)
	for nr, r in enumerate(hode):
		celler, linjer, k = [], [], 1
		while k <= n:
			m = next((m for m in sammenslatt if m.min_row <= r + 1 <= m.max_row and m.min_col <= k <= m.max_col), None)
			v = rader[r][k - 1].value if k - 1 < len(rader[r]) else None
			if m is None:
				celler.append(overskrift(v))
				k += 1
				continue
			bredde = min(m.max_col, n) - m.min_col + 1
			hoyde = m.max_row - m.min_row + 1
			start = rader[m.min_row - 1][m.min_col - 1].value
			if m.min_row == r + 1:	# øverste rad i den sammenslåtte cella
				t = overskrift(start)
				if hoyde > 1:
					t = f"\\multirow{{{hoyde}}}{{*}}{{{t}}}"
				if bredde > 1:
					t = f"\\multicolumn{{{bredde}}}{{c}}{{{t}}}"
					linjer.append((m.min_col, m.min_col + bredde - 1))
				celler.append(t)
			else:
				celler.append(f"\\multicolumn{{{bredde}}}{{c}}{{}}" if bredde > 1 else "")
			k = m.min_col + bredde
		ut.append("\t\t" + " & ".join(celler) + " \\\\")
		if nr < ant_hode - 1:
			for a, b in linjer:
				ut.append(f"\t\t\\cmidrule(lr){{{a}-{b}}}")
	ut.append("\t\t\\midrule")

	# Innhold
	forste = True
	for r in kropp:
		rad = rader[r][:n]
		celler = [c for c in rad if not tom(c.value)]
		if not celler:
			continue
		if len(celler) == 1 and celler[0].column == 1 and celler[0].font.italic:	# avsnittsrad, f.eks. oppsettet
			if not forste:
				ut.append("\t\t\\midrule")
			ut.append(f"\t\t\\multicolumn{{{n}}}{{l}}{{\\textit{{{tekst(celler[0].value)}}}}} \\\\")
		else:
			fet = all(c.font.bold for c in celler)
			kursiv = all(c.font.italic for c in celler)
			if fet:
				ut.append(f"\t\t\\cmidrule(lr){{1-{n}}}")
			verdier = []
			for c in rad:
				t = tekst(c.value)
				if t and fet:
					t = f"\\textbf{{{t}}}"
				elif t and kursiv:
					t = f"\\textit{{{t}}}"
				verdier.append(t)
			ut.append("\t\t" + " & ".join(verdier) + " \\\\")
		forste = False
	ut.append("\t\t\\bottomrule")
	ut.append("\t\\end{tabular}")

	# Merknader under tabellen
	if merknader:
		ut.append("")
		ut.append("\t\\vspace{2mm}")
		ut.append("\t\\begin{minipage}{\\linewidth}\\footnotesize")
		ut.append("\t" + "\\par\\smallskip\n\t".join(tekst(m) for m in merknader))
		ut.append("\t\\end{minipage}")
	ut.append("\\end{table}")
	return "\n".join(ut) + "\n"

def main():
	filer = sys.argv[1:] or FILER
	for f in filer:
		fil = sti(f)
		if not fil.exists():
			print(f"Fant ikke {fil}")
			continue
		latex = til_latex(fil)
		ut = fil.with_suffix(".tex")
		ut.write_text(latex, encoding="utf-8")
		print(f"{fil.name} -> {ut}")

if __name__ == "__main__":
	main()
