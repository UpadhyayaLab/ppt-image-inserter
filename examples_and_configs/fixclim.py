"""Print "<lo> <hi>" for --pair / --tile-pair from prog_fixed_cells/MT_fixedclim_contrast.csv (12/19 MT): lo = floor,
hi = ceiling_xy (arg xy) or ceiling_xz (arg xz), each rounded to the nearest integer (the October paired decks wrote
whole numbers, e.g. "MT contrast 10–750"). Read only."""
import csv, sys
P = "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_/prog_fixed_cells/MT_fixedclim_contrast.csv"
rows = list(csv.DictReader(open(P, newline="")))
assert len(rows) == 1, rows
r = rows[0]
print(round(float(r["floor"])), round(float(r["ceiling_" + sys.argv[1]])))
