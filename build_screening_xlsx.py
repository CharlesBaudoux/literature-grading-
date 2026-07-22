#!/usr/bin/env python3
"""Genere un classeur Excel de screening manuel a partir de l'export Scopus (requete V2)."""

import os
from urllib.parse import quote_plus

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SRC = "scopus_V2_417.csv"
OUT = "screening_scopus_V2.xlsx"
SCIHUB = "https://sci-hub.fr/"
SCHOLAR = "https://scholar.google.com/scholar?q="

df = pd.read_csv(SRC)


def clean(v):
    if pd.isna(v):
        return ""
    return str(v).strip()


def acces(r):
    """URL d'acces au texte : Sci-Hub via le DOI, sinon recherche Scholar sur le titre."""
    doi = clean(r["DOI"])
    if doi:
        return SCIHUB + doi, "Sci-Hub"
    titre = clean(r["Title"])
    if titre:
        return SCHOLAR + quote_plus(f'"{titre}"'), "Scholar"
    return "", ""


# --- Recuperation des decisions deja saisies (regeneration non destructive) ---
anciennes = {}
if os.path.exists(OUT):
    old = load_workbook(OUT)["Screening"]
    entetes = [c.value for c in old[1]]
    try:
        i_eid = entetes.index("EID") + 1
    except ValueError:
        i_eid = None
    for row in old.iter_rows(min_row=2):
        cle = row[i_eid - 1].value if i_eid else row[4].value  # EID sinon titre
        vals = [row[1].value, row[2].value, row[3].value]
        if cle and any(vals):
            anciennes[cle] = vals
    if anciennes:
        print(f"Décisions récupérées depuis le classeur existant : {len(anciennes)}")


# --- Colonnes du classeur : donnees Scopus puis colonnes de decision -------
def prec(r, k):
    return (anciennes.get(clean(r["EID"])) or ["", "", ""])[k]


cols = [
    ("N°", 6, lambda r, i: i + 1),
    ("Décision", 12, lambda r, i: prec(r, 0)),
    ("Motif", 22, lambda r, i: prec(r, 1)),
    ("Commentaires", 30, lambda r, i: prec(r, 2)),
    ("Titre", 60, lambda r, i: clean(r["Title"])),
    ("Année", 8, lambda r, i: clean(r["Year"])),
    ("Auteurs", 32, lambda r, i: clean(r["Authors"])),
    ("Source", 38, lambda r, i: clean(r["Source title"])),
    ("Type", 16, lambda r, i: clean(r["Document Type"])),
    ("Citations", 10, lambda r, i: r["Cited by"] if pd.notna(r["Cited by"]) else ""),
    ("Open Access", 16, lambda r, i: clean(r["Open Access"])),
    ("Résumé", 90, lambda r, i: clean(r["Abstract"])),
    ("Mots-clés auteurs", 40, lambda r, i: clean(r["Author Keywords"])),
    ("Mots-clés index", 40, lambda r, i: clean(r["Index Keywords"])),
    ("DOI", 26, lambda r, i: clean(r["DOI"])),
    ("Accès texte", 14, lambda r, i: acces(r)[1]),
    ("Lien Scopus", 14, lambda r, i: clean(r["Link"])),
    ("EID", 22, lambda r, i: clean(r["EID"])),
]
LIENS = {"Accès texte": lambda r: acces(r)[0], "Lien Scopus": lambda r: clean(r["Link"])}

wb = Workbook()
ws = wb.active
ws.title = "Screening"

HEAD_DATA = PatternFill("solid", fgColor="1F3864")
HEAD_DEC = PatternFill("solid", fgColor="C55A11")
ALT = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DECISION_COLS = {"Décision", "Motif", "Commentaires"}

# En-tetes
for j, (name, width, _) in enumerate(cols, start=1):
    c = ws.cell(row=1, column=j, value=name)
    c.font = Font(bold=True, color="FFFFFF", size=11)
    c.fill = HEAD_DEC if name in DECISION_COLS else HEAD_DATA
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    ws.column_dimensions[get_column_letter(j)].width = width

# Donnees
for i, (_, r) in enumerate(df.iterrows()):
    row = i + 2
    for j, (name, _, getter) in enumerate(cols, start=1):
        c = ws.cell(row=row, column=j, value=getter(r, i))
        c.border = BORDER
        if i % 2:
            c.fill = ALT
        if name in LIENS:
            url = LIENS[name](r)
            if url:
                c.hyperlink = url
                c.font = Font(color="0563C1", underline="single")
                c.alignment = Alignment(horizontal="center", vertical="top")
                continue
            c.font = Font(color="A6A6A6", italic=True)
        if name in ("Titre", "Résumé", "Auteurs", "Source",
                    "Mots-clés auteurs", "Mots-clés index", "Commentaires"):
            c.alignment = Alignment(vertical="top", wrap_text=True)
        elif name in ("N°", "Année", "Citations", "Décision"):
            c.alignment = Alignment(horizontal="center", vertical="top")
        else:
            c.alignment = Alignment(vertical="top")
    ws.row_dimensions[row].height = 30

n = len(df) + 1
last = get_column_letter(len(cols))

# Liste deroulante de decision
dv = DataValidation(type="list", formula1='"Inclus,Exclu,À discuter"', allow_blank=True)
dv.prompt = "Choisir : Inclus / Exclu / À discuter"
dv.promptTitle = "Décision de screening"
ws.add_data_validation(dv)
dv.add(f"B2:B{n}")

# Motifs d'exclusion frequents
dv2 = DataValidation(
    type="list",
    formula1='"Hors sujet,Hors périmètre méthodo,Pas d\'accès,Doublon,Langue,Type de document,Qualité insuffisante"',
    allow_blank=True,
)
ws.add_data_validation(dv2)
dv2.add(f"C2:C{n}")

ws.auto_filter.ref = f"A1:{last}{n}"
ws.freeze_panes = "E2"
ws.sheet_view.zoomScale = 90
ws.row_dimensions[1].height = 32

# --- Onglet suivi ---------------------------------------------------------
ws2 = wb.create_sheet("Suivi")
ws2.column_dimensions["A"].width = 26
ws2.column_dimensions["B"].width = 14
suivi = [
    ("Indicateur", "Valeur"),
    ("Total références", f"={n - 1}"),
    ("Inclus", f"=COUNTIF(Screening!B2:B{n},\"Inclus\")"),
    ("Exclus", f"=COUNTIF(Screening!B2:B{n},\"Exclu\")"),
    ("À discuter", f"=COUNTIF(Screening!B2:B{n},\"À discuter\")"),
    ("Non traités", f"=COUNTBLANK(Screening!B2:B{n})"),
    ("Avancement", f"=1-COUNTBLANK(Screening!B2:B{n})/{n - 1}"),
]
for i, (a, b) in enumerate(suivi, start=1):
    ca, cb = ws2.cell(row=i, column=1, value=a), ws2.cell(row=i, column=2, value=b)
    if i == 1:
        for c in (ca, cb):
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = HEAD_DATA
    ca.border = cb.border = BORDER
    cb.alignment = Alignment(horizontal="center")
ws2["B7"].number_format = "0.0%"

wb.save(OUT)
print(f"{OUT} : {n - 1} références, {len(cols)} colonnes")
print("Sans DOI (pas de lien Sci-Hub) :", int(df["DOI"].isna().sum()))
