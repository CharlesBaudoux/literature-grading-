#!/usr/bin/env python3
"""Genere le CSV enrichi (URL unique) puis le classeur Excel de screening manuel.

Source : export Scopus brut (requete V2, 393 references).
Etape 1 : ajout d'une colonne "URL unique" = https://doi.org/<DOI>, sinon lien Scopus via l'EID.
Etape 2 : construction du classeur de tri avec les colonnes de pertinence.
"""

import os
from urllib.parse import quote_plus

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

BRUT = "/mnt/c/Users/cbcb1/Downloads/scopus.csv"
SRC = "scopus_V2_393.csv"
OUT = "screening_scopus_V2.xlsx"
DOI_BASE = "https://doi.org/"
SCOPUS_EID = "https://www.scopus.com/record/display.uri?eid={}&origin=resultslist"
SCIHUB = "https://sci-hub.fr/"
SCHOLAR = "https://scholar.google.com/scholar?q="


def clean(v):
    if pd.isna(v):
        return ""
    return str(v).strip()


# --- Etape 1 : CSV enrichi d'une colonne "URL unique" ----------------------
# Lecture de l'export Scopus brut (virgules, UTF-8) ; a defaut, du CSV deja genere.
if os.path.exists(BRUT):
    df = pd.read_csv(BRUT)
else:
    df = pd.read_csv(SRC, sep=";", encoding="utf-8-sig")


def url_unique(r):
    """Identifiant web stable : DOI si disponible, sinon fiche Scopus via l'EID."""
    doi = clean(r["DOI"])
    if doi:
        return DOI_BASE + doi
    eid = clean(r["EID"])
    if eid:
        return SCOPUS_EID.format(eid)
    return clean(r["Link"])


df["URL unique"] = df.apply(url_unique, axis=1)
# Separateur ';' + BOM UTF-8 : Excel (config FR) ouvre le fichier en colonnes directement.
df.to_csv(SRC, index=False, sep=";", encoding="utf-8-sig", lineterminator="\r\n")
print(f"{SRC} : {len(df)} references, colonne 'URL unique' ajoutee")
print("  via DOI  :", int(df["DOI"].notna().sum()))
print("  via EID  :", int(df["DOI"].isna().sum()))


def acces(r):
    """URL d'acces au texte : Sci-Hub via le DOI, sinon recherche Scholar sur le titre."""
    doi = clean(r["DOI"])
    if doi:
        return SCIHUB + doi, "Sci-Hub"
    titre = clean(r["Title"])
    if titre:
        return SCHOLAR + quote_plus(f'"{titre}"'), "Scholar"
    return "", ""


# --- Recuperation des saisies deja faites (regeneration non destructive) ---
TRI_COLS = ["Format de fichier", "Logiciel", "Motif", "Commentaires"]
anciennes = {}
if os.path.exists(OUT):
    old = load_workbook(OUT)["Screening"]
    entetes = [c.value for c in old[1]]
    idx = {n: entetes.index(n) for n in TRI_COLS + ["EID"] if n in entetes}
    if "EID" in idx:
        for row in old.iter_rows(min_row=2):
            cle = row[idx["EID"]].value
            vals = {n: row[idx[n]].value for n in TRI_COLS if n in idx}
            if cle and any(vals.values()):
                anciennes[cle] = vals
    if anciennes:
        print(f"Saisies recuperees depuis le classeur existant : {len(anciennes)}")


def prec(r, nom):
    return (anciennes.get(clean(r["EID"])) or {}).get(nom) or ""


# --- Colonnes du classeur : tri manuel puis donnees Scopus -----------------
cols = [
    ("N°", 6, lambda r, i: i + 1),
    ("Format de fichier", 16, lambda r, i: prec(r, "Format de fichier")),
    ("Logiciel", 16, lambda r, i: prec(r, "Logiciel")),
    ("Motif", 22, lambda r, i: prec(r, "Motif")),
    ("Commentaires", 30, lambda r, i: prec(r, "Commentaires")),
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
    ("URL unique", 16, lambda r, i: "Ouvrir" if clean(r["URL unique"]) else ""),
    ("Accès texte", 14, lambda r, i: acces(r)[1]),
    ("Lien Scopus", 14, lambda r, i: "Scopus" if clean(r["Link"]) else ""),
    ("EID", 22, lambda r, i: clean(r["EID"])),
]
LIENS = {
    "URL unique": lambda r: clean(r["URL unique"]),
    "Accès texte": lambda r: acces(r)[0],
    "Lien Scopus": lambda r: clean(r["Link"]),
}

wb = Workbook()
ws = wb.active
ws.title = "Screening"

HEAD_DATA = PatternFill("solid", fgColor="1F3864")
HEAD_TRI = PatternFill("solid", fgColor="C55A11")
ALT = PatternFill("solid", fgColor="F2F2F2")
PERT = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
PERTINENCE_COLS = {"Format de fichier", "Logiciel"}

# En-tetes
for j, (name, width, _) in enumerate(cols, start=1):
    c = ws.cell(row=1, column=j, value=name)
    c.font = Font(bold=True, color="FFFFFF", size=11)
    c.fill = HEAD_TRI if name in set(TRI_COLS) else HEAD_DATA
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    ws.column_dimensions[get_column_letter(j)].width = width

# Donnees
for i, (_, r) in enumerate(df.iterrows()):
    row = i + 2
    for j, (name, _, getter) in enumerate(cols, start=1):
        c = ws.cell(row=row, column=j, value=getter(r, i))
        c.border = BORDER
        if name in PERTINENCE_COLS:
            c.fill = PERT
        elif i % 2:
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
        elif name in ("N°", "Année", "Citations") or name in PERTINENCE_COLS:
            c.alignment = Alignment(horizontal="center", vertical="top")
        else:
            c.alignment = Alignment(vertical="top")
    ws.row_dimensions[row].height = 30

n = len(df) + 1
last = get_column_letter(len(cols))

# Listes deroulantes de pertinence
dv = DataValidation(type="list", formula1='"Oui,Non,À vérifier"', allow_blank=True)
dv.prompt = "L'article traite-t-il d'un format de fichier ?"
dv.promptTitle = "Pertinence : format de fichier"
ws.add_data_validation(dv)
dv.add(f"B2:B{n}")

dv2 = DataValidation(type="list", formula1='"Oui,Non,À vérifier"', allow_blank=True)
dv2.prompt = "L'article traite-t-il d'un logiciel ?"
dv2.promptTitle = "Pertinence : logiciel"
ws.add_data_validation(dv2)
dv2.add(f"C2:C{n}")

# Motif : "lien avec jgrapa" = article retenu, les suivants = motifs d'exclusion
dv3 = DataValidation(
    type="list",
    formula1='"lien avec jgrapa,Hors sujet,Hors périmètre méthodo,Pas d\'accès,Doublon,Langue,Type de document,A verifier"',
    allow_blank=True,
)
ws.add_data_validation(dv3)
dv3.add(f"D2:D{n}")

ws.auto_filter.ref = f"A1:{last}{n}"
ws.freeze_panes = "F2"
ws.sheet_view.zoomScale = 90
ws.row_dimensions[1].height = 32

# --- Onglet suivi ---------------------------------------------------------
ws2 = wb.create_sheet("Suivi")
ws2.column_dimensions["A"].width = 30
ws2.column_dimensions["B"].width = 14
suivi = [
    ("Indicateur", "Valeur"),
    ("Total références", f"={n - 1}"),
    ("Format de fichier : Oui", f'=COUNTIF(Screening!B2:B{n},"Oui")'),
    ("Format de fichier : Non", f'=COUNTIF(Screening!B2:B{n},"Non")'),
    ("Format de fichier : à vérifier", f'=COUNTIF(Screening!B2:B{n},"À vérifier")'),
    ("Logiciel : Oui", f'=COUNTIF(Screening!C2:C{n},"Oui")'),
    ("Logiciel : Non", f'=COUNTIF(Screening!C2:C{n},"Non")'),
    ("Logiciel : à vérifier", f'=COUNTIF(Screening!C2:C{n},"À vérifier")'),
    ("Pertinents (les deux Oui)", f'=COUNTIFS(Screening!B2:B{n},"Oui",Screening!C2:C{n},"Oui")'),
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
ws2[f"B{len(suivi)}"].number_format = "0.0%"

wb.save(OUT)
print(f"{OUT} : {n - 1} références, {len(cols)} colonnes")
print("Sans DOI (URL unique = fiche Scopus) :", int(df["DOI"].isna().sum()))
