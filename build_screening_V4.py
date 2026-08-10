#!/usr/bin/env python3
"""Genere le classeur de screening pour le corpus V4 (requete V4.3 partie A, 913 ref.).

Identique en tout point a build_screening_xlsx.py (memes colonnes, meme mise en
forme), a trois differences pres :
  - la source est l'export Scopus de la requete V4.3 A ;
  - la sortie est screening_scopus_V4.xlsx ; screening_scopus_V2.xlsx n'est jamais
    touche ;
  - les saisies deja faites sont recuperees depuis le classeur V2 (jointure sur
    l'EID), pour ne pas redepouiller ce qui l'a deja ete.
"""

import os
from urllib.parse import quote_plus

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

BRUT = ("/mnt/c/Users/cbcb1/Downloads/"
        "export_396a5e67-3f52-4644-81ed-78d22b97420f_2026-08-07T160602.571654414.csv")
SRC = "scopus_V4_913.csv"
OUT = "screening_scopus_V4.xlsx"
ANCIEN = "screening_scopus_V2.xlsx"  # lecture seule : source des saisies deja faites
DOI_BASE = "https://doi.org/"
SCOPUS_EID = "https://www.scopus.com/record/display.uri?eid={}&origin=resultslist"
SCIHUB = "https://sci-hub.fr/"
SCHOLAR = "https://scholar.google.com/scholar?q="


def clean(v):
    if pd.isna(v):
        return ""
    return str(v).strip()


# --- Etape 1 : CSV enrichi d'une colonne "URL unique" ----------------------
df = pd.read_csv(BRUT) if os.path.exists(BRUT) else pd.read_csv(SRC, sep=";", encoding="utf-8-sig")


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


# --- Recuperation des saisies : classeur V4 en cours, puis classeur V2 -----
TRI_COLS = ["Format de fichier", "Logiciel", "Motif", "Commentaires"]
anciennes = {}


def charger(chemin):
    """Ajoute les saisies du classeur donne sans ecraser celles deja chargees."""
    if not os.path.exists(chemin):
        return 0
    ws = load_workbook(chemin)["Screening"]
    entetes = [c.value for c in ws[1]]
    idx = {n: entetes.index(n) for n in TRI_COLS + ["EID"] if n in entetes}
    if "EID" not in idx:
        return 0
    n = 0
    for row in ws.iter_rows(min_row=2):
        cle = row[idx["EID"]].value
        vals = {c: row[idx[c]].value for c in TRI_COLS if c in idx}
        if cle and any(vals.values()) and cle not in anciennes:
            anciennes[cle] = vals
            n += 1
    return n


print("Saisies recuperees   :", charger(OUT), "(classeur V4 existant)",
      "+", charger(ANCIEN), "(classeur V2)")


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
DEJA = PatternFill("solid", fgColor="E2EFDA")  # vert pale : repris du dépouillement V2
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
    repris = clean(r["EID"]) in anciennes
    for j, (name, _, getter) in enumerate(cols, start=1):
        c = ws.cell(row=row, column=j, value=getter(r, i))
        c.border = BORDER
        if name in PERTINENCE_COLS:
            c.fill = DEJA if repris else PERT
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

# Motifs d'exclusion frequents
dv3 = DataValidation(
    type="list",
    formula1='"Hors sujet,Hors périmètre méthodo,Pas d\'accès,Doublon,Langue,Type de document,Qualité insuffisante"',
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
ws2.column_dimensions["A"].width = 34
ws2.column_dimensions["B"].width = 14
suivi = [
    ("Indicateur", "Valeur"),
    ("Total références", f"={n - 1}"),
    ("Reprises du dépouillement V2", f"={len([1 for _, r in df.iterrows() if clean(r['EID']) in anciennes])}"),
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
