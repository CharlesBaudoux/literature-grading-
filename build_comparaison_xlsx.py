#!/usr/bin/env python3
"""Fusionne les colonnes de tri des deux screenings (Charles et Olivier).

Entrees : screening_scopus_V2.xlsx (Charles) et "screening_scopus_V2 OC.xlsx" (Olivier),
memes 393 references, meme ordre, memes colonnes.
Sortie  : un classeur ou les 4 colonnes oranges de chacun sont cote a cote, suivies
d'une colonne "Difference" qui dit si les deux jugements divergent et en quoi, puis
d'une colonne "Au moins un Oui" qui dit si l'article recolte au moins un "Oui" sur les
deux colonnes de pertinence, et si les deux lecteurs sont d'accord la-dessus.
"""

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

CB = "screening_scopus_V2.xlsx"
OC = "screening_scopus_V2 OC.xlsx"
OUT = "screening_comparaison_Charles_Olivier.xlsx"

TRI = ["Format de fichier", "Logiciel", "Motif", "Commentaires"]
PERTINENCE = ["Format de fichier", "Logiciel"]  # les deux colonnes ou un "Oui" compte
# Colonnes Scopus reprises telles quelles pour que le classeur reste lisible seul.
DONNEES = ["Titre", "Année", "Auteurs", "Source", "Type", "Citations", "Open Access",
           "Résumé", "Mots-clés auteurs", "Mots-clés index", "DOI", "URL unique",
           "Accès texte", "Lien Scopus", "EID"]
LARGEURS = {"Titre": 60, "Année": 8, "Auteurs": 32, "Source": 38, "Type": 16,
            "Citations": 10, "Open Access": 16, "Résumé": 90, "Mots-clés auteurs": 40,
            "Mots-clés index": 40, "DOI": 26, "URL unique": 16, "Accès texte": 14,
            "Lien Scopus": 14, "EID": 22}

HEAD_DATA = PatternFill("solid", fgColor="1F3864")
HEAD_TRI = PatternFill("solid", fgColor="C55A11")
ALT = PatternFill("solid", fgColor="F2F2F2")
PERT = PatternFill("solid", fgColor="FCE4D6")
ACCORD = PatternFill("solid", fgColor="C6EFCE")
ACCORD_PALE = PatternFill("solid", fgColor="E2EFDA")
DESACCORD = PatternFill("solid", fgColor="FFC7CE")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def txt(v):
    return "" if v is None else str(v).strip()


def cle(v):
    """Comparaison indulgente : casse et accents de saisie ne font pas un desaccord."""
    return txt(v).lower().replace("é", "e").replace("è", "e").replace("à", "a")


# data_only : le classeur d'Olivier contient des formules dans "Logiciel", on veut
# la valeur affichee, pas "=B2".
src_cb = load_workbook(CB, data_only=True)["Screening"]
src_oc = load_workbook(OC, data_only=True)["Screening"]
liens = load_workbook(CB)["Screening"]  # les hyperliens ne survivent pas a data_only
entetes = [c.value for c in src_cb[1]]
col = {n: entetes.index(n) + 1 for n in entetes}
NB = src_cb.max_row
# Olivier a renseigne son "Logiciel" par la formule =B<ligne> (articles 1 a 110) puis a
# la main (111 a 128), et l'a laisse vide ensuite : la valeur affichee est son jugement,
# on la compare comme les autres.


def nb_oui(ws, r):
    """Nombre de « Oui » sur les deux colonnes de pertinence : 0, 1 ou 2."""
    return sum(1 for n in PERTINENCE if cle(ws.cell(r, col[n]).value) == "oui")


def difference(r):
    """Phrase courte decrivant le desaccord de jugement sur la ligne r, sinon 'Aucune'."""
    ecarts = []
    for nom in ("Format de fichier", "Logiciel", "Motif"):
        a, b = txt(src_cb.cell(r, col[nom]).value), txt(src_oc.cell(r, col[nom]).value)
        # Un champ laisse vide par l'un des deux n'est pas un desaccord, juste un manque.
        if a and b and cle(a) != cle(b):
            court = "Format" if nom == "Format de fichier" else nom
            ecarts.append(f"{court} : Charles « {a} » / Olivier « {b} »")
    a, b = nb_oui(src_cb, r), nb_oui(src_oc, r)
    if a != b:
        ecarts.append(f"Nombre de « Oui » : Charles {a} / Olivier {b}")
    return " ; ".join(ecarts) if ecarts else "Aucune"


def accord_oui(r):
    """Y a-t-il au moins un « Oui » sur deux, et les deux lecteurs le voient-ils pareil ?"""
    a, b = nb_oui(src_cb, r), nb_oui(src_oc, r)
    if a and b:
        return "Oui (accord)"
    if not a and not b:
        return "Non (accord)"
    return f"Désaccord : {'Charles' if a else 'Olivier'} seul"


wb = Workbook()
ws = wb.active
ws.title = "Comparaison"

colonnes = ([("N°", 6, None)]
            + [(f"{n} (Charles)", 16 if n != "Commentaires" else 45, "CB") for n in TRI]
            + [(f"{n} (Olivier)", 16 if n != "Commentaires" else 45, "OC") for n in TRI]
            + [("Différence", 46, "DIFF"), ("Au moins un Oui", 22, "OUI")]
            + [(n, LARGEURS[n], "DATA") for n in DONNEES])
ORANGES = {j for j, (_, _, k) in enumerate(colonnes, start=1)
           if k in ("CB", "OC", "DIFF", "OUI")}
rang = {n: j for j, (n, _, _) in enumerate(colonnes, start=1)}
COL_DIFF, COL_OUI = rang["Différence"], rang["Au moins un Oui"]

for j, (nom, largeur, _) in enumerate(colonnes, start=1):
    c = ws.cell(row=1, column=j, value=nom)
    c.font = Font(bold=True, color="FFFFFF", size=11)
    c.fill = HEAD_TRI if j in ORANGES else HEAD_DATA
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    ws.column_dimensions[get_column_letter(j)].width = largeur

nb_desaccords = 0
compte_oui = {}
for r in range(2, NB + 1):
    diff, oui = difference(r), accord_oui(r)
    nb_desaccords += diff != "Aucune"
    compte_oui[oui] = compte_oui.get(oui, 0) + 1
    for j, (nom, _, genre) in enumerate(colonnes, start=1):
        if genre is None:
            v = src_cb.cell(r, col["N°"]).value
        elif genre == "CB":
            v = src_cb.cell(r, col[nom[: nom.index(" (")]]).value
        elif genre == "OC":
            v = src_oc.cell(r, col[nom[: nom.index(" (")]]).value
        elif genre == "DIFF":
            v = diff
        elif genre == "OUI":
            v = oui
        else:
            v = src_cb.cell(r, col[nom]).value
        c = ws.cell(row=r, column=j, value=v)
        c.border = BORDER
        if genre == "DIFF":
            c.fill = ACCORD if diff == "Aucune" else DESACCORD
            c.alignment = Alignment(vertical="top", wrap_text=True)
            continue
        if genre == "OUI":
            c.fill = (ACCORD if oui == "Oui (accord)"
                      else ACCORD_PALE if oui == "Non (accord)" else DESACCORD)
            c.font = Font(bold=oui == "Oui (accord)")
            c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            continue
        if j in ORANGES:
            c.fill = PERT
        elif r % 2:
            c.fill = ALT
        if genre == "DATA":
            lien = liens.cell(r, col[nom]).hyperlink
            if lien is not None:
                c.hyperlink = lien.target
                c.font = Font(color="0563C1", underline="single")
                c.alignment = Alignment(horizontal="center", vertical="top")
                continue
        if nom in ("Titre", "Résumé", "Auteurs", "Source", "Mots-clés auteurs",
                   "Mots-clés index") or nom.startswith("Commentaires"):
            c.alignment = Alignment(vertical="top", wrap_text=True)
        elif nom in ("N°", "Année", "Citations") or (j in ORANGES and not nom.startswith("Comm")):
            c.alignment = Alignment(horizontal="center", vertical="top")
        else:
            c.alignment = Alignment(vertical="top")
    ws.row_dimensions[r].height = 30

ws.auto_filter.ref = f"A1:{get_column_letter(len(colonnes))}{NB}"
ws.freeze_panes = f"{get_column_letter(COL_OUI + 1)}2"
ws.sheet_view.zoomScale = 90
ws.row_dimensions[1].height = 32

# --- Onglet de synthese ---------------------------------------------------
ws2 = wb.create_sheet("Synthèse")
ws2.column_dimensions["A"].width = 46
ws2.column_dimensions["B"].width = 14
D, O = get_column_letter(COL_DIFF), get_column_letter(COL_OUI)
F_CB, F_OC = get_column_letter(rang["Format de fichier (Charles)"]), \
    get_column_letter(rang["Format de fichier (Olivier)"])
n = NB
lignes = [
    ("Indicateur", "Valeur"),
    ("Total références", f"={n - 1}"),
    ("Accord (aucune différence)", f'=COUNTIF(Comparaison!{D}2:{D}{n},"Aucune")'),
    ("Désaccord", f'=COUNTIF(Comparaison!{D}2:{D}{n},"<>Aucune")'),
    ("Taux d'accord", f'=COUNTIF(Comparaison!{D}2:{D}{n},"Aucune")/{n - 1}'),
    ("", ""),
    ("Au moins un « Oui » sur deux", ""),
    ("Oui, et nous sommes d'accord", f'=COUNTIF(Comparaison!{O}2:{O}{n},"Oui (accord)")'),
    ("Non, et nous sommes d'accord", f'=COUNTIF(Comparaison!{O}2:{O}{n},"Non (accord)")'),
    ("Charles seul dit Oui", f'=COUNTIF(Comparaison!{O}2:{O}{n},"Désaccord : Charles seul")'),
    ("Olivier seul dit Oui", f'=COUNTIF(Comparaison!{O}2:{O}{n},"Désaccord : Olivier seul")'),
    ("", ""),
]
L_CB, L_OC = get_column_letter(rang["Logiciel (Charles)"]), \
    get_column_letter(rang["Logiciel (Olivier)"])
for titre, (x, y) in (("Croisement « Format de fichier »", (F_CB, F_OC)),
                      ("Croisement « Logiciel »", (L_CB, L_OC))):
    lignes.append((titre, ""))
    for a in ("Oui", "Non", "À vérifier"):
        for b in ("Oui", "Non", "À vérifier"):
            lignes.append((f"Charles {a} / Olivier {b}",
                           f'=COUNTIFS(Comparaison!{x}2:{x}{n},"{a}",'
                           f'Comparaison!{y}2:{y}{n},"{b}")'))
    lignes.append(("Charles Oui / Olivier (vide)",
                   f'=COUNTIFS(Comparaison!{x}2:{x}{n},"Oui",Comparaison!{y}2:{y}{n},"")'))
    lignes.append(("", ""))
lignes.pop()
lignes += [
    ("", ""),
    ("À savoir", ""),
    ("Olivier a renseigné son « Logiciel » par la formule", ""),
    ("=B<ligne>, qui recopie son « Format de fichier » de la", ""),
    ("même ligne, pour les articles 1 à 110 ; à la main pour", ""),
    ("les articles 111 à 128 ; puis l'a laissé vide.", ""),
    ("Ces valeurs sont comparées comme les autres.", ""),
    ("Une case vide n'est jamais comptée comme un désaccord", ""),
    ("de jugement, mais elle vaut zéro « Oui » : c'est ce qui", ""),
    ("explique la plupart des lignes « Charles seul ».", ""),
]
for i, (a, b) in enumerate(lignes, start=1):
    ca, cb = ws2.cell(row=i, column=1, value=a), ws2.cell(row=i, column=2, value=b)
    if i == 1 or a in ("Croisement « Format de fichier »", "Croisement « Logiciel »",
                       "À savoir", "Au moins un « Oui » sur deux"):
        for c in (ca, cb):
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = HEAD_DATA
    if a:
        ca.border = cb.border = BORDER
    cb.alignment = Alignment(horizontal="center")
ws2["B5"].number_format = "0.0%"

wb.save(OUT)
print(f"{OUT} : {n - 1} références, {len(colonnes)} colonnes")
print(f"  désaccords : {nb_desaccords}  /  accords : {n - 1 - nb_desaccords}")
