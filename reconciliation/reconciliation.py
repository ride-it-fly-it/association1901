import argparse
import csv
import io
import os
import re
import unicodedata
from datetime import datetime
from difflib import SequenceMatcher
from itertools import combinations

import openpyxl
import pandas as pd
from openpyxl.styles import PatternFill

# ==============================================================================
# PARAMÈTRES PAR DÉFAUT
# ==============================================================================
DEFAULT_EXTRAIT = "compte_courant_261021_261213.xlsx"
DEFAULT_JOURNAL = "comptabilite-journal-20261213101221.xlsx"
DEFAULT_NOUVELLE_FEUILLE = "Operations_A_Verifier_Ou_Non_Comptabilisees"

SEUIL_VERT = 0.70          # Correspondance fiable (1-à-1 ou regroupée)
SEUIL_ORANGE = 0.38        # Doute : correspondance partielle
SEUIL_TEXTE_GROUPE = 0.35  # Similarité minimale pour autoriser un regroupement
TOLERANCE_JOURS = 3        # Écart maximal de jours accepté pour une correspondance directe
FENETRE_GROUPE_JOURS = 7   # Fenêtre de jours pour combiner plusieurs opérations (N-à-1 / 1-à-N)
MAX_TAILLE_GROUPE = 4      # Nombre max d'opérations combinées dans un même groupe

FILL_VERT = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_ROUGE = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_ORANGE = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")


# ==============================================================================
# ANALYSE DES ARGUMENTS EN LIGNE DE COMMANDE
# ==============================================================================
def parse_args():
    parser = argparse.ArgumentParser(
        description=(
            "Réconcilie un extrait de compte courant avec un journal comptable, "
            "avec gestion des paiements fractionnés/regroupés (1-à-N et N-à-1) "
            "et copie des lignes ORANGE et ROUGE dans une nouvelle feuille."
        )
    )
    parser.add_argument(
        "-e",
        "--extrait",
        default=DEFAULT_EXTRAIT,
        help=f"Chemin du fichier extrait de compte courant (défaut : {DEFAULT_EXTRAIT})",
    )
    parser.add_argument(
        "-j",
        "--journal",
        default=DEFAULT_JOURNAL,
        help=f"Chemin du fichier journal comptable (défaut : {DEFAULT_JOURNAL})",
    )
    parser.add_argument(
        "-o",
        "--sortie",
        default=None,
        help="Chemin du fichier Excel de sortie (défaut : <extrait>_rapproche.xlsx)",
    )
    parser.add_argument(
        "-f",
        "--feuille",
        default=DEFAULT_NOUVELLE_FEUILLE,
        help=f"Nom de la nouvelle feuille pour les lignes ORANGE et ROUGE (défaut : {DEFAULT_NOUVELLE_FEUILLE})",
    )
    parser.add_argument(
        "--seuil-vert",
        type=float,
        default=SEUIL_VERT,
        help=f"Seuil de similarité pour le statut VERT (défaut : {SEUIL_VERT})",
    )
    parser.add_argument(
        "--seuil-orange",
        type=float,
        default=SEUIL_ORANGE,
        help=f"Seuil de similarité pour le statut ORANGE (défaut : {SEUIL_ORANGE})",
    )
    parser.add_argument(
        "--seuil-groupe",
        type=float,
        default=SEUIL_TEXTE_GROUPE,
        help=f"Seuil minimal de similarité textuelle pour combiner/diviser (défaut : {SEUIL_TEXTE_GROUPE})",
    )
    parser.add_argument(
        "--tolerance-jours",
        type=int,
        default=TOLERANCE_JOURS,
        help=f"Écart maximal de jours accepté en 1-à-1 (défaut : {TOLERANCE_JOURS})",
    )
    parser.add_argument(
        "--fenetre-groupe",
        type=int,
        default=FENETRE_GROUPE_JOURS,
        help=f"Fenêtre de jours pour combiner/diviser des opérations (défaut : {FENETRE_GROUPE_JOURS})",
    )
    parser.add_argument(
        "--max-groupe",
        type=int,
        default=MAX_TAILLE_GROUPE,
        help=f"Nombre maximal d'opérations dans un groupe combiné (défaut : {MAX_TAILLE_GROUPE})",
    )
    args = parser.parse_args()

    if not args.sortie:
        base, _ = os.path.splitext(args.extrait)
        args.sortie = f"{base}_rapproche.xlsx"

    return args


# ==============================================================================
# FONCTIONS UTILITAIRES DE NORMALISATION ET SIMILARITÉ
# ==============================================================================
def normaliser_texte(valeur) -> str:
    """Minuscules, sans accents, sans ponctuation superflue, espaces compressés."""
    if valeur is None or (isinstance(valeur, float) and pd.isna(valeur)):
        return ""
    texte = str(valeur).strip().lower()
    texte = unicodedata.normalize("NFKD", texte)
    texte = "".join(ch for ch in texte if not unicodedata.combining(ch))
    texte = re.sub(r"[^a-z0-9\s]", " ", texte)
    texte = re.sub(r"\s+", " ", texte).strip()
    return texte


def parser_date(valeur):
    """Convertit une date (datetime, date ou chaîne) en objet datetime.date."""
    if valeur is None or (isinstance(valeur, float) and pd.isna(valeur)):
        return None
    if isinstance(valeur, datetime):
        return valeur.date()
    if hasattr(valeur, "year") and hasattr(valeur, "month") and hasattr(valeur, "day"):
        return valeur
    s = str(valeur).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parser_montant(valeur):
    """Convertit un montant en float positif arrondi au centime."""
    if valeur is None or (isinstance(valeur, float) and pd.isna(valeur)):
        return None
    if isinstance(valeur, (int, float)):
        return round(abs(float(valeur)), 2)
    s = str(valeur).strip().replace("\u00a0", "").replace(" ", "")
    s = s.replace("€", "").replace("EUR", "").replace("eur", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try:
        return round(abs(float(s)), 2)
    except ValueError:
        return None


def similarite_texte(a: str, b: str) -> float:
    """Combine similarité globale (SequenceMatcher) et chevauchement de mots."""
    if not a or not b:
        return 0.0
    ratio = SequenceMatcher(None, a, b).ratio()
    mots_a = set(a.split())
    mots_b = set(b.split())
    if mots_a and mots_b:
        jaccard = len(mots_a & mots_b) / len(mots_a | mots_b)
        mots_longs_a = {m for m in mots_a if len(m) > 3}
        mots_longs_b = {m for m in mots_b if len(m) > 3}
        containment = (
            len(mots_longs_a & mots_longs_b) / min(len(mots_longs_a), len(mots_longs_b))
            if mots_longs_a and mots_longs_b
            else 0.0
        )
    else:
        jaccard = 0.0
        containment = 0.0
    return max(ratio, 0.5 * jaccard + 0.5 * containment)


def score_texte_paire(lib_extrait: str, tiers_journal: str, lib_journal: str) -> float:
    """Meilleure similarité entre le libellé extrait et le tiers ou le libellé du journal."""
    s_tiers = similarite_texte(lib_extrait, tiers_journal) if tiers_journal else 0.0
    s_lib = similarite_texte(lib_extrait, lib_journal) if lib_journal else 0.0
    return max(s_tiers, s_lib)


def score_date_ecart(ecart_jours: int, tolerance: int) -> float:
    if ecart_jours <= tolerance:
        return 1.0 - (ecart_jours / (tolerance + 1)) * 0.25
    if ecart_jours <= 10:
        return 0.45
    return 0.0


def ecart_jours_min(dates_a, dates_b) -> int:
    valid_a = [d for d in dates_a if d is not None]
    valid_b = [d for d in dates_b if d is not None]
    if not valid_a or not valid_b:
        return 999
    return min(abs((da - db).days) for da in valid_a for db in valid_b)


# ==============================================================================
# CHARGEMENT DES FICHIERS
# ==============================================================================
def charger_journal(chemin: str) -> list[dict]:
    """Charge le journal comptable sous forme de liste d'écritures normalisées."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    ws = wb.active

    header_row = None
    for r in range(1, min(20, ws.max_row + 1)):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        norm_vals = {normaliser_texte(v) for v in row_vals if v is not None}
        if "montant" in norm_vals and "libelle" in norm_vals:
            header_row = r
            break

    if header_row is None:
        raise ValueError("Impossible de trouver la ligne d'en-tête dans le journal comptable.")

    df = pd.read_excel(chemin, sheet_name=ws.title, skiprows=header_row - 1)
    df = df.dropna(how="all")

    col_date = next((c for c in df.columns if normaliser_texte(c) == "date"), None)
    col_montant = next((c for c in df.columns if normaliser_texte(c) == "montant"), None)
    col_libelle = next((c for c in df.columns if normaliser_texte(c) == "libelle"), None)
    col_contact = next((c for c in df.columns if normaliser_texte(c) == "contact"), None)
    col_emetteur = next((c for c in df.columns if "emetteur" in normaliser_texte(c)), None)

    ecritures = []
    for idx, row in df.iterrows():
        mnt = parser_montant(row[col_montant]) if col_montant else None
        if mnt is None:
            continue
        dt = parser_date(row[col_date]) if col_date else None
        lib = normaliser_texte(row[col_libelle]) if col_libelle else ""
        tiers_parts = []
        if col_contact and pd.notna(row[col_contact]):
            tiers_parts.append(str(row[col_contact]))
        if col_emetteur and pd.notna(row[col_emetteur]):
            tiers_parts.append(str(row[col_emetteur]))
        tiers = normaliser_texte(" ".join(tiers_parts))

        ecritures.append(
            {
                "idx": idx,
                "date": dt,
                "montant": mnt,
                "libelle": lib,
                "tiers": tiers,
            }
        )

    return ecritures


def charger_extrait_lignes(chemin: str):
    """Charge l'extrait de compte courant (vrai .xlsx ou contenu CSV/texte)."""
    try:
        wb = openpyxl.load_workbook(chemin, data_only=True)
        ws = wb.active
        lignes = []
        for r in range(1, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if any(v is not None and str(v).strip() != "" for v in vals):
                lignes.append(vals)
        if lignes:
            return lignes, ws.title
    except Exception:
        pass

    with open(chemin, "rb") as f:
        raw = f.read()

    texte = raw.decode("utf-8", errors="ignore")
    match_hdr = re.search(r"(Date\s*,\s*Valeur\s*,\s*Libell[^\r\n]*)", texte, re.IGNORECASE)
    if match_hdr:
        segment = texte[match_hdr.start() :]
        lignes = []
        reader = csv.reader(io.StringIO(segment))
        for row in reader:
            if row and any(cell.strip() for cell in row):
                lignes.append(row)
        return lignes, "Extrait"

    raise ValueError("Format de l'extrait de compte courant non reconnu.")


# ==============================================================================
# RÉCONCILIATION (1-À-1, N-À-1 ET 1-À-N)
# ==============================================================================
def evaluer_operations_avec_groupes(operations_extrait: list[dict], ecritures_journal: list[dict], args):
    """
    Évalue chaque opération de l'extrait en testant :
    1) Correspondance directe 1-à-1
    2) N-à-1 : plusieurs opérations de l'extrait (texte similaire + dates proches)
       dont la somme égale une écriture du journal
    3) 1-à-N : une opération de l'extrait dont le montant égale la somme de plusieurs
       écritures du journal (texte similaire + dates proches)
    Retourne une liste de tuples : (statut, detail_rapprochement).
    """
    n_ops = len(operations_extrait)
    resultats = [("ROUGE", "") for _ in range(n_ops)]

    # --- Étape 1 : Correspondance directe 1-à-1 ---
    for i, op in enumerate(operations_extrait):
        if op["montant"] is None:
            continue

        candidats = [j for j in ecritures_journal if abs(j["montant"] - op["montant"]) <= 0.01]
        if not candidats:
            continue

        meilleur_statut = "ROUGE"
        meilleur_detail = ""
        dates_op = [op["date"], op["valeur"]]

        for j in candidats:
            ecart = ecart_jours_min(dates_op, [j["date"]])
            s_txt = score_texte_paire(op["libelle_norm"], j["tiers"], j["libelle"])
            s_date = score_date_ecart(ecart, args.tolerance_jours)
            s_global = 0.35 * s_date + 0.65 * s_txt

            if ecart <= args.tolerance_jours and s_global >= args.seuil_vert:
                meilleur_statut = "VERT"
                meilleur_detail = f"1-à-1 (score={s_global:.2f}, écart={ecart}j)"
            elif meilleur_statut != "VERT":
                if (ecart <= 10 and s_global >= args.seuil_orange) or (
                    ecart <= args.tolerance_jours and op["montant"] > 0
                ):
                    meilleur_statut = "ORANGE"
                    meilleur_detail = f"Doute 1-à-1 (score={s_global:.2f}, écart={ecart}j)"

        if meilleur_statut != "ROUGE":
            resultats[i] = (meilleur_statut, meilleur_detail)

    # --- Étape 2 : N-à-1 (plusieurs lignes de l'extrait -> 1 écriture du journal) ---
    # On ne regroupe que des opérations non encore classées en VERT
    candidats_idx = [
        i
        for i, op in enumerate(operations_extrait)
        if op["montant"] is not None and resultats[i][0] != "VERT"
    ]

    for j in ecritures_journal:
        cible = j["montant"]
        # Filtrer les opérations dont le texte ressemble au tiers ou libellé de l'écriture journal
        proches = [
            i
            for i in candidats_idx
            if score_texte_paire(operations_extrait[i]["libelle_norm"], j["tiers"], j["libelle"])
            >= args.seuil_groupe
            and ecart_jours_min(
                [operations_extrait[i]["date"], operations_extrait[i]["valeur"]], [j["date"]]
            )
            <= args.fenetre_groupe
        ]

        if len(proches) < 2:
            continue

        # Limiter la taille de recherche combinatoire pour rester rapide
        proches = proches[:14]
        for taille in range(2, min(args.max_groupe, len(proches)) + 1):
            for comb in combinations(proches, taille):
                somme = round(sum(operations_extrait[k]["montant"] for k in comb), 2)
                if abs(somme - cible) <= 0.01:
                    scores = [
                        score_texte_paire(
                            operations_extrait[k]["libelle_norm"], j["tiers"], j["libelle"]
                        )
                        for k in comb
                    ]
                    score_moy = sum(scores) / len(scores)
                    ecart_max = max(
                        ecart_jours_min(
                            [operations_extrait[k]["date"], operations_extrait[k]["valeur"]],
                            [j["date"]],
                        )
                        for k in comb
                    )
                    statut_grp = "VERT" if score_moy >= args.seuil_vert else "ORANGE"
                    detail_grp = (
                        f"Combiné N-à-1 ({taille} ops = {somme:.2f}, "
                        f"txt={score_moy:.2f}, écart={ecart_max}j)"
                    )
                    for k in comb:
                        if resultats[k][0] != "VERT" or statut_grp == "VERT":
                            resultats[k] = (statut_grp, detail_grp)

    # --- Étape 3 : 1-à-N (1 opération de l'extrait -> plusieurs écritures du journal) ---
    for i, op in enumerate(operations_extrait):
        if op["montant"] is None or resultats[i][0] == "VERT":
            continue

        cible = op["montant"]
        j_proches = [
            j
            for j in ecritures_journal
            if score_texte_paire(op["libelle_norm"], j["tiers"], j["libelle"]) >= args.seuil_groupe
            and ecart_jours_min([op["date"], op["valeur"]], [j["date"]])
            <= args.fenetre_groupe
        ]

        if len(j_proches) < 2:
            continue

        j_proches = j_proches[:14]
        for taille in range(2, min(args.max_groupe, len(j_proches)) + 1):
            for comb in combinations(j_proches, taille):
                somme = round(sum(item["montant"] for item in comb), 2)
                if abs(somme - cible) <= 0.01:
                    scores = [
                        score_texte_paire(op["libelle_norm"], item["tiers"], item["libelle"])
                        for item in comb
                    ]
                    score_moy = sum(scores) / len(scores)
                    ecart_max = max(
                        ecart_jours_min([op["date"], op["valeur"]], [item["date"]])
                        for item in comb
                    )
                    statut_div = "VERT" if score_moy >= args.seuil_vert else "ORANGE"
                    detail_div = (
                        f"Divisé 1-à-N ({taille} écritures = {somme:.2f}, "
                        f"txt={score_moy:.2f}, écart={ecart_max}j)"
                    )
                    if resultats[i][0] != "VERT" or statut_div == "VERT":
                        resultats[i] = (statut_div, detail_div)

    return resultats


def executer_reconciliation(args):
    ecritures_journal = charger_journal(args.journal)
    lignes_extrait, _ = charger_extrait_lignes(args.extrait)

    header_idx = None
    for idx, row in enumerate(lignes_extrait):
        norm_cells = [normaliser_texte(c) for c in row]
        if any("libell" in c for c in norm_cells) and any(
            c in ("date", "montant", "debit", "credit") for c in norm_cells
        ):
            header_idx = idx
            break

    if header_idx is None:
        raise ValueError("En-tête introuvable dans l'extrait de compte courant.")

    headers = [
        str(h).strip() if h is not None else f"Col_{i+1}"
        for i, h in enumerate(lignes_extrait[header_idx])
    ]
    norm_headers = [normaliser_texte(h) for h in headers]

    idx_date = next((i for i, h in enumerate(norm_headers) if h == "date"), 0)
    idx_valeur = next((i for i, h in enumerate(norm_headers) if h == "valeur"), None)
    idx_libelle = next((i for i, h in enumerate(norm_headers) if "libell" in h), 2)
    idx_montant = next((i for i, h in enumerate(norm_headers) if h == "montant"), None)
    idx_debit = next((i for i, h in enumerate(norm_headers) if "debit" in h), None)
    idx_credit = next((i for i, h in enumerate(norm_headers) if "credit" in h), None)

    # Préparer les opérations
    operations = []
    for row in lignes_extrait[header_idx + 1 :]:
        dt_op = parser_date(row[idx_date]) if idx_date < len(row) else None
        dt_val = (
            parser_date(row[idx_valeur])
            if (idx_valeur is not None and idx_valeur < len(row))
            else None
        )
        lib_raw = row[idx_libelle] if idx_libelle < len(row) else ""
        lib_norm = normaliser_texte(lib_raw)

        mnt_op = None
        if idx_montant is not None and idx_montant < len(row):
            mnt_op = parser_montant(row[idx_montant])
        if mnt_op is None and idx_debit is not None and idx_debit < len(row):
            mnt_op = parser_montant(row[idx_debit])
        if mnt_op is None and idx_credit is not None and idx_credit < len(row):
            mnt_op = parser_montant(row[idx_credit])

        is_op = not (dt_op is None and mnt_op is None and not lib_norm)
        operations.append(
            {
                "raw_row": list(row),
                "is_op": is_op,
                "date": dt_op,
                "valeur": dt_val,
                "libelle_norm": lib_norm,
                "montant": mnt_op,
            }
        )

    ops_a_evaluer = [op if op["is_op"] else {"montant": None, "date": None, "valeur": None, "libelle_norm": ""} for op in operations]
    evaluations = evaluer_operations_avec_groupes(ops_a_evaluer, ecritures_journal, args)

    wb_out = openpyxl.Workbook()
    ws_extrait = wb_out.active
    ws_extrait.title = "Extrait_Rapproche"
    ws_a_traiter = wb_out.create_sheet(title=args.feuille)

    current_row_extrait = 1
    for r in range(header_idx):
        ws_extrait.append(lignes_extrait[r])
        current_row_extrait += 1

    ws_extrait.append(headers + ["STATUT_RAPPROCHEMENT", "DETAIL_RAPPROCHEMENT"])
    current_row_extrait += 1

    # Dans la nouvelle feuille, on copie toute la ligne d'origine + le statut pour repérer ORANGE vs ROUGE
    ws_a_traiter.append(headers + ["STATUT_RAPPROCHEMENT"])
    current_row_cible = 2

    stats = {"VERT": 0, "ORANGE": 0, "ROUGE": 0}

    for op, (statut, detail) in zip(operations, evaluations):
        if not op["is_op"]:
            ws_extrait.append(op["raw_row"] + ["", ""])
            current_row_extrait += 1
            continue

        stats[statut] = stats.get(statut, 0) + 1
        fill = (
            FILL_VERT
            if statut == "VERT"
            else FILL_ORANGE
            if statut == "ORANGE"
            else FILL_ROUGE
        )

        ligne_extrait = op["raw_row"] + [statut, detail]
        ws_extrait.append(ligne_extrait)
        for col_i in range(1, len(ligne_extrait) + 1):
            ws_extrait.cell(row=current_row_extrait, column=col_i).fill = fill
        current_row_extrait += 1

        # Copie toute la ligne pour les opérations ORANGE et ROUGE
        if statut in ("ORANGE", "ROUGE"):
            ligne_cible = op["raw_row"] + [statut]
            ws_a_traiter.append(ligne_cible)
            for col_i in range(1, len(ligne_cible) + 1):
                ws_a_traiter.cell(row=current_row_cible, column=col_i).fill = fill
            current_row_cible += 1

    for ws in (ws_extrait, ws_a_traiter):
        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = max(
                (len(str(c.value)) for c in col if c.value is not None), default=10
            )
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 55)

    wb_out.save(args.sortie)
    print(f"Réconciliation terminée -> {args.sortie}")
    print(f"Vert (comptabilisées)           : {stats['VERT']}")
    print(f"Orange (doute / à vérifier)     : {stats['ORANGE']}")
    print(f"Rouge (non trouvées)            : {stats['ROUGE']}")
    print(
        f"Nouvelle feuille '{args.feuille}' créée avec "
        f"{stats['ORANGE'] + stats['ROUGE']} ligne(s) (ORANGE + ROUGE)."
    )


if __name__ == "__main__":
    executer_reconciliation(parse_args())