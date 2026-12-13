import argparse
import csv
import io
import os
import re
import unicodedata
from datetime import datetime
from difflib import SequenceMatcher

import openpyxl
import pandas as pd
from openpyxl.styles import PatternFill

# ==============================================================================
# PARAMÈTRES PAR DÉFAUT
# ==============================================================================
DEFAULT_EXTRAIT = "compte_courant_261021_261213.xlsx"
DEFAULT_JOURNAL = "comptabilite-journal-20261213101221.xlsx"
DEFAULT_NOUVELLE_FEUILLE = "Operations_Non_Comptabilisees"

SEUIL_VERT = 0.72    # Correspondance jugée fiable (date + montant + tiers/libellé)
SEUIL_ORANGE = 0.40  # Doute : correspondance partielle
TOLERANCE_JOURS = 3  # Écart de jours accepté entre date opération et date journal

FILL_VERT = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_ROUGE = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_ORANGE = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")


# ==============================================================================
# ANALYSE DES ARGUMENTS EN LIGNE DE COMMANDE
# ==============================================================================
def parse_args():
    parser = argparse.ArgumentParser(
        description="Réconcilie un extrait de compte courant avec un journal comptable."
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
        help=f"Nom de la feuille pour les opérations non comptabilisées (défaut : {DEFAULT_NOUVELLE_FEUILLE})",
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
        "--tolerance-jours",
        type=int,
        default=TOLERANCE_JOURS,
        help=f"Écart maximal de jours accepté (défaut : {TOLERANCE_JOURS})",
    )
    args = parser.parse_args()

    if not args.sortie:
        base, _ = os.path.splitext(args.extrait)
        args.sortie = f"{base}_rapproche.xlsx"

    return args


# ==============================================================================
# FONCTIONS UTILITAIRES DE NORMALISATION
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
    """Convertit une date (datetime, string JJ/MM/AAAA ou AAAA-MM-JJ) en date."""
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
    """Convertit un montant en float positif (valeur absolue) pour comparaison."""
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


# ==============================================================================
# CHARGEMENT DES FICHIERS
# ==============================================================================
def charger_journal(chemin: str) -> pd.DataFrame:
    """Charge le journal comptable et repère automatiquement la ligne d'en-tête."""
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
    col_emetteur = next(
        (c for c in df.columns if "emetteur" in normaliser_texte(c)), None
    )

    records = []
    for _, row in df.iterrows():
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

        records.append(
            {
                "date": dt,
                "montant": mnt,
                "libelle": lib,
                "tiers": tiers,
            }
        )

    return pd.DataFrame(records)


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
# LOGIQUE DE RÉCONCILIATION
# ==============================================================================
def evaluer_operation(
    op_date,
    op_valeur,
    op_montant,
    op_libelle,
    journal_df: pd.DataFrame,
    seuil_vert: float,
    seuil_orange: float,
    tolerance_jours: int,
):
    if op_montant is None or journal_df.empty:
        return "ROUGE"

    candidats = journal_df[(journal_df["montant"] - op_montant).abs() <= 0.01]
    if candidats.empty:
        return "ROUGE"

    meilleur_statut = "ROUGE"
    dates_op = [d for d in (op_date, op_valeur) if d is not None]

    for _, jrow in candidats.iterrows():
        if dates_op and jrow["date"] is not None:
            ecart_jours = min(abs((d - jrow["date"]).days) for d in dates_op)
        else:
            ecart_jours = 999

        score_tiers = similarite_texte(op_libelle, jrow["tiers"]) if jrow["tiers"] else 0.0
        score_lib = similarite_texte(op_libelle, jrow["libelle"]) if jrow["libelle"] else 0.0
        score_txt = max(score_tiers, score_lib)

        if ecart_jours <= tolerance_jours:
            score_date = 1.0 - (ecart_jours / (tolerance_jours + 1)) * 0.25
        elif ecart_jours <= 10:
            score_date = 0.45
        else:
            score_date = 0.0

        score_global = 0.35 * score_date + 0.65 * score_txt

        if ecart_jours <= tolerance_jours and score_global >= seuil_vert:
            meilleur_statut = "VERT"
        elif meilleur_statut != "VERT":
            if (ecart_jours <= 10 and score_global >= seuil_orange) or (
                ecart_jours <= tolerance_jours and op_montant > 0
            ):
                meilleur_statut = "ORANGE"

    return meilleur_statut


def executer_reconciliation(args):
    journal_df = charger_journal(args.journal)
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

    wb_out = openpyxl.Workbook()
    ws_extrait = wb_out.active
    ws_extrait.title = "Extrait_Rapproche"
    ws_manquantes = wb_out.create_sheet(title=args.feuille)

    current_row_extrait = 1
    for r in range(header_idx):
        ws_extrait.append(lignes_extrait[r])
        current_row_extrait += 1

    ws_extrait.append(headers + ["STATUT_RAPPROCHEMENT"])
    current_row_extrait += 1
    ws_manquantes.append(headers)

    stats = {"VERT": 0, "ORANGE": 0, "ROUGE": 0}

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

        if dt_op is None and mnt_op is None and not lib_norm:
            ws_extrait.append(list(row) + [""])
            current_row_extrait += 1
            continue

        statut = evaluer_operation(
            dt_op,
            dt_val,
            mnt_op,
            lib_norm,
            journal_df,
            args.seuil_vert,
            args.seuil_orange,
            args.tolerance_jours,
        )
        stats[statut] = stats.get(statut, 0) + 1

        ligne_complete = list(row) + [statut]
        ws_extrait.append(ligne_complete)

        fill = (
            FILL_VERT
            if statut == "VERT"
            else FILL_ORANGE
            if statut == "ORANGE"
            else FILL_ROUGE
        )
        for col_i in range(1, len(ligne_complete) + 1):
            ws_extrait.cell(row=current_row_extrait, column=col_i).fill = fill

        if statut == "ROUGE":
            ws_manquantes.append(list(row))

        current_row_extrait += 1

    for ws in (ws_extrait, ws_manquantes):
        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = max(
                (len(str(c.value)) for c in col if c.value is not None), default=10
            )
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 55)

    wb_out.save(args.sortie)
    print(f"Réconciliation terminée -> {args.sortie}")
    print(f"Vert (comptabilisées) : {stats['VERT']}")
    print(f"Orange (doute)        : {stats['ORANGE']}")
    print(f"Rouge (non trouvées)  : {stats['ROUGE']}")
    print(f"Nouvelle feuille '{args.feuille}' créée avec {stats['ROUGE']} ligne(s).")


if __name__ == "__main__":
    executer_reconciliation(parse_args())