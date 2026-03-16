from __future__ import annotations

from typing import Dict, List, Tuple

import numpy as np
import pandas as pd


EXPECTED_COLUMNS = {
    "loan_id": [
        "n°prêt",
        "n_pret",
        "loan_id",
        "id_pret",
        "no_pret",
        "numero de pret",
        "numéro de prêt",
        "num_pret",
        "num pret",
        "code pret",
        "code_pret",
        "ref pret",
        "reference pret",
        "reference pret",
        "reference_pret",
        "numero de pr",
        "numéro de pr",
        "libellé organisme",
        "libelle organisme"
    ],
    "name": ["nom", "name", "client", "beneficiaire"],
    "grant_date": [
        "date octroi",
        "date d'octroi",
        "date oct.",
        "date_octroi",
        "grant_date",
        "date_deblocage",
        "date deblocage",
        "date de déblocage",
        "date deboclage",
        "date de deblocage",
        "date de debloc.",
        "date debloc.",
        "disbursement_date",
        "start_date",
        "date de deb",
    ],
    "month": ["mois", "month", "periode", "periode de pai", "période de pai", "période de paie", "periode de paie"],
    "amount": [
        "montant du prelevemnt",
        "montant du prélèvement",
        "montant du preleverm",
        "mnt prelevement",
        "mnt prélèvement",
        "mensualite",
        "mensualité",
        "montant mensuel",
        "montant",  # générique, à garder en dernier
        "amount",
        "paiement",
        "payment",
    ],
}


def _normalize(s: str) -> str:
    s = s.strip().lower()
    # remplacements simples pour accents courants
    s = (
        s.replace("é", "e")
        .replace("è", "e")
        .replace("ê", "e")
        .replace("à", "a")
        .replace("ô", "o")
        .replace("û", "u")
        .replace("ù", "u")
        .replace("ï", "i")
        .replace("î", "i")
        .replace("ç", "c")
    )
    return s


def detect_columns(df: pd.DataFrame) -> Dict[str, str]:
    """
    Essaie de retrouver les colonnes fonctionnelles dans un DataFrame.

    Retourne un dict:
    {
        "loan_id": "N°Prêt",
        "name": "Nom",
        "grant_date": "Date octroi",
        "month": "Mois",
        "amount": "Montant",
    }
    Lève ValueError si une colonne obligatoire est introuvable.
    """
    # Affiche la liste des colonnes pour déboguer dans le terminal
    print("Colonnes détectées dans le fichier :")
    print(df.columns.tolist())

    # Nettoyer les espaces vides autour des noms de colonnes
    df.columns = df.columns.astype(str).str.strip()

    norm_columns = {_normalize(c): c for c in df.columns}
    mapping: Dict[str, str] = {}

    for logical, candidates in EXPECTED_COLUMNS.items():
        found = None
        for cand in candidates:
            key = _normalize(cand)
            # rechercher une colonne qui contient complètement le candidat
            for norm_name, real_name in norm_columns.items():
                if key == norm_name or key in norm_name:
                    found = real_name
                    break
            if found:
                break

        # Fallback plus générique pour grant_date si rien n'a été trouvé
        if not found and logical == "grant_date":
            for norm_name, real_name in norm_columns.items():
                if "date" in norm_name and all(
                    bad not in norm_name for bad in ["mois", "month", "periode"]
                ):
                    found = real_name
                    break

        if not found:
            raise ValueError(
                f"Impossible de trouver '{logical}'. "
                f"Vos colonnes exactes sont : {df.columns.tolist()}"
            )
        mapping[logical] = found

    return mapping


def parse_month_series(s: pd.Series) -> Tuple[pd.Series, List[str]]:
    """
    Transforme une colonne 'mois' (texte ou date) en valeurs datetime mensuelles
    et retourne aussi la version texte qui sera utilisée comme en-tête.
    """
    # Première tentative : parser comme dates
    parsed = pd.to_datetime(s, errors="coerce", dayfirst=True)

    # Pour les formats type 'Jan-18' c'est censé fonctionner directement,
    # mais si tout est NaT, on laisse tel quel et triera alphabétiquement.
    if parsed.notna().any():
        # Normaliser au premier jour du mois
        parsed = parsed.dt.to_period("M").dt.to_timestamp()
        labels = parsed.dt.strftime("%b-%y")
        return parsed, labels.tolist()
    else:
        # Fallback : pas de conversion fiable, garder le texte brut
        return s.astype(str), s.astype(str).tolist()


def build_pivot_table(
    df: pd.DataFrame,
    col_map: Dict[str, str],
    fill_with_zero: bool = True,
) -> Tuple[pd.DataFrame, Dict[str, float]]:
    """
    Construit le tableau horizontal (pivot) et renvoie aussi les statistiques.

    - index : (loan_id, name, grant_date)
    - colonnes : mois (triés chronologiquement si possible)
    - valeurs : somme des montants
    """
    work = df.copy()

    # Détecter la colonne Matricule si elle existe (nom tolérant à la casse/accents)
    matricule_col = None
    for c in work.columns:
        norm_c = _normalize(c)
        if any(key in norm_c for key in ["matricule", "matricul", "matric"]):
            matricule_col = c
            break

    # Construire une colonne "Nom et prénom" si possible
    name_col = col_map["name"]
    first_name_col = None
    for c in work.columns:
        if "prenom" in _normalize(c):
            first_name_col = c
            break
    if first_name_col is not None:
        work["Nom et prénom"] = (
            work[name_col].astype(str).str.strip()
            + " "
            + work[first_name_col].astype(str).str.strip()
        ).str.strip()
        name_index_col = "Nom et prénom"
    else:
        name_index_col = name_col

    # Normaliser le type de date octroi
    work[col_map["grant_date"]] = pd.to_datetime(
        work[col_map["grant_date"]], errors="coerce", dayfirst=True
    )

    # Les mois sont déjà sous forme de codes type MT202001, on les garde tels quels
    month_col = col_map["month"]
    work[month_col] = work[month_col].astype(str)

    # Construire le pivot : une cellule = somme des Montant du Prelevemnt pour ce prêt et ce mois
    pivot = pd.pivot_table(
        work,
        index=[
            col_map["loan_id"],
            name_index_col,
            col_map["grant_date"],
        ],
        columns=month_col,
        values=col_map["amount"],
        aggfunc="sum",
        fill_value=0.0,
    )

    # Colonnes de mois dans l'ordre croissant (MTYYYYMM se trie bien alphabétiquement)
    month_columns = sorted(work[month_col].unique().tolist())
    month_columns = [c for c in month_columns if c in pivot.columns]
    pivot = pivot.reindex(columns=month_columns)

    # Ajouter des colonnes supplémentaires au niveau du prêt si elles existent
    # (par exemple : Matricule, Montant initial, Montant du Prélèvement)
    extra_cols: List[str] = []
    if matricule_col is not None and matricule_col in work.columns:
        extra_cols.append(matricule_col)
    # Chercher la colonne Montant initial et Prélèvement par mots-clés
    montant_initial_col = None
    montant_prelev_col = None
    for c in work.columns:
        nc = _normalize(c)
        if "initial" in nc and "montant" in nc:
            montant_initial_col = c
        elif "prelevemnt" in nc or "prelevermnt" in nc or "prelevement" in nc or "prélèvement" in nc:
            if "montant" in nc:
                montant_prelev_col = c

    if montant_initial_col:
        extra_cols.append(montant_initial_col)
    if montant_prelev_col:
        extra_cols.append(montant_prelev_col)

    if extra_cols:
        group_keys = [col_map["loan_id"], name_index_col, col_map["grant_date"]]
        extra_df = (
            work.groupby(group_keys, dropna=False)[extra_cols].first()
        )
        pivot = extra_df.join(pivot, how="right")

    # Calculs statistiques uniquement sur les colonnes de mois (montants prélevés)
    numeric_month = pivot[month_columns].astype(float)
    total_by_loan = numeric_month.sum(axis=1)
    total_by_month = numeric_month.sum(axis=0)
    overall_sum = float(total_by_loan.sum())
    overall_mean = float(
        overall_sum / numeric_month.size if numeric_month.size > 0 else 0.0
    )

    # Ajouter total par prêt comme colonne
    pivot["Total général"] = total_by_loan

    # Remettre un nom propre pour l'index (adapté au fichier final souhaité)
    pivot.index.set_names(["N°Prêt", "Nom et prénom", "Date de début"], inplace=True)

    # Remettre à plat
    result = pivot.reset_index()

    # Renommer les colonnes dynamiques détectées vers nos standards pour le formatter
    rename_dict = {}
    if matricule_col is not None and matricule_col in result.columns:
        rename_dict[matricule_col] = "Matricule"
    if montant_initial_col is not None and montant_initial_col in result.columns:
        rename_dict[montant_initial_col] = "Montant initial"
    if montant_prelev_col is not None and montant_prelev_col in result.columns:
        rename_dict[montant_prelev_col] = "Montant du Prélèvement"
        
    if rename_dict:
        result.rename(columns=rename_dict, inplace=True)

    # Calcul du reste à recouvrer : Montant initial - Total général
    if "Montant initial" in result.columns:
        result["Reste à recouvrer"] = result["Montant initial"] - result["Total général"]

    # Mettre à jour les stats avec les nouveaux totaux
    stats = {
        "total_par_pret": float(total_by_loan.sum()),
        "total_par_mois": total_by_month.to_dict(),
        "somme_totale": float(overall_sum),
        "moyenne_paiements": float(overall_mean),
        "nb_lignes_source": int(len(df)),
        "nb_prets": int(result.shape[0]),
    }

    # Organiser les colonnes dans l'ordre souhaité
    desired_prefix = [
        "N°Prêt",
        "Date de début",
        "Matricule",
        "Nom et prénom",
        "Montant initial",
        "Montant du Prélèvement",
        "Total général",
        "Reste à recouvrer",
    ]
    existing_prefix = [c for c in desired_prefix if c in result.columns]

    # Colonnes de mois dans le résultat
    month_in_result = [c for c in month_columns if c in result.columns]

    # 1. Définir les colonnes à exclure
    excluded = set(existing_prefix + month_in_result)

    # 2. Filtrer et dédupliquer les colonnes d'un coup
    # On ne garde que les colonnes non présentes dans 'excluded' 
    # et on supprime les doublons de noms de colonnes restants
    result = result.loc[:, ~result.columns.duplicated()]
    remaining_cols = [c for c in result.columns if c not in excluded]

    # 3. Réorganiser ou nettoyer le DataFrame final si nécessaire
    result = result[list(existing_prefix + month_in_result) + remaining_cols]

    return result, stats

 
