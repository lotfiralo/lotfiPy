from __future__ import annotations

from io import BytesIO
from typing import Any, Dict, Tuple

import pandas as pd

from utils import build_pivot_table, detect_columns


def load_excel(file_obj: BytesIO | Any) -> pd.DataFrame:
    """
    Charge un fichier Excel et nettoie les premières lignes potentiellement vides
    avant de trouver les vrais en-têtes.
    """
    df = pd.read_excel(file_obj)
    
    # Nettoyer : supprimer les colonnes et lignes totalement vides
    df = df.dropna(how='all', axis=1).dropna(how='all', axis=0)
    
    # Si les colonnes s'appellent Unnamed, c'est que l'en-tête est plus bas
    if df.columns.astype(str).str.contains('Unnamed').all() or len([c for c in df.columns if 'Unnamed' in str(c)]) > len(df.columns) / 2:
        # Trouver la première ligne non-nulle qui ressemble à un en-tête
        first_valid_idx = df.first_valid_index()
        if first_valid_idx is not None:
            new_header = df.loc[first_valid_idx]
            df = df[1:]
            df.columns = new_header
            df = df.reset_index(drop=True)
            
    return df


def process_file(
    file_obj: BytesIO | Any,
    fill_with_zero: bool = True,
) -> Tuple[pd.DataFrame, Dict[str, Any], Dict[str, str]]:
    """
    Traite un fichier Excel complet :
    - charge les données
    - détecte les colonnes
    - construit le tableau pivot horizontal
    - calcule les statistiques

    Renvoie: (pivot_df, stats, column_mapping)
    """
    df = load_excel(file_obj)

    if df.empty:
        raise ValueError("Le fichier importé ne contient aucune donnée.")

    col_map = detect_columns(df)

    pivot_df, stats = build_pivot_table(df, col_map, fill_with_zero=fill_with_zero)

    return pivot_df, stats, col_map

