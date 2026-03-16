from __future__ import annotations

from io import BytesIO
import re
from typing import Any, Dict

import pandas as pd
from openpyxl.utils import get_column_letter

def _format_month_name(col_name: str) -> str:
    """Transforme MT202201 ou 202201 en 'janvier 2022'."""
    val = str(col_name).strip()
    match = re.search(r'(20\d{2})(\d{2})', val)
    if match:
        year = match.group(1)
        month_num = int(match.group(2))
        months = ["janvier", "février", "mars", "avril", "mai", "juin", 
                  "juillet", "août", "septembre", "octobre", "novembre", "décembre"]
        if 1 <= month_num <= 12:
            return f"{months[month_num - 1]} {year}"
    return val

def _autofit_columns(ws) -> None:
    """
    Ajuste automatiquement la largeur des colonnes sur une feuille openpyxl.
    """
    for column_cells in ws.columns:
        max_length = 0
        column = column_cells[0].column  # index numérique
        for cell in column_cells:
            value = cell.value
            if value is None:
                continue
            length = len(str(value))
            if length > max_length:
                max_length = length
        adjusted = max_length + 2
        ws.column_dimensions[get_column_letter(column)].width = adjusted


def build_excel_file(
    pivot_df: pd.DataFrame,
    stats: Dict[str, Any],
) -> BytesIO:
    """
    Construit un fichier Excel répondant à la structure finale de suivi de prêt:
    - Sépare les mois par années et crée un bilan de fin d'année pour chaque année.
    - Le solde de fin d'année N devient le solde de début d'année N+1.
    """
    output = BytesIO()

    cols_base = ["Matricule", "Nom et prénom", "Date de début", "Montant initial", "Montant du Prelevemnt"]
    for c in cols_base:
        if c not in pivot_df.columns:
            pivot_df[c] = ""
            
    month_columns = [c for c in pivot_df.columns if c not in cols_base and c not in ["N°Prêt", "Total général", "Reste à recouvrer"]]
    
    # Grouper les mois par année (ex: MT202112 -> 2021)
    from collections import defaultdict
    years_dict = defaultdict(list)
    for m in month_columns:
        match = re.search(r'(20\d{2})', str(m))
        if match:
            y = match.group(1)
        else:
            y = "Autres"
        years_dict[y].append(m)
        
    sorted_years = sorted(years_dict.keys())
    
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        workbook = writer.book
        ws = workbook.create_sheet("Suivi_Prets_Annuel")
        workbook.active = ws
        
        # --- LIGNE 1 : EN-TÊTES ---
        headers = [
            "Matricule", 
            "Nom et Prénom", 
            "Date début", 
            "Montant initial", 
            "Montant prélèvement"
        ]
        
        # On calcule les indices des colonnes pour pouvoir faire les formules Excel
        # Actuellement, on a 5 colonnes de base (A à E)
        col_idx = 6 # Commence à F
        
        year_cols_info = {} # Pour garder trace des colonnes de chaque année
        
        for year in sorted_years:
            headers.append(f"Solde début {year}")
            solde_debut_idx = col_idx
            col_idx += 1
            
            months_of_year = years_dict[year]
            
            # Formater les mois pour l'affichage (ex: MT202201 -> janvier 2022)
            formatted_months = [_format_month_name(m) for m in months_of_year]
            headers.extend(formatted_months)
            
            start_month_idx = col_idx
            end_month_idx = col_idx + len(months_of_year) - 1
            col_idx += len(months_of_year)
            
            headers.append(f"Cumul {year}")
            cumul_idx = col_idx
            col_idx += 1
            
            headers.append(f"Solde fin {year}")
            solde_fin_idx = col_idx
            col_idx += 1
            
            year_cols_info[year] = {
                "debut": solde_debut_idx,
                "start_m": start_month_idx,
                "end_m": end_month_idx,
                "cumul": cumul_idx,
                "fin": solde_fin_idx,
             }
             
        # Bilan Global
        first_year_int = int(sorted_years[0]) if sorted_years and sorted_years[0].isdigit() else 2020
        last_year_int = int(sorted_years[-1]) if sorted_years and sorted_years[-1].isdigit() else 2020
        
        col_solde_global_idx = col_idx
        headers.append(f"Solde au 31/12/{first_year_int - 1}")
        col_idx += 1
        
        col_total_general_idx = col_idx
        headers.append("Total général")
        col_idx += 1
        
        col_reste_global_idx = col_idx
        headers.append(f"reste à recouvrer 31/12/{last_year_int}")
        col_idx += 1
        
        # Colonne finale
        headers.append("Statut Final")
        statut_idx = col_idx
        
        ws.append(headers)
        
        # Filtres et Panneaux figés
        ws.auto_filter.ref = f"A1:{get_column_letter(statut_idx)}{len(pivot_df) + 1}"
        ws.freeze_panes = "F2"
        
        # --- DONNÉES ---
        for idx in range(len(pivot_df)):
            row_df = pivot_df.iloc[idx]
            excel_row = idx + 2  # Excel row is 1-indexed, +1 for header
            
            matricule = row_df.get("Matricule", "")
            nom_prenom = row_df.get("Nom et prénom", "")
            date_debut = row_df.get("Date de début", "")
            if pd.isna(date_debut): date_debut = ""
            elif isinstance(date_debut, pd.Timestamp): date_debut = date_debut.strftime("%d/%m/%Y")
            
            try:
                mnt_initial = abs(float(row_df.get("Montant initial", 0)))
                if pd.isna(mnt_initial): mnt_initial = 0.0
            except:
                mnt_initial = 0.0
                
            try:
                mnt_prelev = abs(float(row_df.get("Montant du Prelevemnt", 0)))
                if pd.isna(mnt_prelev): mnt_prelev = 0.0
            except:
                mnt_prelev = 0.0
            
            row_data = [
                matricule,
                nom_prenom,
                date_debut,
                mnt_initial,
                mnt_prelev
            ]
            
            previous_fin_col = None
            
            # Années
            for year in sorted_years:
                info = year_cols_info[year]
                
                # Formule Solde début : D(Montant) si lère année, sinon Solde fin année précédente
                if previous_fin_col is None:
                    solde_debut_formule = f"=D{excel_row}"
                else:
                    prev_col_lettre = get_column_letter(previous_fin_col)
                    solde_debut_formule = f"={prev_col_lettre}{excel_row}"
                    
                row_data.append(solde_debut_formule)
                
                # Mois
                for m_col in years_dict[year]:
                    try:
                        val_mois = abs(float(row_df.get(m_col, 0)))
                        if pd.isna(val_mois): val_mois = 0.0
                    except:
                        val_mois = 0.0
                    row_data.append(val_mois)
                
                # Formule Cumul Annuel
                s_col = get_column_letter(info['start_m'])
                e_col = get_column_letter(info['end_m'])
                if info['start_m'] <= info['end_m']:
                    cumul_formule = f"=SUM({s_col}{excel_row}:{e_col}{excel_row})"
                else:
                    cumul_formule = "0"
                row_data.append(cumul_formule)
                
                # Formule Solde fin : (Solde début) - (Cumul annuel)
                deb_col = get_column_letter(info['debut'])
                cum_col = get_column_letter(info['cumul'])
                fin_formule = f"={deb_col}{excel_row} - {cum_col}{excel_row}"
                row_data.append(fin_formule)
                
                # Mémoriser la colonne de fin pour la lier comme début de l'année suivante !
                previous_fin_col = info['fin']
            
            # --- Bilan Global ---
            # Solde initial global = colonne D (Montant initial)
            row_data.append(f"=D{excel_row}")
            
            # Total général : somme de tous les cumuls (si existant)
            if len(year_cols_info) > 0:
                cumuls_addresses = [f"{get_column_letter(y_info['cumul'])}{excel_row}" for y_info in year_cols_info.values()]
                tot_gen_formule = f"=SUM({','.join(cumuls_addresses)})"
            else:
                tot_gen_formule = "0"
            row_data.append(tot_gen_formule)
            
            # Reste à recouvrer = Solde global - Total global
            solde_glob_col = get_column_letter(col_solde_global_idx)
            tot_gen_col = get_column_letter(col_total_general_idx)
            reste_formule = f"={solde_glob_col}{excel_row} - {tot_gen_col}{excel_row}"
            row_data.append(reste_formule)
            
            # Statut final basé sur le Reste Global (Détection d'erreur/sur-prélèvement)
            reste_col_lettre = get_column_letter(col_reste_global_idx)
            statut_formule = f'=IF({reste_col_lettre}{excel_row}=0, "Fini prêt terminé", IF({reste_col_lettre}{excel_row}<0, "⚠️ خطأ: اقتطاع زائد!", "متبقي " & {reste_col_lettre}{excel_row} & " دج"))'
            
            row_data.append(statut_formule)
            ws.append(row_data)
            
            # Formatage des montants
            acc_format = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
            ws.cell(row=excel_row, column=4).number_format = acc_format # Montant init
            ws.cell(row=excel_row, column=5).number_format = acc_format # Montant prel
            for y_info in year_cols_info.values():
                ws.cell(row=excel_row, column=y_info['debut']).number_format = acc_format
                ws.cell(row=excel_row, column=y_info['cumul']).number_format = acc_format
                ws.cell(row=excel_row, column=y_info['fin']).number_format = acc_format
                for m_idx in range(y_info['start_m'], y_info['end_m'] + 1):
                    ws.cell(row=excel_row, column=m_idx).number_format = acc_format
                    
            ws.cell(row=excel_row, column=col_solde_global_idx).number_format = acc_format
            ws.cell(row=excel_row, column=col_total_general_idx).number_format = acc_format
            ws.cell(row=excel_row, column=col_reste_global_idx).number_format = acc_format
                    
        # --- LIGNE DES TOTAUX ---
        total_row = len(pivot_df) + 2
        total_data = ["", "TOTAL GENERIQUE", ""] # 3 colonnes vides au debut
        
        # On insère les sommes (en respectant les index, c'est mieux avec ws.cell)
        ws.append(total_data)
        
        # Totaux manuels via cellule pour être sûr de l'index exact (D=4 -> Montant initial)
        acc_format = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
        ws.cell(row=total_row, column=4, value=f"=SUM(D2:D{total_row-1})").number_format = acc_format
        # E=5 -> Montant prelevement
        ws.cell(row=total_row, column=5, value=f"=SUM(E2:E{total_row-1})").number_format = acc_format
        
        for y_info in year_cols_info.values():
            # Total Solde début de l'année
            col_debut = get_column_letter(y_info['debut'])
            ws.cell(row=total_row, column=y_info['debut'], value=f"=SUM({col_debut}2:{col_debut}{total_row-1})").number_format = acc_format
            
            # Totaux des mois
            for m_idx in range(y_info['start_m'], y_info['end_m'] + 1):
                col_m = get_column_letter(m_idx)
                ws.cell(row=total_row, column=m_idx, value=f"=SUM({col_m}2:{col_m}{total_row-1})").number_format = acc_format
                
            # Total Cumul
            col_cumul = get_column_letter(y_info['cumul'])
            ws.cell(row=total_row, column=y_info['cumul'], value=f"=SUM({col_cumul}2:{col_cumul}{total_row-1})").number_format = acc_format
            
            # Total Solde fin de l'année
            col_fin = get_column_letter(y_info['fin'])
            ws.cell(row=total_row, column=y_info['fin'], value=f"=SUM({col_fin}2:{col_fin}{total_row-1})").number_format = acc_format
            
        # Totaux du Bilan Global
        ws.cell(row=total_row, column=col_solde_global_idx, value=f"=SUM({get_column_letter(col_solde_global_idx)}2:{get_column_letter(col_solde_global_idx)}{total_row-1})").number_format = acc_format
        ws.cell(row=total_row, column=col_total_general_idx, value=f"=SUM({get_column_letter(col_total_general_idx)}2:{get_column_letter(col_total_general_idx)}{total_row-1})").number_format = acc_format
        ws.cell(row=total_row, column=col_reste_global_idx, value=f"=SUM({get_column_letter(col_reste_global_idx)}2:{get_column_letter(col_reste_global_idx)}{total_row-1})").number_format = acc_format
        
        # Coloration des colonnes globales (comme dans le screenshot!)
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        center_aligned = Alignment(horizontal='center', vertical='center')

        fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        fill_green = PatternFill(start_color="A2D149", end_color="A2D149", fill_type="solid") # vert clair
        fill_light_blue = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid") # bleu clair pour solde debut, etc
        fill_light_gray = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        fill_cumul = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid") # bleu-gris clair pour Cumul
        fill_total_row = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid") # orange/jaune foncé pour le total
        fill_end_year = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # orange clair pour fin d'année
        font_bold = Font(bold=True)
        
        font_header_blue = Font(bold=True, color="002060") # Bleu foncé pour le texte des titres
        
        # Coloration des colonnes annuelles spécifiques (cumul en gris, soldes en bleu clair)
        for y_info in year_cols_info.values():
            col_d = y_info['debut']
            col_c = y_info['cumul']
            col_f = y_info['fin']
            
            ws.cell(row=1, column=col_d).font = font_header_blue
            ws.cell(row=1, column=col_c).font = font_header_blue
            ws.cell(row=1, column=col_f).font = font_header_blue
            
            for r in range(1, total_row):
                ws.cell(row=r, column=col_d).fill = fill_light_blue
                ws.cell(row=r, column=col_c).fill = fill_cumul
                ws.cell(row=r, column=col_f).fill = fill_end_year
        
        # Titre (Ligne 1) pour Bilan Global
        ws.cell(row=1, column=col_solde_global_idx).fill = fill_yellow
        ws.cell(row=1, column=col_solde_global_idx).font = font_bold
        ws.cell(row=1, column=col_total_general_idx).font = font_bold
        ws.cell(row=1, column=col_reste_global_idx).fill = fill_green
        ws.cell(row=1, column=col_reste_global_idx).font = font_bold
        
        # Données du Bilan Global et formatage conditionnel
        from openpyxl.formatting.rule import CellIsRule
        fill_red = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid") # rouge clair pour erreurs
        font_red = Font(color="9C0006")
        fill_green_status = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid") # vert pour terminé
        
        # Règle pour détecter un reste à recouvrer Négatif (Alerte: on lui a trop coupé)
        reste_range = f"{get_column_letter(col_reste_global_idx)}2:{get_column_letter(col_reste_global_idx)}{total_row-1}"
        ws.conditional_formatting.add(
            reste_range,
            CellIsRule(operator='lessThan', formula=['0'], stopIfTrue=True, fill=fill_red, font=font_red)
        )
        
        # Règle pour le statut "Fini prêt terminé"
        statut_range = f"{get_column_letter(statut_idx)}2:{get_column_letter(statut_idx)}{total_row-1}"
        ws.conditional_formatting.add(
            statut_range,
            CellIsRule(operator='equal', formula=['"Fini prêt terminé"'], stopIfTrue=True, fill=fill_green_status, font=Font(color="006100", bold=True))
        )
        
        for r in range(2, total_row + 1):
            ws.cell(row=r, column=col_solde_global_idx).fill = fill_yellow
            if r < total_row: # ne pas écraser la couleur totale de la dernière ligne
                ws.cell(row=r, column=col_reste_global_idx).fill = fill_green

        # Ajout des bordures à toutes les cellules et des alignements
        for r in range(1, total_row + 1):
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=r, column=c)
                try:
                    cell.border = thin_border
                    if r == 1 or isinstance(cell.value, str):
                        cell.alignment = center_aligned
                except:
                    pass

        # Coloration de la ligne entière TOTAL GENERIQUE
        for c in range(1, ws.max_column + 1):
            ws.cell(row=total_row, column=c).fill = fill_total_row
            ws.cell(row=total_row, column=c).font = font_bold
            
        # --- TABLEAU RÉCAPITULATIF MENSUEL EN BAS ---
        recap_start_row = total_row + 3
        ws.cell(row=recap_start_row, column=2, value="RÉCAPITULATIF DES ENCAISSEMENTS MENSUELS").font = font_bold
        ws.cell(row=recap_start_row, column=2).fill = fill_total_row
        
        ws.cell(row=recap_start_row + 1, column=2, value="Mois").font = font_bold
        ws.cell(row=recap_start_row + 1, column=3, value="Total Encaissé").font = font_bold
        
        current_recap_row = recap_start_row + 2
        for year in sorted_years:
            if year in year_cols_info:
                y_info = year_cols_info[year]
                months_of_year = years_dict[year]
                for i, m_idx in enumerate(range(y_info['start_m'], y_info['end_m'] + 1)):
                    mois_nom = _format_month_name(months_of_year[i])
                    # Cellule Nom du mois
                    ws.cell(row=current_recap_row, column=2, value=mois_nom)
                    # Cellule Valeur (copier la valeur depuis la ligne du Total Générique)
                    col_lettre = get_column_letter(m_idx)
                    ws.cell(row=current_recap_row, column=3, value=f"={col_lettre}{total_row}").number_format = acc_format
                    
                    current_recap_row += 1
        # --- SECTION ANOMALIES (DÉPASSEMENTS) ---
        anomalies_start_row = current_recap_row + 2
        ws.cell(row=anomalies_start_row, column=2, value="⚠️ ANOMALIES & DÉPASSEMENTS (Alerte)").font = font_bold
        ws.cell(row=anomalies_start_row, column=2).fill = fill_red
        ws.cell(row=anomalies_start_row, column=2).font = Font(color="FFFFFF", bold=True)
        
        ws.cell(row=anomalies_start_row + 1, column=2, value="Nom et Prénom").font = font_bold
        ws.cell(row=anomalies_start_row + 1, column=3, value="Montant Accordé").font = font_bold
        ws.cell(row=anomalies_start_row + 1, column=4, value="Total Prélevé").font = font_bold
        ws.cell(row=anomalies_start_row + 1, column=5, value="Dépassement (Surplus)").font = font_bold
        
        current_anomalie_row = anomalies_start_row + 2
        has_anomalies = False
        
        for idx in range(len(pivot_df)):
            row_df = pivot_df.iloc[idx]
            
            # Recalculer le total en Python pour identifier les anomalies à afficher
            try:
                mnt_initial = abs(float(row_df.get("Montant initial", 0)))
                if pd.isna(mnt_initial): mnt_initial = 0.0
            except:
                mnt_initial = 0.0
                
            total_preleve = 0.0
            for m_col in month_columns:
                try:
                    val = abs(float(row_df.get(m_col, 0)))
                    if not pd.isna(val):
                        total_preleve += val
                except:
                    pass
            
            reste = mnt_initial - total_preleve
            
            # Si le reste est négatif, c'est une anomalie (on a trop prélevé)
            if reste < -0.01: # -0.01 pour éviter les erreurs d'arrondi de float
                has_anomalies = True
                nom_prenom = row_df.get("Nom et prénom", "")
                if not nom_prenom:
                    nom_prenom = row_df.get("Matricule", "Inconnu")
                    
                ws.cell(row=current_anomalie_row, column=2, value=nom_prenom)
                ws.cell(row=current_anomalie_row, column=3, value=mnt_initial).number_format = "#,##0.00"
                ws.cell(row=current_anomalie_row, column=4, value=total_preleve).number_format = "#,##0.00"
                # Afficher le dépassement en positif
                ws.cell(row=current_anomalie_row, column=5, value=abs(reste)).number_format = "#,##0.00"
                ws.cell(row=current_anomalie_row, column=5).font = font_red
                
                current_anomalie_row += 1
                
        if not has_anomalies:
            ws.cell(row=current_anomalie_row, column=2, value="✅ Aucune anomalie détectée. Tous les prélèvements sont corrects.")
            ws.cell(row=current_anomalie_row, column=2).font = PatternFill(start_color="A2D149", end_color="A2D149", fill_type="solid")
            
        _autofit_columns(ws)
        
        if 'Sheet' in workbook.sheetnames:
            workbook.remove(workbook['Sheet'])
            
        # =====================================================================
        # DEUXIÈME FEUILLE : RÉSUMÉ & STATUT PAR EMPLOYÉ (Dashboard)
        # =====================================================================
        import math
        ws_resume = workbook.create_sheet("Résumé_Individuel")
        
        resume_headers = [
            "Matricule",
            "Nom et Prénom",
            "Montant du Prêt",
            "Mensualité",
            "Total Prélevé",
            "Reste à Payer",
            "Fin Estimée / Restant",
            "Statut",
            "Observations Complémentaires"
        ]
        ws_resume.append(resume_headers)
        
        # Style de l'en-tête
        for col_num in range(1, len(resume_headers) + 1):
            ws_resume.cell(row=1, column=col_num).font = font_bold
            ws_resume.cell(row=1, column=col_num).fill = fill_green # Une belle couleur
            ws_resume.cell(row=1, column=col_num).font = Font(color="FFFFFF", bold=True)
            ws_resume.cell(row=1, column=col_num).alignment = center_aligned
            ws_resume.cell(row=1, column=col_num).border = thin_border
            
        ws_resume.auto_filter.ref = f"A1:I{len(pivot_df) + 1}"
        ws_resume.freeze_panes = "C2"
            
        curr_res_row = 2
        
        for idx in range(len(pivot_df)):
            row_df = pivot_df.iloc[idx]
            nom = row_df.get("Nom et prénom", "")
            mat = row_df.get("Matricule", "")
            if not nom: nom = "Inconnu"
            
            try:
                mnt_initial = abs(float(row_df.get("Montant initial", 0)))
                if pd.isna(mnt_initial): mnt_initial = 0.0
            except:
                mnt_initial = 0.0
                
            try:
                mens = abs(float(row_df.get("Montant du Prélèvement", 0)))
                if pd.isna(mens): mens = 0.0
            except:
                mens = 0.0
                
            tot_p = 0.0
            for m_col in month_columns:
                try:
                    v = abs(float(row_df.get(m_col, 0)))
                    tot_p += v if not pd.isna(v) else 0.0
                except:
                    pass
                    
            reste = mnt_initial - tot_p
            
            # Logique de Statut & Observations
            obs = ""
            if abs(reste) < 0.01:
                statut_val = "✅ Terminé"
                fin_est = "Déjà fini"
            elif reste < -0.01:
                statut_val = "⚠️ DÉPASSEMENT"
                fin_est = "Alerte de sur-prélèvement"
                obs = f"Il a été prélevé {abs(reste):.2f} DA de trop !"
            else:
                statut_val = "⏳ En cours"
                if mens > 0:
                    nb_mois = math.ceil(reste / mens)
                    fin_est = f"Il reste {nb_mois} mois à payer"
                else:
                    fin_est = "Inconnu (Pas de mensualité fixe)"
                    obs = "Veuillez vérifier son montant de prélèvement"
                    
            if mnt_initial == 0:
                statut_val = "❓ Anormal"
                obs = "Montant du prêt initial est à 0 dans le fichier !"
                
            # Écriture dans la ligne
            ws_resume.cell(row=curr_res_row, column=1, value=mat)
            ws_resume.cell(row=curr_res_row, column=2, value=nom)
            ws_resume.cell(row=curr_res_row, column=3, value=mnt_initial).number_format = acc_format
            ws_resume.cell(row=curr_res_row, column=4, value=mens).number_format = acc_format
            ws_resume.cell(row=curr_res_row, column=5, value=tot_p).number_format = acc_format
            ws_resume.cell(row=curr_res_row, column=5).fill = fill_cumul
            ws_resume.cell(row=curr_res_row, column=6, value=reste).number_format = acc_format
            ws_resume.cell(row=curr_res_row, column=6).fill = fill_green
            ws_resume.cell(row=curr_res_row, column=7, value=fin_est)
            
            cell_statut = ws_resume.cell(row=curr_res_row, column=8, value=statut_val)
            ws_resume.cell(row=curr_res_row, column=9, value=obs)
            
            # Couleurs sur le statut
            if "Terminé" in statut_val:
                cell_statut.fill = fill_green_status
                cell_statut.font = Font(color="006100", bold=True)
            elif "DÉPASSEMENT" in statut_val:
                cell_statut.fill = fill_red
                cell_statut.font = font_red
                
            curr_res_row += 1
            
        # Ajout des bordures pour le résumé
        for r in range(2, curr_res_row):
            for c in range(1, len(resume_headers) + 1):
                cell = ws_resume.cell(row=r, column=c)
                try:
                    cell.border = thin_border
                except:
                    pass
            
        _autofit_columns(ws_resume)

    output.seek(0)
    return output

