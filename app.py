from __future__ import annotations

from io import BytesIO

import streamlit as st

from data_processor import process_file
from excel_formatter import build_excel_file


st.set_page_config(
    page_title="Loan Excel Data Transformer",
    layout="wide",
)


def main() -> None:
    # Top bar decoration
    st.markdown(
        """
        <style>
        .decoration-bar {
            height: 6px;
            background: linear-gradient(90deg, #263E81 50%, #39A849 50%);
            margin-top: -2rem;
            margin-bottom: 2rem;
            border-radius: 3px;
        }
        h1 {
            color: #263E81 !important;
            text-align: center;
        }
        </style>
        <div class="decoration-bar"></div>
        """,
        unsafe_allow_html=True,
    )
    
    # Affichage du logo centré en haut
    col1, col2, col3 = st.columns([1.5, 1, 1.5])
    with col2:
        try:
            st.image("logo.png", use_container_width=True)
            st.markdown("<p style='text-align: center; font-weight: bold; font-size: 14px;'>RACHID.LOTFI@AT.DZ</p>", unsafe_allow_html=True)
        except Exception:
            pass # Si l'image n'est pas trouvée, continuer normalement
            
    st.markdown("<h1>Algérie Télécom - Suivi des Prêts</h1>", unsafe_allow_html=True)
    st.write(
        "Application pour convertir des données de prêts verticales en tableau horizontal "
        "et générer un fichier Excel prêt pour l'analyse."
    )

    st.markdown("---")

    # Paramètres de remplissage des cellules vides
    fill_choice = st.radio(
        "Remplissage des cellules vides dans le tableau converti :",
        options=["0", "Vide"],
        index=0,
        horizontal=True,
    )
    fill_with_zero = fill_choice == "0"

    # Bouton 1 : Importer un fichier Excel
    uploaded_file = st.file_uploader(
        "1. Importer un fichier Excel",
        type=["xlsx", "xls"],
    )

    pivot_df = None
    stats = None

    if "pivot_df" not in st.session_state:
        st.session_state["pivot_df"] = None
    if "stats" not in st.session_state:
        st.session_state["stats"] = None

    # Bouton 2 : Convertir les données
    convert_button = st.button("2. Convertir les données", type="primary")

    if convert_button:
        if uploaded_file is None:
            st.error("Veuillez d'abord importer un fichier Excel.")
        else:
            try:
                pivot_df, stats, col_map = process_file(
                    uploaded_file,
                    fill_with_zero=fill_with_zero,
                )
                st.session_state["pivot_df"] = pivot_df
                st.session_state["stats"] = stats

                st.success(
                    f"Conversion terminée. {stats.get('nb_lignes_source', 0)} lignes traitées, "
                    f"{stats.get('nb_prets', 0)} prêts."
                )
            except Exception as exc:  # noqa: BLE001
                st.error(f"Erreur lors de la conversion du fichier : {exc}")

    pivot_df = st.session_state.get("pivot_df")
    stats = st.session_state.get("stats")

    # Aperçu et indicateurs
    if pivot_df is not None and stats is not None:
        st.markdown("### Aperçu du tableau converti")
        st.dataframe(pivot_df, use_container_width=True)

        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Lignes source", stats.get("nb_lignes_source", 0))
        with col2:
            st.metric("Nombre de prêts", stats.get("nb_prets", 0))
        with col3:
            st.metric(
                "Somme totale",
                f"{stats.get('somme_totale', 0.0):,.2f}",
            )
        with col4:
            st.metric(
                "Moyenne des paiements",
                f"{stats.get('moyenne_paiements', 0.0):,.2f}",
            )

        # Bouton 3 : Télécharger le fichier converti
        st.markdown("---")
        st.markdown("### 3. Télécharger le fichier converti")

        excel_buffer: BytesIO = build_excel_file(pivot_df, stats)

        st.download_button(
            label="Télécharger le fichier Excel",
            data=excel_buffer,
            file_name="Loan_Table_Converti.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info(
            "Importez un fichier Excel puis cliquez sur **Convertir les données** "
            "pour afficher l'aperçu et activer le téléchargement."
        )

    st.markdown("---")
    st.markdown(
        "<div style='text-align: center; color: gray;'>"
        "Développé par <b>lotfi.rachid/at</b>"
        "</div>", 
        unsafe_allow_html=True
    )

if __name__ == "__main__":
    main()

