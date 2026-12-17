import io
import os
import streamlit as st
from formater import generer_document_rce

st.set_page_config(page_title="Formatage RCE", page_icon="📄", layout="centered")

st.title("Formatage automatisé des documents RCE")
st.caption("Traitement local dans votre navigateur : aucun document ne quitte votre ordinateur.")

col1, col2 = st.columns([2, 1])
with col1:
    fichier = st.file_uploader(
        "1. Déposez le fichier source",
        type=["docx", "odt", "md", "txt"],
    )
with col2:
    type_papier = st.selectbox(
        "2. Quel type de manuscrit ?",
        ["Article", "Encadré", "Entretien"],
    )

if fichier is not None:
    if st.button("Appliquer la feuille de style RCE", type="primary"):
        extension = os.path.splitext(fichier.name)[1].lower()
        flux_entree = io.BytesIO(fichier.getvalue())
        flux_sortie = io.BytesIO()

        try:
            nb_signes, alertes = generer_document_rce(
                flux_entree,
                "modele_rce.docx",
                flux_sortie,
                extension=extension,
                type_papier=type_papier,
            )

            st.success(
                f"Formatage terminé ! Volume total estimé (graphiques inclus) : **{nb_signes:,} signes**.".replace(",", " ")
            )

            seuil_max = 10000 if type_papier == "Encadré" else 15000
            if nb_signes > seuil_max:
                st.warning(
                    f"Dépassement du plafond recommandé pour un **{type_papier}** ({seuil_max:,} signes espaces comprises).".replace(",", " ")
                )

            if alertes:
                with st.expander("Points de vigilance à vérifier avant envoi à La Découverte", expanded=True):
                    for a in alertes:
                        st.markdown(f"- {a}")

            nom_base = os.path.splitext(fichier.name)[0]
            st.download_button(
                label="Télécharger le fichier anonymisé et formaté (.docx)",
                data=flux_sortie.getvalue(),
                file_name=f"RCE_{nom_base}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        except Exception as e:
            st.error(f"Erreur lors du traitement : {e}")
