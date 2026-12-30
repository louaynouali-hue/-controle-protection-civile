import streamlit as st
import pandas as pd
import google.generativeai as genai
from PIL import Image
import docx
import io
import json
import tempfile
import os
import time

# Configuration de la page
st.set_page_config(
    page_title="Contrôle Conformité - Protection Civile",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- STYLE GRAPHIQUE PERSONNALISÉ (CSS) ---
st.markdown("""
<style>
    /* Fond général et police */
    .stApp {
        background-color: #F4F6F9;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    }

    /* Bannière d'en-tête institutionnelle */
    .header-banner {
        background: linear-gradient(135deg, #0F2C59 0%, #1E4D8C 70%, #C8102E 100%);
        padding: 25px 30px;
        border-radius: 12px;
        color: white;
        margin-bottom: 25px;
        box-shadow: 0 4px 15px rgba(0, 0, 0, 0.15);
        border-left: 8px solid #FF6B00;
    }
    .header-banner h1 {
        color: white !important;
        margin: 0;
        font-size: 28px;
        font-weight: 700;
        letter-spacing: 0.5px;
    }
    .header-banner p {
        color: #E2E8F0;
        margin: 8px 0 0 0;
        font-size: 15px;
    }

    /* Cartes de statistiques (KPI) */
    .kpi-card {
        background-color: white;
        padding: 20px;
        border-radius: 10px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.06);
        text-align: center;
        border-top: 4px solid #0F2C59;
    }
    .kpi-card.green { border-top-color: #10B981; }
    .kpi-card.red { border-top-color: #EF4444; }
    .kpi-value {
        font-size: 32px;
        font-weight: 800;
        color: #1E293B;
        margin: 5px 0;
    }
    .kpi-label {
        font-size: 13px;
        text-transform: uppercase;
        color: #64748B;
        font-weight: 600;
        letter-spacing: 0.5px;
    }

    /* Bouton principal */
    .stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #0F2C59 0%, #1E4D8C 100%);
        border: none;
        border-radius: 8px;
        padding: 12px 24px;
        font-weight: 600;
        font-size: 16px;
        box-shadow: 0 4px 10px rgba(15, 44, 89, 0.3);
        transition: all 0.3s ease;
    }
    .stButton > button[kind="primary"]:hover {
        background: linear-gradient(90deg, #C8102E 0%, #E11D48 100%);
        box-shadow: 0 6px 14px rgba(200, 16, 46, 0.4);
        transform: translateY(-1px);
    }

    /* Zone d'upload */
    [data-testid="stFileUploader"] {
        background-color: white;
        padding: 20px;
        border-radius: 12px;
        border: 2px dashed #CBD5E1;
        box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    }

    /* Barre latérale */
    [data-testid="stSidebar"] {
        background-color: #0F2C59;
    }
    [data-testid="stSidebar"] * {
        color: white !important;
    }
    [data-testid="stSidebar"] input {
        color: #1E293B !important;
        background-color: white !important;
    }
</style>
""", unsafe_allow_html=True)

# --- EN-TÊTE VISUEL ---
st.markdown("""
<div class="header-banner">
    <h1>🛡️ CONTRÔLE DE CONFORMITÉ DOCUMENTAIRE</h1>
    <p>Protection Civile • Audit automatisé des dossiers de réparation et d'entretien des véhicules</p>
</div>
""", unsafe_allow_html=True)


def charger_cle_api_par_defaut():
    """Récupère automatiquement la clé API (facultatif) : variable d'environnement
    GEMINI_API_KEY / GOOGLE_API_KEY, ou secret Streamlit GEMINI_API_KEY.
    Sinon, la clé sera saisie manuellement dans la barre latérale."""
    for variable in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
        if os.environ.get(variable):
            return os.environ[variable]
    try:
        return st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        return ""


# --- BARRE LATÉRALE ---
with st.sidebar:
    st.markdown("### ⚙️ Paramètres du système")
    api_key = st.text_input(
        "🔑 Clé API Google Gemini",
        type="password",
        value=charger_cle_api_par_defaut(),
        placeholder="Collez votre clé ici..."
    )
    st.markdown("---")
    st.markdown("### 📁 Formats supportés")
    st.markdown("• **PDF** (multi-pages & scans)\n• **Images** (JPG, PNG)\n• **Word** (.docx)\n• **Excel** (.xlsx)")
    st.markdown("---")
    st.caption("Système de contrôle intelligent des 9 pièces réglementaires.")

# Normes complètes pré-remplies
NORMES_PAR_DEFAUT = """
1. PDF application (Tableau récapitulatif) :
   - Doit contenir obligatoirement les 11 informations : Affectation, Type Opération, Matricule, Genre VL, Kilométrage, N° Devis, Date devis, N° Facture, Fournisseur, Montant, et N° autorisation.
   - Tous ces champs doivent être cohérents avec les autres pièces du dossier.

2. Devis :
   - En-tête du fournisseur avec identifiants légaux (ICE, RC, IF, Patente), N° du devis, Date du devis (antérieure à la facture et au PV), Matricule et kilométrage du véhicule, détail des prestations/pièces, Montant HT, TVA et TTC, Cachet et signature du fournisseur.

3. Facture :
   - Mention "FACTURE", N° de facture, Date de facture (postérieure ou égale au bon de livraison), Identifiants légaux du fournisseur (ICE, RC, IF), Nom de l'administration (Protection Civile), Matricule du véhicule, Montant TTC exact (correspondant au devis et au PDF application), Arrêté de la somme en toutes lettres, Cachet et signature du fournisseur.

4. Bon de livraison (BL) :
   - N° du BL, Date de livraison, Référence au devis/commande, Désignation et quantités conformes au devis, Matricule du véhicule, Cachet et signature du fournisseur + Signature de réception de l'administration.

5. Procès-verbal de réception (PV) :
   - Date de réception, Référence de l'opération / Matricule du véhicule, Mention explicite de la constatation du "Service Fait" / travaux conformes sans réserve, Signatures et cachets des membres de la commission / responsable habilité.

6. Les Devis contradictoires :
   - Présence d'au moins 2 autres devis concurrents (3 devis au total avec le devis retenu) pour la même prestation et le même véhicule, datés de la même période, avec montants supérieurs au devis retenu, cachetés et signés par des fournisseurs distincts.

7. Lettre de consultation :
   - Date antérieure aux devis, Objet de la consultation (réparation véhicule + matricule), Cachet et signature de l'autorité compétente de la Protection Civile.

8. Reportage photographique :
   - Présence de photos claires montrant le véhicule (matricule visible), les pièces défectueuses / travaux avant et après réparation.

9. Autorisation d'engagement :
   - N° d'autorisation visible (correspondant au PDF application), Date antérieure à la facture/livraison, Montant autorisé couvrant le montant de la facture, Visa / Signature de l'ordonnateur ou autorité habilitée.
"""

with st.expander("📋 Règles et normes de contrôle appliquées (Cliquez pour modifier)", expanded=False):
    normes_utilisateur = st.text_area("Référentiel de contrôle :", value=NORMES_PAR_DEFAUT, height=300)

# --- ZONE D'IMPORTATION ---
st.markdown("### 📤 1. Importation des pièces du dossier")
fichiers = st.file_uploader(
    "Glissez-déposez l'ensemble des fichiers du dossier ici :",
    type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
    accept_multiple_files=True
)

if fichiers:
    st.info(f"📎 **{len(fichiers)} fichier(s)** prêt(s) pour l'audit.")

def preparer_contenu_pour_ia(liste_fichiers):
    contenu_ia = []
    fichiers_temp = []

    for f in liste_fichiers:
        extension = f.name.split(".")[-1].lower()

        if extension in ["png", "jpg", "jpeg"]:
            img = Image.open(f)
            contenu_ia.append(f"--- Fichier Image : {f.name} ---")
            contenu_ia.append(img)

        elif extension == "pdf":
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(f.getvalue())
                tmp_path = tmp.name
                fichiers_temp.append(tmp_path)
            fichier_upload = genai.upload_file(tmp_path, mime_type="application/pdf")
            # Attente que Google ait fini de traiter le PDF (état "ACTIVE") avant l'envoi au modèle
            while fichier_upload.state.name == "PROCESSING":
                time.sleep(2)
                fichier_upload = genai.get_file(fichier_upload.name)
            contenu_ia.append(f"--- Fichier PDF : {f.name} ---")
            contenu_ia.append(fichier_upload)

        elif extension == "docx":
            doc = docx.Document(f)
            texte = "\n".join([p.text for p in doc.paragraphs])
            contenu_ia.append(f"--- Fichier Word ({f.name}) ---\n{texte}")

        elif extension == "xlsx":
            df_excel = pd.read_excel(f)
            contenu_ia.append(f"--- Fichier Excel ({f.name}) ---\n{df_excel.to_string()}")

    return contenu_ia, fichiers_temp

# Fonction pour colorer les lignes du tableau
def colorer_resultat(val):
    if val == "Conforme":
        return 'background-color: #D1FAE5; color: #065F46; font-weight: bold;'
    elif val == "Non conforme":
        return 'background-color: #FEE2E2; color: #991B1B; font-weight: bold;'
    return ''

st.markdown("### 🚀 2. Exécution de l'audit")
if st.button("🔍 Lancer la vérification complète du dossier", type="primary", width="stretch"):
    if not api_key:
        st.error("⚠️ Veuillez entrer votre clé API Google Gemini dans le panneau bleu à gauche.")
    elif not fichiers:
        st.warning("⚠️ Veuillez importer au moins un document avant de lancer la vérification.")
    else:
        with st.spinner("⏳ Analyse optique, lecture des documents et contrôle des normes en cours..."):
            fichiers_temp = []
            try:
                genai.configure(api_key=api_key)
                model = genai.GenerativeModel("gemini-2.5-flash")

                contenu_documents, fichiers_temp = preparer_contenu_pour_ia(fichiers)

                prompt_systeme = f"""
                Tu es un contrôleur expert des dossiers de dépenses et marchés publics pour la Protection Civile.
                Voici l'ensemble des fichiers fournis pour un dossier.

                Tu dois analyser CHAQUE pièce attendue parmi la liste officielle des 9 pièces :
                1. PDF application
                2. Devis
                3. Facture
                4. Bon de livraison
                5. Procès-verbal de réception
                6. Les Devis contradictoires
                7. Lettre de consultation
                8. Reportage photographique
                9. Autorisation d'engagement

                Applique STRICTEMENT les normes suivantes pour chaque pièce et vérifie la cohérence entre elles (montants, dates, matricule, numéros) :
                {normes_utilisateur}

                Si l'une des 9 pièces est totalement absente des fichiers fournis, elle doit apparaître dans le tableau avec Résultat = "Non conforme" et Cause = "Pièce manquante dans le dossier".

                Réponds UNIQUEMENT au format JSON valide (sans texte avant ni après) avec cette structure exacte :
                {{
                    "lignes": [
                        {{
                            "Désignation": "Nom de la pièce parmi les 9",
                            "Nom de désignation": "N° du document, nom du fournisseur ou référence trouvée (ou 'Absent' si manquant)",
                            "Résultat": "Conforme" ou "Non conforme",
                            "Cause": "Si Non conforme : détail précis de ce qui manque, erreur de norme ou incohérence. Si Conforme : 'Toutes les normes sont présentes'"
                        }}
                    ],
                    "resultat_global": "Résumé clair en 2 phrases : Dossier globalement CONFORME ou NON CONFORME + synthèse des anomalies majeures."
                }}
                """

                requete = [prompt_systeme] + contenu_documents
                reponse = model.generate_content(requete)

                texte_json = reponse.text.replace("```json", "").replace("```", "").strip()
                data = json.loads(texte_json)

                df_resultat = pd.DataFrame(data["lignes"])

                # Calcul des statistiques pour les cartes KPI
                total_pieces = len(df_resultat)
                nb_conformes = len(df_resultat[df_resultat["Résultat"] == "Conforme"])
                nb_non_conformes = len(df_resultat[df_resultat["Résultat"] == "Non conforme"])

                st.markdown("---")
                st.markdown("### 📊 Synthèse de l'audit")

                # Affichage des 3 cartes KPI
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.markdown(f"""
                    <div class="kpi-card">
                        <div class="kpi-label">Pièces contrôlées</div>
                        <div class="kpi-value">{total_pieces}</div>
                    </div>
                    """, unsafe_allow_html=True)
                with col2:
                    st.markdown(f"""
                    <div class="kpi-card green">
                        <div class="kpi-label">Pièces Conformes</div>
                        <div class="kpi-value" style="color: #10B981;">{nb_conformes}</div>
                    </div>
                    """, unsafe_allow_html=True)
                with col3:
                    st.markdown(f"""
                    <div class="kpi-card red">
                        <div class="kpi-label">Anomalies / Manquants</div>
                        <div class="kpi-value" style="color: #EF4444;">{nb_non_conformes}</div>
                    </div>
                    """, unsafe_allow_html=True)

                st.write("")

                # Affichage du "Résultat de vérification" global
                if nb_non_conformes > 0:
                    st.error(f"**RÉSULTAT DE VÉRIFICATION :** {data['resultat_global']}")
                else:
                    st.success(f"**RÉSULTAT DE VÉRIFICATION :** {data['resultat_global']}")

                # Affichage du tableau stylisé (votre croquis)
                st.markdown("### 📋 Détail par pièce (Tableau de conformité)")
                tableau_style = df_resultat.style.map(colorer_resultat, subset=['Résultat'])
                st.dataframe(tableau_style, width="stretch", hide_index=True, height=360)

                # Bouton d'export Excel
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    df_resultat.to_excel(writer, index=False, sheet_name='Verification')

                st.download_button(
                    label="📥 Télécharger le rapport complet en Excel (.xlsx)",
                    data=buffer.getvalue(),
                    file_name="Rapport_Conformite_Protection_Civile.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(f"Une erreur s'est produite lors de l'analyse : {str(e)}")
            finally:
                # Nettoyage des fichiers temporaires, même en cas d'erreur
                for path in fichiers_temp:
                    if os.path.exists(path):
                        os.remove(path)
