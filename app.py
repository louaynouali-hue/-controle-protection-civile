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

# 1. CONFIGURATION DE LA PAGE
st.set_page_config(
    page_title="Audit Conformité | Protection Civile",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 2. DESIGN SYSTEM MODERNE (DARK EXECUTIVE SAAS UI)
st.markdown("""
<style>
    @import url('https://googleapis.com');

    /* Fond principal profond type Dribbble Fintech/SaaS */
    .stApp {
        background: radial-gradient(circle at 15% 15%, #131B2E 0%, #090D16 55%, #060911 100%) !important;
        color: #F8FAFC !important;
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    /* Masquer les éléments parasites Streamlit */
    #MainMenu, footer, header {visibility: hidden;}
    .block-container {
        padding-top: 2rem !important;
        padding-bottom: 3rem !important;
        max-width: 1280px !important;
    }

    /* Typographie globale */
    h1, h2, h3, h4, p, span, label, li, .stMarkdown {
        color: #E2E8F0 !important;
        font-family: 'Inter', sans-serif !important;
    }

    /* Barre latérale minimaliste */
    [data-testid="stSidebar"] {
        background-color: #0B101B !important;
        border-right: 1px solid rgba(255, 255, 255, 0.08) !important;
    }
    [data-testid="stSidebar"] * {
        color: #CBD5E1 !important;
    }
    [data-testid="stSidebar"] input {
        background-color: #131B2E !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.12) !important;
        border-radius: 8px !important;
    }

    /* En-tête Glassmorphism avec lueur subtile */
    .saas-header {
        background: linear-gradient(145deg, rgba(30, 41, 59, 0.45) 0%, rgba(15, 23, 42, 0.7) 100%);
        border: 1px solid rgba(255, 255, 255, 0.09);
        box-shadow: 0 20px 40px -15px rgba(0, 0, 0, 0.6), inset 0 1px 0 rgba(255, 255, 255, 0.1);
        backdrop-filter: blur(16px);
        padding: 28px 34px;
        border-radius: 16px;
        margin-bottom: 28px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .saas-badge {
        display: inline-block;
        background: rgba(59, 130, 246, 0.15);
        color: #60A5FA !important;
        border: 1px solid rgba(59, 130, 246, 0.3);
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 11px;
        font-weight: 600;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        margin-bottom: 10px;
    }
    .saas-title {
        font-size: 26px !important;
        font-weight: 700 !important;
        color: #FFFFFF !important;
        letter-spacing: -0.02em;
        margin: 0 !important;
    }
    .saas-subtitle {
        font-size: 14px !important;
        color: #94A3B8 !important;
        margin-top: 6px !important;
    }

    /* Cartes KPI modernes */
    .metric-card {
        background: rgba(17, 24, 39, 0.65);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 14px;
        padding: 22px 24px;
        box-shadow: 0 10px 25px -10px rgba(0, 0, 0, 0.5);
        transition: border-color 0.2s ease;
    }
    .metric-card:hover {
        border-color: rgba(96, 165, 250, 0.35);
    }
    .metric-label {
        font-size: 12px;
        font-weight: 500;
        color: #94A3B8 !important;
        text-transform: uppercase;
        letter-spacing: 0.06em;
    }
    .metric-val {
        font-size: 34px;
        font-weight: 700;
        color: #F8FAFC !important;
        margin-top: 6px;
        letter-spacing: -0.03em;
    }
    .metric-val.success { color: #34D399 !important; }
    .metric-val.danger { color: #F87171 !important; }

    /* Zone d'upload épurée */
    [data-testid="stFileUploader"] {
        background: rgba(15, 23, 42, 0.5) !important;
        border: 1px dashed rgba(148, 163, 184, 0.28) !important;
        border-radius: 14px !important;
        padding: 24px !important;
        transition: all 0.2s ease;
    }
    [data-testid="stFileUploader"]:hover {
        border-color: #3B82F6 !important;
        background: rgba(30, 41, 59, 0.45) !important;
    }
    [data-testid="stFileUploader"] section {
        background-color: transparent !important;
    }
    [data-testid="stFileUploader"] button {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255,255,255,0.12) !important;
        border-radius: 8px !important;
    }

    /* Expander & TextArea */
    [data-testid="stExpander"] {
        background: rgba(15, 23, 42, 0.5) !important;
        border: 1px solid rgba(255, 255, 255, 0.08) !important;
        border-radius: 12px !important;
    }
    textarea {
        background-color: #0B101B !important;
        color: #CBD5E1 !important;
        border: 1px solid rgba(255, 255, 255, 0.1) !important;
        border-radius: 10px !important;
        font-size: 13px !important;
    }

    /* Bouton principal style Stripe/Linear */
    .stButton > button[kind="primary"] {
        background: linear-gradient(180deg, #3B82F6 0%, #2563EB 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
        border-radius: 10px !important;
        padding: 14px 28px !important;
        font-weight: 600 !important;
        font-size: 14px !important;
        letter-spacing: 0.01em !important;
        box-shadow: 0 8px 20px -6px rgba(37, 99, 235, 0.65), inset 0 1px 0 rgba(255, 255, 255, 0.25) !important;
        transition: all 0.2s ease !important;
    }
    .stButton > button[kind="primary"]:hover {
        background: linear-gradient(180deg, #60A5FA 0%, #3B82F6 100%) !important;
        transform: translateY(-1px) !important;
        box-shadow: 0 12px 24px -6px rgba(37, 99, 235, 0.8) !important;
    }
    .stButton > button[kind="primary"] * {
        color: #FFFFFF !important;
    }

    /* Bouton secondaire (Export Excel) */
    [data-testid="stDownloadButton"] button {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.14) !important;
        border-radius: 10px !important;
        padding: 10px 20px !important;
        font-weight: 500 !important;
    }
    [data-testid="stDownloadButton"] button:hover {
        border-color: #60A5FA !important;
        background-color: #273549 !important;
    }

    /* Bannière de verdict */
    .verdict-box {
        padding: 18px 22px;
        border-radius: 12px;
        margin: 20px 0;
        font-size: 14px;
        line-height: 1.6;
    }
    .verdict-ok {
        background: rgba(16, 185, 129, 0.1);
        border: 1px solid rgba(16, 185, 129, 0.3);
        color: #A7F3D0 !important;
    }
    .verdict-ko {
        background: rgba(239, 68, 68, 0.1);
        border: 1px solid rgba(239, 68, 68, 0.3);
        color: #FECACA !important;
    }

    /* Tableau HTML personnalisé haute précision */
    .audit-table {
        width: 100%;
        border-collapse: separate;
        border-spacing: 0;
        background: rgba(15, 23, 42, 0.65);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 14px;
        overflow: hidden;
        font-size: 13.5px;
    }
    .audit-table th {
        background: rgba(30, 41, 59, 0.7);
        color: #94A3B8 !important;
        font-weight: 600;
        text-transform: uppercase;
        font-size: 11px;
        letter-spacing: 0.06em;
        padding: 14px 18px;
        text-align: left;
        border-bottom: 1px solid rgba(255, 255, 255, 0.08);
    }
    .audit-table td {
        padding: 14px 18px;
        color: #E2E8F0 !important;
        border-bottom: 1px solid rgba(255, 255, 255, 0.05);
        vertical-align: top;
    }
    .audit-table tr:last-child td {
        border-bottom: none;
    }
    .audit-table tr:hover td {
        background: rgba(255, 255, 255, 0.02);
    }
    .pill-ok {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        background: rgba(16, 185, 129, 0.15);
        color: #34D399 !important;
        border: 1px solid rgba(16, 185, 129, 0.3);
        white-space: nowrap;
    }
    .pill-ko {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        background: rgba(239, 68, 68, 0.15);
        color: #F87171 !important;
        border: 1px solid rgba(239, 68, 68, 0.3);
        white-space: nowrap;
    }
</style>
""", unsafe_allow_html=True)

# 3. RÉCUPÉRATION CLÉ API
def get_api_key():
    if "GEMINI_API_KEY" in st.secrets:
        return st.secrets["GEMINI_API_KEY"]
    return os.environ.get("GEMINI_API_KEY", "")

# 4. BARRE LATÉRALE
with st.sidebar:
    st.markdown("### Configuration")
    secret_key = get_api_key()
    if secret_key:
        st.caption("Clé API système active")
        api_key = secret_key
    else:
        api_key = st.text_input("Clé API Gemini", type="password", placeholder="Collez votre clé API...")

    st.markdown("---")
    st.markdown("### Spécifications")
    st.caption("• Formats : PDF, JPG, PNG, DOCX, XLSX")
    st.caption("• Référentiel : 9 pièces réglementaires")
    st.caption("• Contrôle : Cohérence croisée & normes")

# 5. EN-TÊTE PRINCIPAL
st.markdown("""
<div class="saas-header">
    <div>
        <div class="saas-badge">Protection Civile • Système d'Audit</div>
        <h1 class="saas-title">Contrôle de Conformité Documentaire</h1>
        <p class="saas-subtitle">Vérification automatisée des dossiers d'entretien, de réparation et de commande publique</p>
    </div>
</div>
""", unsafe_allow_html=True)

# 6. RÉFÉRENTIEL DES NORMES
NORMES_PAR_DEFAUT = """1. PDF application (Tableau récapitulatif) :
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
   - N° d'autorisation visible (correspondant au PDF application), Date antérieure à la facture/livraison, Montant autorisé couvrant le montant de la facture, Visa / Signature de l'ordonnateur ou autorité habilitée."""

with st.expander("Référentiel des normes de contrôle (Modifier les règles)", expanded=False):
    normes_utilisateur = st.text_area("Règles appliquées :", value=NORMES_PAR_DEFAUT, height=280, label_visibility="collapsed")

# 7. ZONE D'IMPORTATION
st.markdown("#### Importation des pièces du dossier")
fichiers = st.file_uploader(
    "Déposez l'ensemble des fichiers du dossier (PDF, Images, Word, Excel)",
    type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
    accept_multiple_files=True,
    label_visibility="collapsed"
)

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
            while fichier_upload.state.name == "PROCESSING":
                time.sleep(1.5)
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

st.write("")
if st.button("Lancer l'audit de conformité", type="primary", use_container_width=True):
    if not api_key:
        st.error("Clé API manquante. Veuillez la renseigner dans le panneau de configuration.")
    elif not fichiers:
        st.warning("Veuillez importer au moins un document avant de lancer l'audit.")
    else:
        fichiers_temp = []
        with st.spinner("Analyse des pièces et vérification de cohérence en cours..."):
            try:
                genai.configure(api_key=api_key)
                model = genai.GenerativeModel("gemini-2.5-flash")
                contenu_documents, fichiers_temp = preparer_contenu_pour_ia(fichiers)

                prompt_systeme = f"""
                Tu es un contrôleur expert des dossiers de dépenses et marchés publics pour la Protection Civile.
                Analyse CHAQUE pièce attendue parmi la liste officielle des 9 pièces :
                1. PDF application
                2. Devis
                3. Facture
                4. Bon de livraison
                5. Procès-verbal de réception
                6. Les Devis contradictoires
                7. Lettre de consultation
                8. Reportage photographique
                9. Autorisation d'engagement

                Applique STRICTEMENT les normes suivantes et vérifie la cohérence croisée (montants, dates, matricule, numéros) :
                {normes_utilisateur}

                Si une pièce est absente des fichiers fournis, elle doit apparaître avec Résultat = "Non conforme" et Cause = "Pièce manquante dans le dossier".

                Réponds UNIQUEMENT en JSON valide :
                {{
                    "lignes": [
                        {{
                            "Désignation": "Nom de la pièce parmi les 9",
                            "Nom de désignation": "N° du document, fournisseur ou référence (ou 'Absent')",
                            "Résultat": "Conforme" ou "Non conforme",
                            "Cause": "Détail précis de l'anomalie si Non conforme, sinon 'Toutes les normes sont présentes'"
                        }}
                    ],
                    "resultat_global": "Synthèse claire en 2 phrases : Dossier CONFORME ou NON CONFORME + anomalies principales."
                }}
                """

                reponse = model.generate_content([prompt_systeme] + contenu_documents)
                texte_json = reponse.text.replace("```json", "").replace("```", "").strip()
                data = json.loads(texte_json)
                df_resultat = pd.DataFrame(data["lignes"])

                total_pieces = len(df_resultat)
                nb_conformes = len(df_resultat[df_resultat["Résultat"] == "Conforme"])
                nb_non_conformes = len(df_resultat[df_resultat["Résultat"] == "Non conforme"])

                st.markdown("---")
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.markdown(f'<div class="metric-card"><div class="metric-label">Pièces contrôlées</div><div class="metric-val">{total_pieces}</div></div>', unsafe_allow_html=True)
                with col2:
                    st.markdown(f'<div class="metric-card"><div class="metric-label">Pièces conformes</div><div class="metric-val success">{nb_conformes}</div></div>', unsafe_allow_html=True)
                with col3:
                    st.markdown(f'<div class="metric-card"><div class="metric-label">Anomalies / Manquants</div><div class="metric-val danger">{nb_non_conformes}</div></div>', unsafe_allow_html=True)

                verdict_class = "verdict-ko" if nb_non_conformes > 0 else "verdict-ok"
                st.markdown(f'<div class="verdict-box {verdict_class}"><strong>Résultat de vérification :</strong> {data["resultat_global"]}</div>', unsafe_allow_html=True)

                # Tableau HTML épuré avec badges pilules (pills)
                rows_html = ""
                for _, row in df_resultat.iterrows():
                    badge = f'<span class="pill-ok">Conforme</span>' if row["Résultat"] == "Conforme" else f'<span class="pill-ko">Non conforme</span>'
                    rows_html += f"""
                    <tr>
                        <td style="font-weight: 600; color: #F8FAFC !important;">{row['Désignation']}</td>
                        <td>{row['Nom de désignation']}</td>
                        <td>{badge}</td>
                        <td style="color: #CBD5E1 !important;">{row['Cause']}</td>
                    </tr>
                    """

                st.markdown(f"""
                <table class="audit-table">
                    <thead>
                        <tr>
                            <th style="width: 22%;">Désignation</th>
                            <th style="width: 22%;">Nom de désignation</th>
                            <th style="width: 15%;">Résultat</th>
                            <th style="width: 41%;">Cause</th>
                        </tr>
                    </thead>
                    <tbody>
                        {rows_html}
                    </tbody>
                </table>
                """, unsafe_allow_html=True)

                st.write("")
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    df_resultat.to_excel(writer, index=False, sheet_name='Verification')

                st.download_button(
                    label="Exporter le rapport au format Excel (.xlsx)",
                    data=buffer.getvalue(),
                    file_name="Rapport_Conformite_Protection_Civile.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            except Exception as e:
                st.error(f"Erreur lors de l'analyse : {str(e)}")
            finally:
                for path in fichiers_temp:
                    if os.path.exists(path):
                        os.remove(path)
