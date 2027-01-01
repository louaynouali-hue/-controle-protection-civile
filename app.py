import streamlit as st
import pandas as pd
from google import genai
from google.genai import types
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

# 2. DESIGN SYSTEM EXECUTIVE DARK (GLASSMORPHISM & DÉCORATION SOIGNÉE)
st.markdown("""
<style>
    @import url('https://googleapis.com');

    /* Arrière-plan avec halo lumineux subtil */
    .stApp {
        background: 
            radial-gradient(circle at 10% 10%, rgba(37, 99, 235, 0.14) 0%, transparent 40%),
            radial-gradient(circle at 90% 85%, rgba(16, 185, 129, 0.08) 0%, transparent 40%),
            linear-gradient(180deg, #090D16 0%, #05080F 100%) !important;
        color: #F8FAFC !important;
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }

    #MainMenu, footer, header {visibility: hidden;}
    .block-container {
        padding-top: 2rem !important;
        padding-bottom: 3.5rem !important;
        max-width: 1320px !important;
    }

    /* Typographie propre (sans écraser les icônes système) */
    h1, h2, h3, h4, p, label, li, .stMarkdown {
        color: #E2E8F0 !important;
    }

    /* Barre latérale */
    [data-testid="stSidebar"] {
        background-color: #080C14 !important;
        border-right: 1px solid rgba(255, 255, 255, 0.07) !important;
    }
    [data-testid="stSidebar"] * {
        color: #CBD5E1 !important;
    }
    [data-testid="stSidebar"] input {
        background-color: #111827 !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.12) !important;
        border-radius: 8px !important;
    }

    /* En-tête décoré avec grille subtile et badge statut */
    .hero-card {
        position: relative;
        background: linear-gradient(135deg, rgba(30, 41, 59, 0.55) 0%, rgba(15, 23, 42, 0.85) 100%);
        border: 1px solid rgba(255, 255, 255, 0.1);
        box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.7), inset 0 1px 0 rgba(255, 255, 255, 0.12);
        backdrop-filter: blur(20px);
        padding: 32px 38px;
        border-radius: 18px;
        margin-bottom: 28px;
        overflow: hidden;
    }
    .hero-accent-bar {
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        height: 3px;
        background: linear-gradient(90deg, #3B82F6 0%, #60A5FA 50%, #10B981 100%);
    }
    .hero-pill {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        background: rgba(59, 130, 246, 0.12);
        color: #60A5FA !important;
        border: 1px solid rgba(59, 130, 246, 0.28);
        padding: 5px 14px;
        border-radius: 999px;
        font-size: 11px;
        font-weight: 600;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        margin-bottom: 12px;
    }
    .hero-dot {
        width: 7px;
        height: 7px;
        background-color: #34D399;
        border-radius: 50%;
        box-shadow: 0 0 8px #34D399;
    }
    .hero-title {
        font-size: 28px !important;
        font-weight: 700 !important;
        color: #FFFFFF !important;
        letter-spacing: -0.025em;
        margin: 0 !important;
    }
    .hero-desc {
        font-size: 14.5px !important;
        color: #94A3B8 !important;
        margin-top: 8px !important;
    }

    /* Cartes KPI */
    .kpi-box {
        background: linear-gradient(180deg, rgba(30, 41, 59, 0.45) 0%, rgba(15, 23, 42, 0.75) 100%);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 16px;
        padding: 22px 26px;
        box-shadow: 0 12px 30px -10px rgba(0, 0, 0, 0.5);
        margin-bottom: 12px;
    }
    .kpi-title {
        font-size: 11.5px;
        font-weight: 600;
        color: #94A3B8 !important;
        text-transform: uppercase;
        letter-spacing: 0.07em;
    }
    .kpi-number {
        font-size: 36px;
        font-weight: 700;
        color: #F8FAFC !important;
        margin-top: 6px;
        letter-spacing: -0.03em;
    }
    .kpi-number.green { color: #34D399 !important; }
    .kpi-number.red { color: #F87171 !important; }
    .kpi-number.blue { color: #60A5FA !important; }

    /* Barre de progression du score */
    .progress-bg {
        width: 100%;
        height: 8px;
        background: rgba(255, 255, 255, 0.08);
        border-radius: 999px;
        margin-top: 12px;
        overflow: hidden;
    }
    .progress-fill {
        height: 100%;
        border-radius: 999px;
        transition: width 0.5s ease;
    }

    /* Zone d'importation */
    [data-testid="stFileUploader"] {
        background: rgba(15, 23, 42, 0.55) !important;
        border: 1.5px dashed rgba(96, 165, 250, 0.35) !important;
        border-radius: 16px !important;
        padding: 26px !important;
    }
    [data-testid="stFileUploader"] section {
        background-color: transparent !important;
    }
    [data-testid="stFileUploader"] button {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255,255,255,0.14) !important;
        border-radius: 8px !important;
    }

    /* Champs de recherche & filtres */
    [data-testid="stTextInput"] input {
        background-color: #0F172A !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.14) !important;
        border-radius: 10px !important;
        padding: 10px 14px !important;
    }
    [data-testid="stTextInput"] input:focus {
        border-color: #3B82F6 !important;
        box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25) !important;
    }

    /* Expander & TextArea */
    [data-testid="stExpander"] {
        background: rgba(15, 23, 42, 0.55) !important;
        border: 1px solid rgba(255, 255, 255, 0.08) !important;
        border-radius: 12px !important;
    }
    textarea {
        background-color: #080C14 !important;
        color: #CBD5E1 !important;
        border: 1px solid rgba(255, 255, 255, 0.1) !important;
        border-radius: 10px !important;
        font-size: 13px !important;
    }

    /* Alertes lisibles */
    [data-testid="stAlert"] {
        background-color: rgba(30, 41, 59, 0.92) !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
    }
    [data-testid="stAlert"] p {
        color: #F8FAFC !important;
    }

    /* Bouton principal */
    .stButton > button[kind="primary"] {
        background: linear-gradient(180deg, #3B82F6 0%, #2563EB 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.18) !important;
        border-radius: 12px !important;
        padding: 15px 28px !important;
        font-weight: 600 !important;
        font-size: 14.5px !important;
        box-shadow: 0 10px 25px -6px rgba(37, 99, 235, 0.7), inset 0 1px 0 rgba(255, 255, 255, 0.25) !important;
    }
    .stButton > button[kind="primary"] * {
        color: #FFFFFF !important;
    }

    /* Bouton Export Excel */
    [data-testid="stDownloadButton"] button {
        background: linear-gradient(180deg, #1E293B 0%, #0F172A 100%) !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
        border-radius: 10px !important;
        padding: 11px 22px !important;
        font-weight: 600 !important;
    }

    /* Bannière Verdict */
    .verdict-banner {
        padding: 20px 24px;
        border-radius: 14px;
        margin: 18px 0 24px 0;
        font-size: 14px;
        line-height: 1.65;
    }
    .verdict-pass {
        background: rgba(16, 185, 129, 0.1);
        border: 1px solid rgba(16, 185, 129, 0.35);
        color: #A7F3D0 !important;
    }
    .verdict-fail {
        background: rgba(239, 68, 68, 0.1);
        border: 1px solid rgba(239, 68, 68, 0.35);
        color: #FECACA !important;
    }

    /* Tableau de vérification haute précision */
    .table-wrapper {
        border: 1px solid rgba(255, 255, 255, 0.09);
        border-radius: 16px;
        overflow-x: auto;
        background: rgba(15, 23, 42, 0.75);
        box-shadow: 0 20px 40px -15px rgba(0, 0, 0, 0.6);
    }
    .pro-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 13.5px;
    }
    .pro-table th {
        background: rgba(30, 41, 59, 0.85);
        color: #94A3B8 !important;
        font-weight: 600;
        text-transform: uppercase;
        font-size: 11px;
        letter-spacing: 0.07em;
        padding: 16px 20px;
        text-align: left;
        border-bottom: 1px solid rgba(255, 255, 255, 0.09);
    }
    .pro-table td {
        padding: 16px 20px;
        color: #E2E8F0 !important;
        border-bottom: 1px solid rgba(255, 255, 255, 0.05);
        vertical-align: top;
        line-height: 1.5;
    }
    .pro-table tr:last-child td {
        border-bottom: none;
    }
    .pro-table tr:hover td {
        background: rgba(59, 130, 246, 0.04);
    }
    .badge-ok {
        display: inline-block;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        background: rgba(16, 185, 129, 0.15);
        color: #34D399 !important;
        border: 1px solid rgba(16, 185, 129, 0.35);
        white-space: nowrap;
    }
    .badge-ko {
        display: inline-block;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
        background: rgba(239, 68, 68, 0.15);
        color: #F87171 !important;
        border: 1px solid rgba(239, 68, 68, 0.35);
        white-space: nowrap;
    }
</style>
""", unsafe_allow_html=True)

# 3. INITIALISATION MÉMOIRE DE SESSION (GARDE LE TABLEAU AFFICHÉ LORS DES RECHERCHES)
if "audit_data" not in st.session_state:
    st.session_state.audit_data = None

# 4. RÉCUPÉRATION CLÉ API
def get_api_key():
    if "GEMINI_API_KEY" in st.secrets:
        return st.secrets["GEMINI_API_KEY"]
    return os.environ.get("GEMINI_API_KEY", "")

# 5. BARRE LATÉRALE
with st.sidebar:
    st.markdown("### Paramètres Système")
    secret_key = get_api_key()
    if secret_key:
        st.caption("Statut API : Connecté")
        api_key = secret_key
    else:
        api_key = st.text_input("Clé API Gemini", type="password", placeholder="Collez votre clé API...")

    st.markdown("---")
    st.markdown("### Périmètre d'Audit")
    st.caption("• Formats : PDF, JPG, PNG, DOCX, XLSX")
    st.caption("• Pièces contrôlées : 9 documents officiels")
    st.caption("• Contrôle : Normes & cohérence croisée")

# 6. EN-TÊTE DÉCORÉ
st.markdown("""
<div class="hero-card">
    <div class="hero-accent-bar"></div>
    <div class="hero-pill"><span class="hero-dot"></span> Protection Civile • Plateforme d'Audit</div>
    <h1 class="hero-title">Contrôle de Conformité Documentaire</h1>
    <p class="hero-desc">Analyse automatisée des pièces justificatives, contrôle des normes réglementaires et génération du tableau de vérification.</p>
</div>
""", unsafe_allow_html=True)

# 7. RÉFÉRENTIEL DES NORMES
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

with st.expander("Référentiel des normes de contrôle (Consulter ou modifier)", expanded=False):
    normes_utilisateur = st.text_area("Règles appliquées :", value=NORMES_PAR_DEFAUT, height=280, label_visibility="collapsed")

# 8. ZONE D'IMPORTATION
st.markdown("#### 1. Dépôt des pièces du dossier")
fichiers = st.file_uploader(
    "Importez l'ensemble des documents du dossier",
    type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
    accept_multiple_files=True,
    label_visibility="collapsed"
)

def preparer_contenu_pour_ia(client, liste_fichiers):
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
            fichier_upload = client.files.upload(file=tmp_path)
            while fichier_upload.state.name == "PROCESSING":
                time.sleep(1.5)
                fichier_upload = client.files.get(name=fichier_upload.name)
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
if st.button("Lancer l'audit de conformité sur tableau", type="primary", use_container_width=True):
    if not api_key:
        st.error("Clé API manquante. Veuillez la renseigner dans le panneau de configuration.")
    elif not fichiers:
        st.warning("Veuillez importer au moins un document avant de lancer l'audit.")
    else:
        fichiers_temp = []
        with st.spinner("Analyse des documents, contrôle des normes et génération du tableau..."):
            try:
                client = genai.Client(api_key=api_key.strip())
                contenu_documents, fichiers_temp = preparer_contenu_pour_ia(client, fichiers)

                prompt_systeme = f"""
                Tu es un contrôleur expert des dossiers de dépenses et marchés publics pour la Protection Civile.
                Tu dois obligatoirement évaluer CHAQUE pièce de la liste officielle des 9 pièces et produire un tableau structuré complet :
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

                Règles impératives :
                - Le tableau doit contenir les 9 lignes correspondant aux 9 pièces ci-dessus.
                - Si une pièce est absente des fichiers fournis, inscris Nom de désignation = "Absent", Résultat = "Non conforme", Cause = "Pièce manquante dans le dossier".
                - Si une pièce respecte toutes les normes, inscris Résultat = "Conforme" et Cause = "Toutes les normes sont présentes".

                Réponds UNIQUEMENT en JSON valide :
                {{
                    "lignes": [
                        {{
                            "Désignation": "Nom exact de la pièce parmi les 9",
                            "Nom de désignation": "N° du document, fournisseur ou référence trouvée (ou 'Absent')",
                            "Résultat": "Conforme" ou "Non conforme",
                            "Cause": "Détail précis de l'anomalie si Non conforme, sinon 'Toutes les normes sont présentes'"
                        }}
                    ],
                    "resultat_global": "Synthèse claire en 2 phrases : Dossier CONFORME ou NON CONFORME + anomalies principales."
                }}
                """

                reponse = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[prompt_systeme] + contenu_documents,
                    config=types.GenerateContentConfig(response_mime_type="application/json")
                )

                st.session_state.audit_data = json.loads(reponse.text)

            except Exception as e:
                st.error(f"Erreur lors de l'analyse : {str(e)}")
            finally:
                for path in fichiers_temp:
                    if os.path.exists(path):
                        os.remove(path)

# 9. AFFICHAGE DU TABLEAU DE VÉRIFICATION, KPI ET BARRE DE RECHERCHE
if st.session_state.audit_data is not None:
    data = st.session_state.audit_data
    df_complet = pd.DataFrame(data["lignes"])

    total_pieces = len(df_complet)
    nb_conformes = len(df_complet[df_complet["Résultat"] == "Conforme"])
    nb_non_conformes = len(df_complet[df_complet["Résultat"] == "Non conforme"])
    taux_conformite = int((nb_conformes / total_pieces) * 100) if total_pieces > 0 else 0
    couleur_barre = "#10B981" if taux_conformite == 100 else ("#F59E0B" if taux_conformite >= 50 else "#EF4444")

    st.markdown("---")
    st.markdown("#### 2. Synthèse & Tableau de Vérification")

    # 4 Cartes KPI modernes
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Pièces contrôlées</div><div class="kpi-number">{total_pieces}</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Pièces conformes</div><div class="kpi-number green">{nb_conformes}</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Anomalies / Manquants</div><div class="kpi-number red">{nb_non_conformes}</div></div>', unsafe_allow_html=True)
    with c4:
        st.markdown(f'''
        <div class="kpi-box">
            <div class="kpi-title">Score de conformité</div>
            <div class="kpi-number blue">{taux_conformite}%</div>
            <div class="progress-bg"><div class="progress-fill" style="width: {taux_conformite}%; background-color: {couleur_barre};"></div></div>
        </div>
        ''', unsafe_allow_html=True)

    # Verdict Global
    verdict_cls = "verdict-fail" if nb_non_conformes > 0 else "verdict-pass"
    st.markdown(f'<div class="verdict-banner {verdict_cls}"><strong>Résultat de vérification :</strong> {data["resultat_global"]}</div>', unsafe_allow_html=True)

    # Barre de recherche et filtre rapide
    col_search, col_filter = st.columns([2, 1])
    with col_search:
        recherche = st.text_input("Rechercher dans le tableau", placeholder="Rechercher une pièce, un numéro, un motif (ex: Facture, cachet, ICE, manquant)...", label_visibility="collapsed")
    with col_filter:
        filtre_statut = st.selectbox("Filtrer par statut", ["Toutes les pièces", "Conforme uniquement", "Non conforme uniquement"], label_visibility="collapsed")

    # Application de la recherche et du filtre sur le tableau
    df_filtre = df_complet.copy()
    if filtre_statut == "Conforme uniquement":
        df_filtre = df_filtre[df_filtre["Résultat"] == "Conforme"]
    elif filtre_statut == "Non conforme uniquement":
        df_filtre = df_filtre[df_filtre["Résultat"] == "Non conforme"]

    if recherche.strip():
        terme = recherche.strip().lower()
        masque = df_filtre.apply(lambda row: terme in str(row["Désignation"]).lower() or terme in str(row["Nom de désignation"]).lower() or terme in str(row["Cause"]).lower(), axis=1)
        df_filtre = df_filtre[masque]

    # Rendu du tableau structuré
    if len(df_filtre) == 0:
        st.info("Aucune ligne du tableau ne correspond à votre recherche.")
    else:
        rows_html = ""
        for _, row in df_filtre.iterrows():
            badge = '<span class="badge-ok">Conforme</span>' if row["Résultat"] == "Conforme" else '<span class="badge-ko">Non conforme</span>'
            rows_html += f"""
            <tr>
                <td style="font-weight: 600; color: #FFFFFF !important;">{row['Désignation']}</td>
                <td style="color: #93C5FD !important; font-weight: 500;">{row['Nom de désignation']}</td>
                <td>{badge}</td>
                <td style="color: #CBD5E1 !important;">{row['Cause']}</td>
            </tr>
            """

        st.markdown(f"""
        <div class="table-wrapper">
            <table class="pro-table">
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
        </div>
        """, unsafe_allow_html=True)

    st.write("")
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_complet.to_excel(writer, index=False, sheet_name='Verification')

    st.download_button(
        label="Télécharger le tableau complet en Excel (.xlsx)",
        data=buffer.getvalue(),
        file_name="Rapport_Conformite_Protection_Civile.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
