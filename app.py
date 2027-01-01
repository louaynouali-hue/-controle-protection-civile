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

# 2. DESIGN SYSTEM EXECUTIVE DARK
st.markdown("""
<style>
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

    h1, h2, h3, h4, p, label, li, .stMarkdown {
        color: #E2E8F0 !important;
    }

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

    .hero-card {
        position: relative;
        background: linear-gradient(135deg, rgba(30, 41, 59, 0.55) 0%, rgba(15, 23, 42, 0.85) 100%);
        border: 1px solid rgba(255, 255, 255, 0.1);
        box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.7);
        padding: 28px 34px;
        border-radius: 18px;
        margin-bottom: 24px;
        overflow: hidden;
    }
    .hero-accent-bar {
        position: absolute;
        top: 0; left: 0; right: 0; height: 3px;
        background: linear-gradient(90deg, #3B82F6 0%, #60A5FA 50%, #10B981 100%);
    }
    .hero-pill {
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
    .hero-title {
        font-size: 26px !important;
        font-weight: 700 !important;
        color: #FFFFFF !important;
        margin: 0 !important;
    }
    .hero-desc {
        font-size: 14px !important;
        color: #94A3B8 !important;
        margin-top: 6px !important;
    }

    .kpi-box {
        background: linear-gradient(180deg, rgba(30, 41, 59, 0.45) 0%, rgba(15, 23, 42, 0.75) 100%);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 14px;
        padding: 20px 24px;
        margin-bottom: 12px;
    }
    .kpi-title {
        font-size: 11px;
        font-weight: 600;
        color: #94A3B8 !important;
        text-transform: uppercase;
        letter-spacing: 0.07em;
    }
    .kpi-number {
        font-size: 32px;
        font-weight: 700;
        color: #F8FAFC !important;
        margin-top: 4px;
    }
    .kpi-number.green { color: #34D399 !important; }
    .kpi-number.red { color: #F87171 !important; }
    .kpi-number.blue { color: #60A5FA !important; }

    [data-testid="stFileUploader"] {
        background: rgba(15, 23, 42, 0.55) !important;
        border: 1.5px dashed rgba(96, 165, 250, 0.35) !important;
        border-radius: 16px !important;
        padding: 24px !important;
    }
    [data-testid="stFileUploader"] section { background-color: transparent !important; }
    [data-testid="stFileUploader"] button {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255,255,255,0.14) !important;
        border-radius: 8px !important;
    }

    [data-testid="stTextInput"] input {
        background-color: #0F172A !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.14) !important;
        border-radius: 10px !important;
    }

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
    }

    [data-testid="stAlert"] {
        background-color: rgba(30, 41, 59, 0.92) !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
    }
    [data-testid="stAlert"] p { color: #F8FAFC !important; }

    .stButton > button[kind="primary"] {
        background: linear-gradient(180deg, #3B82F6 0%, #2563EB 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.18) !important;
        border-radius: 12px !important;
        padding: 14px 28px !important;
        font-weight: 600 !important;
    }
    .stButton > button[kind="primary"] * { color: #FFFFFF !important; }

    [data-testid="stDownloadButton"] button {
        background: linear-gradient(180deg, #1E293B 0%, #0F172A 100%) !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
        border-radius: 10px !important;
        font-weight: 600 !important;
    }

    .verdict-banner {
        padding: 18px 22px;
        border-radius: 12px;
        margin: 16px 0 20px 0;
        font-size: 14px;
        line-height: 1.6;
    }
    .verdict-pass {
        background: rgba(16, 185, 129, 0.12);
        border: 1px solid rgba(16, 185, 129, 0.35);
        color: #A7F3D0 !important;
    }
    .verdict-fail {
        background: rgba(239, 68, 68, 0.12);
        border: 1px solid rgba(239, 68, 68, 0.35);
        color: #FECACA !important;
    }
</style>
""", unsafe_allow_html=True)

# 3. MÉMOIRE DE SESSION
if "audit_data" not in st.session_state:
    st.session_state.audit_data = None

# 4. CLÉ API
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

# 6. EN-TÊTE
st.markdown("""
<div class="hero-card">
    <div class="hero-accent-bar"></div>
    <div class="hero-pill">Protection Civile • Plateforme d'Audit</div>
    <h1 class="hero-title">Contrôle de Conformité Documentaire</h1>
    <p class="hero-desc">Analyse automatisée des pièces justificatives, contrôle des normes réglementaires et tableau de vérification.</p>
</div>
""", unsafe_allow_html=True)

# 7. NORMES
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
    normes_utilisateur = st.text_area("Règles appliquées :", value=NORMES_PAR_DEFAUT, height=260, label_visibility="collapsed")

# 8. IMPORTATION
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
if st.button("Lancer l'audit de conformité", type="primary", use_container_width=True):
    if not api_key:
        st.error("Clé API manquante. Veuillez la renseigner dans le panneau de configuration.")
    elif not fichiers:
        st.warning("Veuillez importer au moins un document avant de lancer l'audit.")
    else:
        fichiers_temp = []
        with st.spinner("Analyse des documents et génération du tableau..."):
            try:
                client = genai.Client(api_key=api_key.strip())
                contenu_documents, fichiers_temp = preparer_contenu_pour_ia(client, fichiers)

                prompt_systeme = f"""
                Tu es un contrôleur expert des dossiers de dépenses et marchés publics pour la Protection Civile.
                Évalue obligatoirement CHAQUE pièce de la liste officielle des 9 pièces :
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
                - Produis exactement 9 lignes dans le tableau (une pour chacune des 9 pièces).
                - Si une pièce est absente des fichiers fournis : Référence = "Absent", Statut = "Non conforme", Cause = "Pièce manquante dans le dossier".
                - Si une pièce est conforme : Statut = "Conforme", Cause = "Toutes les normes sont présentes".

                Réponds UNIQUEMENT en JSON valide :
                {{
                    "lignes": [
                        {{
                            "Document": "Nom de la pièce (ex: Facture, Devis, Bon de livraison...)",
                            "Référence / N°": "N° du document, fournisseur ou référence trouvée (ou 'Absent')",
                            "Statut": "Conforme" ou "Non conforme",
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

# Fonction de coloration des cellules du tableau (Vert / Rouge)
def colorer_statut(val):
    if str(val).strip() == "Conforme":
        return "background-color: #065F46; color: #A7F3D0; font-weight: bold;"
    elif str(val).strip() == "Non conforme":
        return "background-color: #991B1B; color: #FECACA; font-weight: bold;"
    return ""

# 9. AFFICHAGE DU TABLEAU GARANTI
if st.session_state.audit_data is not None:
    data = st.session_state.audit_data
    df_complet = pd.DataFrame(data["lignes"])

    # Harmonisation des noms de colonnes au cas où
    df_complet.columns = ["Document", "Référence / N°", "Statut", "Cause"][:len(df_complet.columns)]

    total_pieces = len(df_complet)
    nb_conformes = len(df_complet[df_complet["Statut"] == "Conforme"])
    nb_non_conformes = len(df_complet[df_complet["Statut"] == "Non conforme"])
    taux_conformite = int((nb_conformes / total_pieces) * 100) if total_pieces > 0 else 0

    st.markdown("---")
    st.markdown("#### 2. Tableau de Vérification de Conformité")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Pièces contrôlées</div><div class="kpi-number">{total_pieces}</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Conformes</div><div class="kpi-number green">{nb_conformes}</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Non conformes</div><div class="kpi-number red">{nb_non_conformes}</div></div>', unsafe_allow_html=True)
    with c4:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Conformité</div><div class="kpi-number blue">{taux_conformite}%</div></div>', unsafe_allow_html=True)

    verdict_cls = "verdict-fail" if nb_non_conformes > 0 else "verdict-pass"
    st.markdown(f'<div class="verdict-banner {verdict_cls}"><strong>Résultat global :</strong> {data["resultat_global"]}</div>', unsafe_allow_html=True)

    # Barre de recherche et filtre
    col_search, col_filter = st.columns([2, 1])
    with col_search:
        recherche = st.text_input("Rechercher", placeholder="Rechercher un document, un numéro ou une cause (ex: Devis, cachet, ICE)...", label_visibility="collapsed")
    with col_filter:
        filtre_statut = st.selectbox("Filtrer", ["Toutes les pièces", "Conforme uniquement", "Non conforme uniquement"], label_visibility="collapsed")

    df_filtre = df_complet.copy()
    if filtre_statut == "Conforme uniquement":
        df_filtre = df_filtre[df_filtre["Statut"] == "Conforme"]
    elif filtre_statut == "Non conforme uniquement":
        df_filtre = df_filtre[df_filtre["Statut"] == "Non conforme"]

    if recherche.strip():
        terme = recherche.strip().lower()
        masque = df_filtre.apply(
            lambda row: terme in str(row["Document"]).lower()
            or terme in str(row["Référence / N°"]).lower()
            or terme in str(row["Cause"]).lower(),
            axis=1
        )
        df_filtre = df_filtre[masque]

    # VRAI TABLEAU INTERACTIF NATIF AVEC VERT ET ROUGE
    st.dataframe(
        df_filtre.style.map(colorer_statut, subset=["Statut"]),
        use_container_width=True,
        hide_index=True,
        height=390,
        column_config={
            "Document": st.column_config.TextColumn("Document", width="medium"),
            "Référence / N°": st.column_config.TextColumn("Référence / N°", width="medium"),
            "Statut": st.column_config.TextColumn("Statut", width="small"),
            "Cause": st.column_config.TextColumn("Cause", width="large"),
        }
    )

    st.write("")
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_complet.to_excel(writer, index=False, sheet_name='Verification')

    st.download_button(
        label="Télécharger ce tableau en Excel (.xlsx)",
        data=buffer.getvalue(),
        file_name="Tableau_Conformite_Protection_Civile.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
