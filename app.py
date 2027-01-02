import streamlit as st
import pandas as pd
from google import genai
from google.genai import types
from PIL import Image
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import docx
import io
import json
import tempfile
import os
import time
import re
from datetime import datetime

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

    .id-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
        gap: 12px;
        background: rgba(15, 23, 42, 0.75);
        border: 1px solid rgba(59, 130, 246, 0.25);
        border-radius: 14px;
        padding: 16px 20px;
        margin-bottom: 18px;
    }
    .id-item-label {
        font-size: 10.5px;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.07em;
        color: #94A3B8 !important;
    }
    .id-item-val {
        font-size: 15px;
        font-weight: 700;
        color: #F8FAFC !important;
        margin-top: 3px;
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

    .stButton > button[kind="secondary"] {
        background-color: #1E293B !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
        border-radius: 12px !important;
        padding: 14px 20px !important;
        font-weight: 600 !important;
    }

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

# 3. MÉMOIRE DE SESSION & RÉINITIALISATION
if "audit_data" not in st.session_state:
    st.session_state.audit_data = None
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

def nouveau_dossier():
    st.session_state.audit_data = None
    st.session_state.uploader_key += 1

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
    st.caption("• Comparatif Devis : Sélection du moins-disant")
    st.caption("• Export : Fiche officielle imprimable (.xlsx)")

# 6. EN-TÊTE
st.markdown("""
<div class="hero-card">
    <div class="hero-accent-bar"></div>
    <div class="hero-pill">Protection Civile • Plateforme d'Audit v3.1</div>
    <h1 class="hero-title">Contrôle de Conformité Documentaire</h1>
    <p class="hero-desc">Analyse automatisée des pièces justificatives, comparatif des devis (moins-disant) et édition de la fiche officielle.</p>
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

6. Les Devis contradictoires (Règle du Moins-Disant) :
   - Présence d'au moins 2 autres devis concurrents (3 devis au total avec le devis retenu) pour la même prestation et le même véhicule, datés de la même période, cachetés et signés par des fournisseurs distincts.
   - Le fournisseur retenu sur la facture/PDF application DOIT obligatoirement être le moins-disant (celui qui propose le montant TTC le plus bas).

7. Lettre de consultation :
   - Date antérieure aux devis, Objet de la consultation (réparation véhicule + matricule), Cachet et signature de l'autorité compétente de la Protection Civile.

8. Reportage photographique :
   - Présence de photos claires montrant le véhicule (matricule visible), les pièces défectueuses / travaux avant et après réparation.

9. Autorisation d'engagement :
   - N° d'autorisation visible (correspondant au PDF application), Date antérieure à la facture/livraison, Montant autorisé couvrant le montant de la facture, Visa / Signature de l'ordonnateur ou autorité habilitée."""

with st.expander("Référentiel des normes de contrôle (Consulter ou modifier)", expanded=False):
    normes_utilisateur = st.text_area("Règles appliquées :", value=NORMES_PAR_DEFAUT, height=260, label_visibility="collapsed")

# 8. MODE D'AUDIT & IMPORTATION
st.markdown("#### 1. Configuration & Dépôt des pièces")
mode_audit = st.radio(
    "Mode de contrôle :",
    ["Dossier Individuel (1 Véhicule - 9 pièces)", "Lot / Bordereau Complet (Multi-Véhicules)"],
    horizontal=True
)

fichiers = st.file_uploader(
    "Importez l'ensemble des documents du dossier",
    type=["pdf", "png", "jpg", "jpeg", "docx", "xlsx"],
    accept_multiple_files=True,
    key=f"uploader_{st.session_state.uploader_key}",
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
col_btn1, col_btn2 = st.columns([3, 1])
with col_btn1:
    lancer = st.button("Lancer l'audit de conformité", type="primary", use_container_width=True)
with col_btn2:
    st.button("Nouveau dossier", type="secondary", use_container_width=True, on_click=nouveau_dossier)

if lancer:
    if not api_key:
        st.error("Clé API manquante. Veuillez la renseigner dans le panneau de configuration.")
    elif not fichiers:
        st.warning("Veuillez importer au moins un document avant de lancer l'audit.")
    else:
        fichiers_temp = []
        with st.spinner("Analyse des documents, comparatif des devis et génération du tableau..."):
            try:
                client = genai.Client(api_key=api_key.strip())
                contenu_documents, fichiers_temp = preparer_contenu_pour_ia(client, fichiers)

                if "Individuel" in mode_audit:
                    consigne_mode = """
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

                    Produis exactement 9 lignes dans "lignes" (une pour chacune des 9 pièces).
                    Si une pièce est absente : Référence = "Absent", Statut = "Non conforme", Cause = "Pièce manquante dans le dossier".
                    """
                else:
                    consigne_mode = """
                    MODE LOT / BORDEREAU MULTI-VÉHICULES :
                    Identifie chaque véhicule / ligne d'opération présent dans le "PDF application" ou dans l'ensemble des documents fournis.
                    Pour CHAQUE véhicule trouvé, crée une ligne dans le tableau où :
                    - "Document" = Matricule et Genre du véhicule (ex: "PC 164946 - AMBULANCE")
                    - "Référence / N°" = N° Facture / N° Devis / Fournisseur associés
                    - "Statut" = "Conforme" si toutes les pièces et normes de ce véhicule sont présentes et cohérentes, sinon "Non conforme"
                    - "Cause" = Liste précise des pièces manquantes ou anomalies pour ce véhicule (ou "Dossier complet et conforme").
                    """

                prompt_systeme = f"""
                Tu es un contrôleur expert des dossiers de dépenses et marchés publics pour la Protection Civile.
                {consigne_mode}

                Applique STRICTEMENT les normes suivantes et vérifie la cohérence croisée (montants, dates, matricule, numéros) :
                {normes_utilisateur}

                COMPARATIF DES DEVIS (LE MOINS-DISANT) :
                Extrais TOUS les devis présents dans les documents (le devis principal retenu ET tous les devis contradictoires / concurrents) dans la liste "comparatif_devis", classés du montant TTC le plus petit au plus grand.
                Indique pour chacun : le fournisseur, le N° de devis, le montant TTC numérique (nombre décimal sans texte), la date, et son statut ("Retenu (Le moins-disant)" si c'est le plus petit montant et qu'il correspond au fournisseur retenu, "Anomalie : Plus cher que le concurrent" si un devis plus cher a été retenu, ou "Concurrent écarté" pour les devis plus chers non retenus).

                Réponds UNIQUEMENT en JSON valide :
                {{
                    "infos_dossier": {{
                        "affectation": "Ex: CR ORIENTAL / CS MIDAR (ou 'Non précisé')",
                        "matricule": "Ex: PC 164946 (ou 'Multi-véhicules' si lot)",
                        "fournisseur": "Nom du fournisseur retenu (ou 'Multi-fournisseurs')",
                        "montant_ttc": "Montant total TTC avec devise (ex: 2 770,00 DH)"
                    }},
                    "comparatif_devis": [
                        {{
                            "Fournisseur": "Nom de la société",
                            "N° Devis": "Numéro du devis",
                            "Date": "Date du devis",
                            "Montant TTC (DH)": 2770.00,
                            "Décision": "Le moins-disant (Retenu)" ou "Concurrent (Plus cher)" ou "Anomalie (Non moins-disant)"
                        }}
                    ],
                    "verdict_devis": "Explication en 1 phrase confirmant si le devis le moins cher (moins-disant) a bien été choisi ou s'il manque des devis contradictoires.",
                    "lignes": [
                        {{
                            "Document": "Nom de la pièce ou Matricule du véhicule",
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

# Fonctions de coloration des tableaux
def colorer_statut(val):
    v = str(val).strip()
    if v == "Conforme" or "moins-disant (Retenu)" in v:
        return "background-color: #065F46; color: #A7F3D0; font-weight: bold;"
    elif v == "Non conforme" or "Anomalie" in v:
        return "background-color: #991B1B; color: #FECACA; font-weight: bold;"
    return ""

# Fonction de génération Excel officielle formatée et imprimable
def generer_excel_officiel(df, df_devis, infos, verdict):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Fiche_Controle', startrow=7)
        ws = writer.sheets['Fiche_Controle']

        fill_navy = PatternFill(start_color="0F2C59", end_color="0F2C59", fill_type="solid")
        fill_sub = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        fill_green = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
        fill_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

        font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        font_bold = Font(name="Calibri", size=11, bold=True)
        font_green = Font(name="Calibri", size=11, bold=True, color="065F46")
        font_red = Font(name="Calibri", size=11, bold=True, color="991B1B")

        thin_border = Border(
            left=Side(style='thin', color='CBD5E1'),
            right=Side(style='thin', color='CBD5E1'),
            top=Side(style='thin', color='CBD5E1'),
            bottom=Side(style='thin', color='CBD5E1')
        )

        # En-tête officiel
        ws.merge_cells('A1:D1')
        ws['A1'] = "PROTECTION CIVILE — FICHE DE CONTRÔLE DE CONFORMITÉ DOCUMENTAIRE"
        ws['A1'].font = font_title
        ws['A1'].fill = fill_navy
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        ws['A3'] = "Affectation :"
        ws['B3'] = infos.get("affectation", "Non précisé")
        ws['C3'] = "Date d'audit :"
        ws['D3'] = datetime.now().strftime("%d/%m/%Y %H:%M")

        ws['A4'] = "Matricule / Lot :"
        ws['B4'] = infos.get("matricule", "Non précisé")
        ws['C4'] = "Fournisseur retenu :"
        ws['D4'] = infos.get("fournisseur", "Non précisé")

        ws['A5'] = "Montant TTC :"
        ws['B5'] = infos.get("montant_ttc", "Non précisé")

        for r in [3, 4, 5]:
            ws[f'A{r}'].font = font_bold
            ws[f'C{r}'].font = font_bold

        # En-tête du tableau principal (ligne 8)
        for col_idx in range(1, 5):
            cell = ws.cell(row=8, column=col_idx)
            cell.fill = fill_sub
            cell.font = font_header
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = thin_border
        ws.row_dimensions[8].height = 24

        for row_idx in range(9, 9 + len(df)):
            ws.row_dimensions[row_idx].height = 28
            for col_idx in range(1, 5):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if col_idx == 3:
                    if str(cell.value).strip() == "Conforme":
                        cell.fill = fill_green
                        cell.font = font_green
                    elif str(cell.value).strip() == "Non conforme":
                        cell.fill = fill_red
                        cell.font = font_red

        # Verdict & Signature en bas
        end_row = 9 + len(df) + 1
        ws.merge_cells(start_row=end_row, start_column=1, end_row=end_row, end_column=4)
        ws.cell(row=end_row, column=1, value=f"RÉSULTAT GLOBAL : {verdict}").font = font_bold

        sig_row = end_row + 3
        ws.cell(row=sig_row, column=1, value="Visa du Contrôleur :").font = font_bold
        ws.cell(row=sig_row, column=3, value="Visa du Chef de Service :").font = font_bold

        ws.column_dimensions['A'].width = 28
        ws.column_dimensions['B'].width = 26
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 55

        # Deuxième onglet : Comparatif des Devis (Le Moins-Disant)
        if not df_devis.empty:
            df_devis.to_excel(writer, index=False, sheet_name='Comparatif_Devis', startrow=2)
            ws2 = writer.sheets['Comparatif_Devis']
            ws2.merge_cells('A1:E1')
            ws2['A1'] = "TABLEAU COMPARATIF DES DEVIS (SÉLECTION DU MOINS-DISANT)"
            ws2['A1'].font = font_title
            ws2['A1'].fill = fill_navy
            ws2['A1'].alignment = Alignment(horizontal="center", vertical="center")
            ws2.row_dimensions[1].height = 28
            for c_i, width in enumerate([28, 18, 16, 20, 30], start=1):
                ws2.column_dimensions[chr(64 + c_i)].width = width

    return buffer.getvalue()

# 9. AFFICHAGE DES RÉSULTATS
if st.session_state.audit_data is not None:
    data = st.session_state.audit_data
    infos = data.get("infos_dossier", {})
    df_complet = pd.DataFrame(data["lignes"])
    df_complet.columns = ["Document", "Référence / N°", "Statut", "Cause"][:len(df_complet.columns)]

    total_pieces = len(df_complet)
    nb_conformes = len(df_complet[df_complet["Statut"] == "Conforme"])
    nb_non_conformes = len(df_complet[df_complet["Statut"] == "Non conforme"])
    taux_conformite = int((nb_conformes / total_pieces) * 100) if total_pieces > 0 else 0

    st.markdown("---")
    st.markdown("#### 2. Fiche d'Identité & Tableau de Vérification")

    # Carte d'identité automatique du dossier
    st.markdown(f"""
    <div class="id-grid">
        <div><div class="id-item-label">Affectation</div><div class="id-item-val">{infos.get('affectation', 'Non précisé')}</div></div>
        <div><div class="id-item-label">Matricule / Lot</div><div class="id-item-val">{infos.get('matricule', 'Non précisé')}</div></div>
        <div><div class="id-item-label">Fournisseur Retenu</div><div class="id-item-val">{infos.get('fournisseur', 'Non précisé')}</div></div>
        <div><div class="id-item-label">Montant Total TTC</div><div class="id-item-val">{infos.get('montant_ttc', 'Non précisé')}</div></div>
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Éléments contrôlés</div><div class="kpi-number">{total_pieces}</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Conformes</div><div class="kpi-number green">{nb_conformes}</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Non conformes</div><div class="kpi-number red">{nb_non_conformes}</div></div>', unsafe_allow_html=True)
    with c4:
        st.markdown(f'<div class="kpi-box"><div class="kpi-title">Conformité</div><div class="kpi-number blue">{taux_conformite}%</div></div>', unsafe_allow_html=True)

    verdict_cls = "verdict-fail" if nb_non_conformes > 0 else "verdict-pass"
    st.markdown(f'<div class="verdict-banner {verdict_cls}"><strong>Résultat global :</strong> {data["resultat_global"]}</div>', unsafe_allow_html=True)

    col_search, col_filter = st.columns([2, 1])
    with col_search:
        recherche = st.text_input("Rechercher", placeholder="Rechercher un document, matricule, numéro ou cause...", label_visibility="collapsed")
    with col_filter:
        filtre_statut = st.selectbox("Filtrer", ["Toutes les lignes", "Conforme uniquement", "Non conforme uniquement"], label_visibility="collapsed")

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

    # 10. TABLEAU COMPARATIF DES DEVIS (LE MOINS-DISANT)
    liste_devis = data.get("comparatif_devis", [])
    df_devis = pd.DataFrame(liste_devis) if liste_devis else pd.DataFrame()

    if not df_devis.empty:
        st.markdown("---")
        st.markdown("#### 3. Tableau Comparatif des Devis (Sélection du Moins-Disant)")
        if "Montant TTC (DH)" in df_devis.columns:
            df_devis["Montant TTC (DH)"] = pd.to_numeric(df_devis["Montant TTC (DH)"], errors="coerce")
            df_devis = df_devis.sort_values(by="Montant TTC (DH)", ascending=True)

        st.info(f"**Analyse de concurrence :** {data.get('verdict_devis', 'Comparatif des offres détectées dans le dossier.')}")
        st.dataframe(
            df_devis.style.map(colorer_statut, subset=["Décision"]) if "Décision" in df_devis.columns else df_devis,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Montant TTC (DH)": st.column_config.NumberColumn("Montant TTC (DH)", format="%.2f DH")
            }
        )

    st.write("")
    mat_clean = re.sub(r'[^A-Za-z0-9_-]', '_', str(infos.get('matricule', 'Dossier')))
    four_clean = re.sub(r'[^A-Za-z0-9_-]', '_', str(infos.get('fournisseur', 'PC')))
    nom_fichier_excel = f"Fiche_Controle_{mat_clean}_{four_clean}.xlsx"

    excel_bytes = generer_excel_officiel(df_complet, df_devis, infos, data["resultat_global"])

    st.download_button(
        label=f"Télécharger la Fiche Officielle ({nom_fichier_excel})",
        data=excel_bytes,
        file_name=nom_fichier_excel,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
