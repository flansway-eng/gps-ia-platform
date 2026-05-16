"""
╔══════════════════════════════════════════════════════════════╗
║         TechDoc AI — Global Pipeline Services                ║
║         Analyse automatique de documents techniques          ║
║                                                              ║
║  LANCEMENT : python techdoc_ai.py                            ║
║  PRÉREQUIS : pip install anthropic python-docx               ║
╚══════════════════════════════════════════════════════════════╝

CE QUE FAIT CET AGENT :
  1. Tu lui décris un document technique (ou colle son contenu texte)
  2. Claude extrait : équipements, spécifications, points QHSE, risques
  3. Il génère une fiche d'analyse Word (.docx) structurée et lisible

EXEMPLE D'UTILISATION :
  - Coller le texte d'un cahier des charges
  - Décrire un schéma PID (Process & Instrumentation Diagram)
  - Résumer les spécifications d'un tuyautage

LEXIQUE :
  - PID      = schéma de tuyauterie et d'instrumentation (plan technique)
  - ISO      = plan isométrique (vue 3D d'une tuyauterie en 2D)
  - CdC      = cahier des charges
  - QHSE     = Qualité, Hygiène, Sécurité, Environnement
  - Tag      = identifiant unique d'un équipement (ex: PV-101, V-201)
"""

import os
import sys
import json
from datetime import date

try:
    import anthropic
except ImportError:
    print("❌ Lance d'abord : pip install anthropic python-docx")
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("❌ Lance d'abord : pip install anthropic python-docx")
    sys.exit(1)


# ── Couleurs GPS ─────────────────────────────────
GPS_BLEU   = RGBColor(0x1A, 0x3C, 0x6E)
GPS_ORANGE = RGBColor(0xE8, 0x77, 0x22)
GPS_BLANC  = RGBColor(0xFF, 0xFF, 0xFF)
GPS_GRIS   = RGBColor(0x6B, 0x72, 0x80)
VERT       = RGBColor(0x16, 0xA3, 0x4A)
ROUGE      = RGBColor(0xDC, 0x26, 0x26)
ORANGE_ST  = RGBColor(0xD9, 0x77, 0x06)


# ════════════════════════════════════════════════════════════════
# SECTION 1 — EXEMPLE DE DOCUMENT TECHNIQUE
# (Remplace ce texte par ton vrai document dans ton cas d'usage)
# ════════════════════════════════════════════════════════════════

DOCUMENT_EXEMPLE = """
CAHIER DES CHARGES TECHNIQUE — RÉSEAU DE TUYAUTERIE PROCESS
Projet : Interconnexion unités de stockage GPL — Site de Vridi, Abidjan
Client : GESTOCI — Société de Gestion des Stocks Pétroliers
Révision : B | Date : mai 2026

=== DESCRIPTION GÉNÉRALE ===
Pose d'un réseau de tuyauterie acier carbone pour transfert de GPL (Gaz de Pétrole Liquéfié)
entre les sphères de stockage S-01 / S-02 et les bras de chargement camions.
Pression de conception : 25 bar. Température : -10°C à +60°C.
Longueur totale estimée : 320 mètres linéaires.

=== ÉQUIPEMENTS PRINCIPAUX ===
- 2 × Vannes d'isolement DN200 PN25 corps acier, actionneur pneumatique (TAG: XV-101, XV-102)
- 4 × Vannes manuelles à boisseau DN100 PN25 (TAG: MV-201 à MV-204)
- 1 × Séparateur gaz/liquide horizontal D=800mm L=1500mm (TAG: V-301)
- 2 × Pompes centrifuges Q=50 m³/h, H=45m, moteur 15kW ATEX (TAG: P-401A/B)
- 1 × Débitmètre massique Coriolis DN80 (TAG: FE-501)
- 1 × Clapet anti-retour DN150 (TAG: NRV-601)
- Tuyauterie acier A106 Gr.B, revêtement époxy-bitume externe

=== SPÉCIFICATIONS DE SOUDAGE ===
Procédé : SMAW (soudage à l'arc avec électrodes enrobées)
Qualification soudeurs : ASME IX requise
Contrôles : 100% radiographie sur joints de catégorie 1 et 2
Taux de rejet acceptable : < 2%
Traitement thermique post-soudage : requis sur épaisseur > 19mm

=== EXIGENCES QHSE ===
- Zone ATEX : Zone 1 (atmosphère explosive possible en fonctionnement normal)
- Tous équipements électriques Ex-d ou Ex-e certifiés ATEX
- Mise à la terre et liaisons équipotentielles obligatoires
- Détecteurs de gaz combustible : 4 capteurs répartis sur le rack de tuyauterie
- Vanne de sécurité PSV-701 tarée à 27.5 bar (110% pression conception)
- Permis de travail à feu obligatoire pour tous travaux de soudage
- Port obligatoire : casque, lunettes, gants anti-coupure, chaussures de sécurité S3

=== NORMES APPLICABLES ===
ASME B31.3 (tuyauterie de process), API 610 (pompes), API 6D (vannes),
ISO 5817 (qualité soudage), ATEX Directive 2014/34/UE

=== DÉLAI DE RÉALISATION ===
Durée estimée : 10 semaines. Démarrage prévu : 02 juin 2026.
"""


# ════════════════════════════════════════════════════════════════
# SECTION 2 — ANALYSE PAR CLAUDE
# ════════════════════════════════════════════════════════════════

def analyser_document(client, texte_document: str) -> dict:
    """
    Envoie le document à Claude et lui demande d'extraire les informations
    sous forme structurée (JSON).
    
    JSON = JavaScript Object Notation = format de données structurées
           que Python peut lire comme un dictionnaire.
    """
    print("   🤖 Claude analyse le document technique...")

    prompt = f"""Tu es un expert en ingénierie de tuyauterie industrielle et QHSE.
Analyse ce document technique et extrais les informations en JSON STRICT (sans texte avant/après).

Document à analyser :
\"\"\"
{texte_document}
\"\"\"

Retourne UNIQUEMENT ce JSON (sans balises markdown, sans explications) :
{{
  "projet": {{
    "nom": "nom du projet",
    "client": "nom du client",
    "site": "localisation",
    "date": "date du document",
    "revision": "révision du document"
  }},
  "resume_executif": "2-3 phrases résumant l'essentiel du projet pour un directeur",
  "equipements": [
    {{
      "tag": "identifiant équipement",
      "type": "type d'équipement",
      "specification": "caractéristiques clés",
      "criticite": "Critique|Important|Standard"
    }}
  ],
  "specifications_cles": [
    {{
      "categorie": "catégorie (ex: Soudage, Pression, Matériaux...)",
      "valeur": "valeur ou exigence",
      "norme": "norme applicable si mentionnée"
    }}
  ],
  "exigences_qhse": [
    {{
      "type": "type (ATEX|Soudage|EPI|Sécurité process|Environnement)",
      "exigence": "description de l'exigence",
      "niveau": "Obligatoire|Recommandé"
    }}
  ],
  "risques": [
    {{
      "risque": "description du risque identifié",
      "niveau": "Élevé|Moyen|Faible",
      "recommandation": "action recommandée"
    }}
  ],
  "points_vigilance": [
    "point de vigilance 1",
    "point de vigilance 2"
  ],
  "normes_applicables": ["liste", "des", "normes"],
  "delai_semaines": 0,
  "observations_expert": "commentaire expert global de 2-3 phrases"
}}"""

    reponse = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=3000,
        messages=[{"role": "user", "content": prompt}]
    )

    texte_reponse = reponse.content[0].text.strip()

    # Nettoyer les balises markdown si Claude les a ajoutées
    # (parfois Claude entoure le JSON de ```json ... ```)
    if texte_reponse.startswith("```"):
        lignes = texte_reponse.split("\n")
        texte_reponse = "\n".join(lignes[1:-1])

    try:
        return json.loads(texte_reponse)
    except json.JSONDecodeError:
        print("   ⚠️  Reformatage de la réponse...")
        # Si le JSON est malformé, on demande à Claude de corriger
        correction = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=3000,
            messages=[
                {"role": "user", "content": prompt},
                {"role": "assistant", "content": texte_reponse},
                {"role": "user", "content": "Retourne uniquement le JSON valide, sans aucun texte avant ou après."}
            ]
        )
        return json.loads(correction.content[0].text.strip())


# ════════════════════════════════════════════════════════════════
# SECTION 3 — GÉNÉRATION DU DOCUMENT WORD
# ════════════════════════════════════════════════════════════════

def set_cell_bg(cellule, couleur_hex: str):
    """Colorie le fond d'une cellule Word."""
    tc = cellule._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), couleur_hex)
    tcPr.append(shd)


def ecrire_cellule(cellule, texte, gras=False, taille=9, couleur=None, centrer=False):
    """Écrit du texte formaté dans une cellule de tableau."""
    para = cellule.paragraphs[0]
    if centrer:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(str(texte))
    run.bold = gras
    run.font.size = Pt(taille)
    run.font.name = "Arial"
    if couleur:
        run.font.color.rgb = couleur


def ajouter_para(doc, texte, taille=10, gras=False, couleur=None,
                  centrer=False, avant=0, apres=6):
    """Ajoute un paragraphe au document avec mise en forme."""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER if centrer else WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.space_before = Pt(avant)
    para.paragraph_format.space_after = Pt(apres)
    run = para.add_run(str(texte))
    run.bold = gras
    run.font.size = Pt(taille)
    run.font.name = "Arial"
    if couleur:
        run.font.color.rgb = couleur
    return para


def ajouter_titre(doc, texte, numero):
    """Ajoute un titre de section avec ligne orange GPS."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after = Pt(4)
    run = para.add_run(f"{numero}  {texte.upper()}")
    run.bold = True
    run.font.size = Pt(12)
    run.font.name = "Arial"
    run.font.color.rgb = GPS_BLEU
    # Ligne orange sous le titre
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single')
    bot.set(qn('w:sz'), '12')
    bot.set(qn('w:space'), '1')
    bot.set(qn('w:color'), 'E87722')
    pBdr.append(bot)
    pPr.append(pBdr)


def couleur_niveau(niveau: str) -> tuple:
    """Retourne la couleur et le fond selon le niveau de risque/criticité."""
    if niveau in ["Élevé", "Critique", "Obligatoire"]:
        return ROUGE, "FEEAEA"
    elif niveau in ["Moyen", "Important", "Recommandé"]:
        return ORANGE_ST, "FEF3C7"
    else:
        return VERT, "F0FDF4"


def generer_fiche_word(analyse: dict, fichier_sortie: str):
    """Construit la fiche d'analyse technique Word complète."""
    doc = Document()

    # Marges
    for s in doc.sections:
        s.top_margin = Cm(2)
        s.bottom_margin = Cm(2)
        s.left_margin = Cm(2.5)
        s.right_margin = Cm(2.5)

    p = analyse.get("projet", {})

    # ── En-tête GPS ──────────────────────────────────────────
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = tbl.cell(0, 0)
    set_cell_bg(c, "1A3C6E")
    c.paragraphs[0].clear()
    pa = c.add_paragraph()
    pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pa.paragraph_format.space_before = Pt(10)
    r = pa.add_run("GLOBAL PIPELINE SERVICES  ·  FICHE D'ANALYSE TECHNIQUE")
    r.bold = True; r.font.size = Pt(14); r.font.name = "Arial"; r.font.color.rgb = GPS_BLANC
    pb = c.add_paragraph()
    pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb.paragraph_format.space_after = Pt(10)
    rb = pb.add_run("Analyse générée par TechDoc AI  ·  " + date.today().strftime("%d/%m/%Y"))
    rb.font.size = Pt(9); rb.font.name = "Arial"; rb.font.color.rgb = RGBColor(0x93, 0xB5, 0xD8)

    doc.add_paragraph()

    # ── Infos projet ─────────────────────────────────────────
    tbl_p = doc.add_table(rows=5, cols=2)
    tbl_p.style = "Table Grid"
    infos = [
        ("Projet", p.get("nom", "—")),
        ("Client", p.get("client", "—")),
        ("Site", p.get("site", "—")),
        ("Révision", p.get("revision", "—")),
        ("Date document", p.get("date", "—")),
    ]
    for i, (label, valeur) in enumerate(infos):
        set_cell_bg(tbl_p.cell(i, 0), "EBF2FA")
        ecrire_cellule(tbl_p.cell(i, 0), label, gras=True, taille=9, couleur=GPS_BLEU)
        ecrire_cellule(tbl_p.cell(i, 1), valeur, taille=9)
        tbl_p.cell(i, 0).width = Cm(4)
        tbl_p.cell(i, 1).width = Cm(13)

    doc.add_paragraph()

    # ── Résumé exécutif ──────────────────────────────────────
    ajouter_titre(doc, "Résumé exécutif", "1.")
    ajouter_para(doc, analyse.get("resume_executif", ""), taille=10, avant=6, apres=8)

    # Observations expert (encadré)
    para_obs = doc.add_paragraph()
    para_obs.paragraph_format.space_before = Pt(4)
    para_obs.paragraph_format.space_after = Pt(10)
    pPr = para_obs._p.get_or_add_pPr()
    # Encadré bleu gauche
    pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '18')
    left.set(qn('w:space'), '10')
    left.set(qn('w:color'), '1A3C6E')
    pBdr.append(left)
    pPr.append(pBdr)
    r_obs = para_obs.add_run("Expert GPS : " + analyse.get("observations_expert", ""))
    r_obs.font.size = Pt(9)
    r_obs.font.name = "Arial"
    r_obs.font.color.rgb = GPS_BLEU
    r_obs.italic = True

    # ── Registre des équipements ─────────────────────────────
    equipements = analyse.get("equipements", [])
    if equipements:
        ajouter_titre(doc, f"Registre des équipements ({len(equipements)} identifiés)", "2.")
        tbl_e = doc.add_table(rows=1 + len(equipements), cols=4)
        tbl_e.style = "Table Grid"

        for ci, (en, larg) in enumerate(zip(
            ["Tag", "Type d'équipement", "Spécification", "Criticité"],
            [Cm(2.5), Cm(5), Cm(7), Cm(2.5)]
        )):
            c = tbl_e.cell(0, ci)
            set_cell_bg(c, "1A3C6E")
            c.width = larg
            ecrire_cellule(c, en, gras=True, taille=9, couleur=GPS_BLANC, centrer=(ci in [0, 3]))

        for ri, eq in enumerate(equipements, 1):
            bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
            coul, fond = couleur_niveau(eq.get("criticite", "Standard"))
            for ci, larg in enumerate([Cm(2.5), Cm(5), Cm(7), Cm(2.5)]):
                tbl_e.cell(ri, ci).width = larg
                set_cell_bg(tbl_e.cell(ri, ci), bg)
            set_cell_bg(tbl_e.cell(ri, 3), fond)
            ecrire_cellule(tbl_e.cell(ri, 0), eq.get("tag", "—"), taille=9, gras=True, centrer=True)
            ecrire_cellule(tbl_e.cell(ri, 1), eq.get("type", "—"), taille=9)
            ecrire_cellule(tbl_e.cell(ri, 2), eq.get("specification", "—"), taille=8)
            ecrire_cellule(tbl_e.cell(ri, 3), eq.get("criticite", "—"), taille=9,
                           gras=True, couleur=coul, centrer=True)

    # ── Spécifications clés ──────────────────────────────────
    specs = analyse.get("specifications_cles", [])
    if specs:
        ajouter_titre(doc, "Spécifications clés", "3.")
        tbl_s = doc.add_table(rows=1 + len(specs), cols=3)
        tbl_s.style = "Table Grid"
        for ci, (en, larg) in enumerate(zip(
            ["Catégorie", "Valeur / Exigence", "Norme applicable"],
            [Cm(4), Cm(8), Cm(5)]
        )):
            c = tbl_s.cell(0, ci)
            set_cell_bg(c, "1A3C6E")
            c.width = larg
            ecrire_cellule(c, en, gras=True, taille=9, couleur=GPS_BLANC)

        for ri, spec in enumerate(specs, 1):
            bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
            for ci, larg in enumerate([Cm(4), Cm(8), Cm(5)]):
                set_cell_bg(tbl_s.cell(ri, ci), bg)
                tbl_s.cell(ri, ci).width = larg
            set_cell_bg(tbl_s.cell(ri, 0), "EBF2FA")
            ecrire_cellule(tbl_s.cell(ri, 0), spec.get("categorie", "—"), gras=True, taille=9, couleur=GPS_BLEU)
            ecrire_cellule(tbl_s.cell(ri, 1), spec.get("valeur", "—"), taille=9)
            ecrire_cellule(tbl_s.cell(ri, 2), spec.get("norme", "—"), taille=8, couleur=GPS_GRIS)

    # ── Exigences QHSE ───────────────────────────────────────
    qhse = analyse.get("exigences_qhse", [])
    if qhse:
        ajouter_titre(doc, "Exigences QHSE", "4.")
        tbl_q = doc.add_table(rows=1 + len(qhse), cols=3)
        tbl_q.style = "Table Grid"
        for ci, (en, larg) in enumerate(zip(
            ["Type", "Exigence", "Niveau"],
            [Cm(3), Cm(11), Cm(3)]
        )):
            c = tbl_q.cell(0, ci)
            set_cell_bg(c, "1A3C6E")
            c.width = larg
            ecrire_cellule(c, en, gras=True, taille=9, couleur=GPS_BLANC)

        for ri, ex in enumerate(qhse, 1):
            coul, fond = couleur_niveau(ex.get("niveau", "Recommandé"))
            bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
            for ci, larg in enumerate([Cm(3), Cm(11), Cm(3)]):
                set_cell_bg(tbl_q.cell(ri, ci), bg)
                tbl_q.cell(ri, ci).width = larg
            set_cell_bg(tbl_q.cell(ri, 2), fond)
            ecrire_cellule(tbl_q.cell(ri, 0), ex.get("type", "—"), taille=9, gras=True, couleur=GPS_BLEU)
            ecrire_cellule(tbl_q.cell(ri, 1), ex.get("exigence", "—"), taille=9)
            ecrire_cellule(tbl_q.cell(ri, 2), ex.get("niveau", "—"), taille=9,
                           gras=True, couleur=coul, centrer=True)

    # ── Risques identifiés ───────────────────────────────────
    risques = analyse.get("risques", [])
    if risques:
        ajouter_titre(doc, "Risques identifiés & Recommandations", "5.")
        tbl_r = doc.add_table(rows=1 + len(risques), cols=3)
        tbl_r.style = "Table Grid"
        for ci, (en, larg) in enumerate(zip(
            ["Risque", "Niveau", "Recommandation"],
            [Cm(6), Cm(2.5), Cm(8.5)]
        )):
            c = tbl_r.cell(0, ci)
            set_cell_bg(c, "1A3C6E")
            c.width = larg
            ecrire_cellule(c, en, gras=True, taille=9, couleur=GPS_BLANC)

        for ri, risk in enumerate(risques, 1):
            coul, fond = couleur_niveau(risk.get("niveau", "Moyen"))
            for ci, larg in enumerate([Cm(6), Cm(2.5), Cm(8.5)]):
                tbl_r.cell(ri, ci).width = larg
            set_cell_bg(tbl_r.cell(ri, 0), "F8FAFC")
            set_cell_bg(tbl_r.cell(ri, 1), fond)
            set_cell_bg(tbl_r.cell(ri, 2), "FFFFFF")
            ecrire_cellule(tbl_r.cell(ri, 0), risk.get("risque", "—"), taille=9)
            ecrire_cellule(tbl_r.cell(ri, 1), risk.get("niveau", "—"), taille=9,
                           gras=True, couleur=coul, centrer=True)
            ecrire_cellule(tbl_r.cell(ri, 2), risk.get("recommandation", "—"), taille=9)

    # ── Points de vigilance ──────────────────────────────────
    vigilance = analyse.get("points_vigilance", [])
    if vigilance:
        ajouter_titre(doc, "Points de vigilance", "6.")
        for i, pt in enumerate(vigilance, 1):
            ajouter_para(doc, f"{i}.  {pt}", taille=9, couleur=ORANGE_ST, apres=4)

    # ── Normes applicables ───────────────────────────────────
    normes = analyse.get("normes_applicables", [])
    if normes:
        ajouter_titre(doc, "Normes applicables", "7.")
        ajouter_para(doc, "  ·  ".join(normes), taille=9, couleur=GPS_GRIS, avant=4, apres=10)

    # ── Pied de page ─────────────────────────────────────────
    para_pied = doc.add_paragraph()
    pPr2 = para_pied._p.get_or_add_pPr()
    pBdr2 = OxmlElement('w:pBdr')
    bot2 = OxmlElement('w:bottom')
    bot2.set(qn('w:val'), 'single')
    bot2.set(qn('w:sz'), '6')
    bot2.set(qn('w:space'), '1')
    bot2.set(qn('w:color'), '1A3C6E')
    pBdr2.append(bot2)
    pPr2.append(pBdr2)
    ajouter_para(doc, "Document généré automatiquement par TechDoc AI — GPS | Confidentiel — Usage interne",
                  taille=8, couleur=GPS_GRIS, centrer=True, avant=4)

    doc.save(fichier_sortie)
    print(f"\n✅ Fiche d'analyse sauvegardée : {fichier_sortie}")


# ════════════════════════════════════════════════════════════════
# SECTION 4 — PROGRAMME PRINCIPAL
# ════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  📐  TechDoc AI — Global Pipeline Services")
    print("  Analyse automatique de documents techniques")
    print("=" * 60)

    # ── Clé API ──────────────────────────────────────────────
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("\n🔑 Clé API requise (console.anthropic.com → API Keys)")
        api_key = input("   Colle ta clé ici : ").strip()
    if not api_key:
        print("❌ Aucune clé. Arrêt.")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)

    # ── Choix du document ─────────────────────────────────────
    print("\n📄 QUEL DOCUMENT ANALYSER ?")
    print("   1 → Utiliser l'exemple intégré (cahier des charges GPL Vridi)")
    print("   2 → Coller ton propre texte de document")
    choix = input("\n   Ton choix (1 ou 2) : ").strip()

    if choix == "2":
        print("\n   Colle le texte de ton document ci-dessous.")
        print("   Quand tu as fini, saute une ligne et tape 'FIN' puis Entrée :\n")
        lignes = []
        while True:
            ligne = input()
            if ligne.strip().upper() == "FIN":
                break
            lignes.append(ligne)
        document = "\n".join(lignes)
        if not document.strip():
            print("   Aucun texte reçu. Utilisation de l'exemple.")
            document = DOCUMENT_EXEMPLE
    else:
        document = DOCUMENT_EXEMPLE
        print("\n   ✓ Document exemple chargé (cahier des charges GPL Vridi)")

    # ── Analyse par Claude ────────────────────────────────────
    print("\n🤖 Analyse en cours par Claude IA...")
    try:
        analyse = analyser_document(client, document)
        nb_eq = len(analyse.get("equipements", []))
        nb_risques = len(analyse.get("risques", []))
        print(f"   ✓ {nb_eq} équipements identifiés")
        print(f"   ✓ {nb_risques} risques analysés")
        print(f"   ✓ {len(analyse.get('exigences_qhse', []))} exigences QHSE extraites")
    except anthropic.AuthenticationError:
        print("❌ Clé API invalide.")
        sys.exit(1)
    except Exception as e:
        print(f"❌ Erreur analyse : {e}")
        sys.exit(1)

    # ── Génération Word ───────────────────────────────────────
    print("\n📄 Génération de la fiche Word...")
    nom_projet = analyse.get("projet", {}).get("nom", "Projet")
    nom_fichier = f"../rapports/TechDoc_{nom_projet[:30].replace(' ', '_')}_{date.today().strftime('%d-%m-%Y')}.docx"
    generer_fiche_word(analyse, nom_fichier)

    taille_ko = os.path.getsize(nom_fichier) // 1024
    print(f"   Taille : {taille_ko} Ko")
    print(f"\n{'=' * 60}")
    print(f"  🎉 FICHE D'ANALYSE GÉNÉRÉE !")
    print(f"  📁 Fichier : {nom_fichier}")
    print(f"  ➜  Ouvre avec Microsoft Word")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
