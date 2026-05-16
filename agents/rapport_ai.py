"""
╔══════════════════════════════════════════════════════════════╗
║           RapportAI — Global Pipeline Services               ║
║           Générateur automatique de rapports de chantier     ║
║                                                              ║
║  LANCEMENT : python rapport_ai.py                            ║
║  PRÉREQUIS : pip install anthropic python-docx               ║
╚══════════════════════════════════════════════════════════════╝

COMMENT ÇA MARCHE EN 4 ÉTAPES :
  1. Ce script lit les données du chantier (fichier JSON)
  2. Il appelle Claude (IA d'Anthropic) pour rédiger les textes
  3. Il met en page un rapport Word professionnel
  4. Il sauvegarde le fichier .docx prêt à envoyer

LEXIQUE POUR DÉBUTANT :
  - API Key    = mot de passe pour utiliser Claude depuis un programme
  - JSON       = format de données structurées (comme un formulaire)
  - .docx      = format Word (Microsoft Word)
  - Fonction   = bloc de code qui accomplit une tâche précise
  - Variable   = boîte qui stocke une valeur (ex: nom = "GPS")
"""

import os
import json
import sys
from datetime import date

# ── Vérification des bibliothèques nécessaires ──────────────────
# "Bibliothèque" = ensemble d'outils prêts à l'emploi qu'on importe
try:
    import anthropic
except ImportError:
    print("❌ ERREUR : La bibliothèque 'anthropic' n'est pas installée.")
    print("   Solution : ouvre ton terminal et tape :")
    print("   pip install anthropic python-docx")
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import docx.shared as shared
except ImportError:
    print("❌ ERREUR : La bibliothèque 'python-docx' n'est pas installée.")
    print("   Solution : ouvre ton terminal et tape :")
    print("   pip install anthropic python-docx")
    sys.exit(1)


# ════════════════════════════════════════════════════════════════
# SECTION 1 — CONFIGURATION
# ════════════════════════════════════════════════════════════════

# Couleurs officielles Global Pipeline Services
# RGBColor(R, G, B) → les 3 composantes de couleur de 0 à 255
GPS_BLEU    = RGBColor(0x1A, 0x3C, 0x6E)   # Bleu #1A3C6E
GPS_ORANGE  = RGBColor(0xE8, 0x77, 0x22)   # Orange #E87722
GPS_BLANC   = RGBColor(0xFF, 0xFF, 0xFF)   # Blanc
GPS_GRIS    = RGBColor(0x6B, 0x72, 0x80)   # Gris texte secondaire
GPS_BLEU_C  = RGBColor(0xEB, 0xF2, 0xFA)   # Bleu très clair (fond tableau)
VERT        = RGBColor(0x16, 0xA3, 0x4A)   # Vert (statut OK)
ROUGE       = RGBColor(0xDC, 0x26, 0x26)   # Rouge (alerte)
ORANGE_ST   = RGBColor(0xD9, 0x77, 0x06)   # Ambre (attention)


# ════════════════════════════════════════════════════════════════
# SECTION 2 — DONNÉES DU CHANTIER
# ════════════════════════════════════════════════════════════════

def obtenir_donnees_chantier():
    """
    Retourne les données du chantier.
    En production : ces données viendraient d'un formulaire ou d'une base de données.
    Pour l'instant : on les écrit directement ici pour tester.
    """
    return {
        "chantier": {
            "nom": "Pose pipeline CNPS Zone Industrielle Vridi",
            "client": "CNPS Côte d'Ivoire",
            "localisation": "Zone Industrielle Vridi, Abidjan",
            "date_debut": "07/04/2025",
            "date_fin_prevue": "30/06/2025",
            "chef_chantier": "Kouamé Yao",
            "assistant_technique": "Fatou Diallo",
        },
        "rapport": {
            "date": date.today().strftime("%d/%m/%Y"),
            "semaine": 6,
            "redacteur": "Fatou Diallo — Assistant Technique",
        },
        "avancement": {
            "global_prevu_pct": 48,
            "global_reel_pct": 52,
            "lots": [
                {
                    "nom": "Terrassement & génie civil",
                    "prevu_pct": 100, "reel_pct": 100,
                    "statut": "Terminé",
                    "obs": "Réceptionné sans réserve le 28/04"
                },
                {
                    "nom": "Fourniture & pose tuyauterie DN400",
                    "prevu_pct": 65, "reel_pct": 71,
                    "statut": "En cours",
                    "obs": "700 ml posés sur 985 ml — avance de 6 jours"
                },
                {
                    "nom": "Soudage TIG / Argon",
                    "prevu_pct": 55, "reel_pct": 60,
                    "statut": "En cours",
                    "obs": "Taux de rejet radio : 1.2% (seuil 3%)"
                },
                {
                    "nom": "Épreuves hydrauliques",
                    "prevu_pct": 0, "reel_pct": 0,
                    "statut": "Non démarré",
                    "obs": "Planifié à partir de S8"
                },
            ]
        },
        "kpis": {
            "ml_poses": 700,
            "ml_total": 985,
            "conformite_soudage_pct": 98.8,
            "incidents": 0,
            "quasi_accidents": 1,
            "heures_travaillees": 864,
            "joints_soudes": 142,
        },
        "ressources": {
            "effectif_prevu": 18,
            "effectif_present": 16,
            "materiel_actif": [
                "Tractopelle Komatsu PC200",
                "Poste soudure ESAB 500A (×3)",
                "Camion-grue 15T",
            ],
            "materiel_hs": [
                "Groupe électrogène 45kVA — panne alternateur (réparation en cours)",
            ]
        },
        "qhse": {
            "incidents": [],
            "quasi_accidents": ["Glissade opérateur zone boueuse le 09/05 — sans blessure"],
            "actions": [
                "Pose plaques antidérapantes sur voies de circulation (10/05)",
                "Rappel sécurité au brief équipe du 11/05",
            ],
            "epi_pct": 100,
        },
        "points_attention": [
            "Livraison robinetterie prévue le 20/05 — délai à confirmer fournisseur",
            "Réunion coordination client CNPS le 15/05",
            "Révision planning épreuves hydrauliques si saison des pluies",
        ],
        "actions_s7": [
            "Finaliser pose tuyauterie tronçon 3",
            "Démarrer assemblage brides et robinetterie",
            "Réceptionner et contrôler accessoires du 20/05",
            "Réparation groupe électrogène (délai prestataire : 3 jours)",
        ]
    }


# ════════════════════════════════════════════════════════════════
# SECTION 3 — APPELS À CLAUDE (L'INTELLIGENCE ARTIFICIELLE)
# ════════════════════════════════════════════════════════════════

def appeler_claude(api_key: str, prompt: str, max_tokens: int = 500) -> str:
    """
    Envoie un message à Claude et retourne sa réponse.
    
    'api_key'   = ta clé d'accès à l'API Anthropic (comme un mot de passe)
    'prompt'    = la question ou instruction qu'on pose à Claude
    'max_tokens'= longueur maximale de la réponse (1 token ≈ ¾ de mot)
    """
    client = anthropic.Anthropic(api_key=api_key)
    reponse = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=max_tokens,
        messages=[{"role": "user", "content": prompt}]
    )
    return reponse.content[0].text


def generer_synthese(api_key: str, d: dict) -> str:
    """Demande à Claude de rédiger la synthèse executive (résumé pour la direction)."""
    print("   🤖 Claude rédige la synthèse executive...")
    a = d["avancement"]
    k = d["kpis"]
    prompt = f"""Tu es directeur technique chez Global Pipeline Services à Abidjan.
Rédige une synthèse executive de 3 à 4 phrases pour ce rapport de chantier.
Elle doit être percutante, chiffrée, et permettre à la direction de comprendre
la situation en 20 secondes. Ton professionnel, pas de formules creuses.

Données :
- Chantier : {d['chantier']['nom']}
- Avancement réel : {a['global_reel_pct']}% (prévu : {a['global_prevu_pct']}%)
- Mètres linéaires posés : {k['ml_poses']} / {k['ml_total']}
- Taux conformité soudage : {k['conformite_soudage_pct']}%
- Incidents sécurité : {k['incidents']}
- Points d'attention : {', '.join(d['points_attention'])}"""
    return appeler_claude(api_key, prompt, 300)


def generer_analyse_avancement(api_key: str, d: dict) -> str:
    """Demande à Claude d'analyser l'avancement par lot de travaux."""
    print("   🤖 Claude analyse l'avancement des lots...")
    lots_txt = "\n".join([
        f"- {l['nom']} : {l['reel_pct']}% réel vs {l['prevu_pct']}% prévu ({l['statut']}) — {l['obs']}"
        for l in d["avancement"]["lots"]
    ])
    prompt = f"""Tu es expert en gestion de chantiers industriels pipeline.
Rédige un commentaire expert de 120 mots sur l'avancement de ce chantier.
Sois factuel, précis. Mentionne les points forts ET les points de vigilance.
Texte continu sans listes, ton rapport technique professionnel en français.

Lots de travaux :
{lots_txt}

KPIs : {d['kpis']['joints_soudes']} joints soudés, {d['kpis']['conformite_soudage_pct']}% conformité"""
    return appeler_claude(api_key, prompt, 350)


def generer_risques(api_key: str, d: dict) -> list:
    """Demande à Claude d'identifier les risques et recommandations."""
    print("   🤖 Claude identifie les risques et recommandations...")
    prompt = f"""Tu es expert QHSE et planification chantier industriel.
Identifie exactement 4 risques et donne une recommandation concrète pour chacun.
Format STRICT (une ligne par risque) :
RISQUE : [titre court] | RECOMMANDATION : [action concrète]

Données chantier :
- Matériel HS : {', '.join(d['ressources']['materiel_hs'])}
- Points attention : {', '.join(d['points_attention'])}
- QHSE : {', '.join(d['qhse']['quasi_accidents'])}
- Prochaine phase critique : Épreuves hydrauliques S8"""
    
    texte = appeler_claude(api_key, prompt, 400)
    
    # Découper le texte en liste de paires [risque, recommandation]
    # "Découper" = séparer le texte ligne par ligne
    risques = []
    for ligne in texte.strip().split("\n"):
        if "RISQUE" in ligne and "RECOMMANDATION" in ligne:
            parties = ligne.split("|")
            if len(parties) == 2:
                r = parties[0].replace("RISQUE :", "").strip()
                rec = parties[1].replace("RECOMMANDATION :", "").strip()
                risques.append({"risque": r, "recommandation": rec})
    
    # Si Claude n'a pas respecté le format, on crée des données de secours
    if not risques:
        risques = [
            {"risque": "Livraison robinetterie retardée",
             "recommandation": "Confirmer sous 48h avec fournisseur, identifier source alternative"},
            {"risque": "Groupe électrogène hors service",
             "recommandation": "Imposer délai ferme 3j au prestataire, prévoir location si dépassé"},
            {"risque": "Saison des pluies — épreuves hydrauliques",
             "recommandation": "Anticiper mobilisation pompes et raccordements dès S7"},
            {"risque": "Glissade zone boueuse",
             "recommandation": "Inspection complète voies de circulation avant S7"},
        ]
    return risques


# ════════════════════════════════════════════════════════════════
# SECTION 4 — GÉNÉRATION DU DOCUMENT WORD
# ════════════════════════════════════════════════════════════════

def set_cell_bg(cellule, couleur_hex: str):
    """
    Colorie le fond d'une cellule de tableau.
    'couleur_hex' = code couleur sans # (ex: "1A3C6E" pour le bleu GPS)
    Cette fonction utilise le XML interne de Word pour appliquer la couleur.
    """
    tc = cellule._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), couleur_hex)
    tcPr.append(shd)


def ajouter_texte_cellule(cellule, texte: str, gras=False, taille=10,
                           couleur=None, centrer=False):
    """
    Écrit du texte dans une cellule de tableau avec la mise en forme voulue.
    """
    para = cellule.paragraphs[0]
    if centrer:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(str(texte))
    run.bold = gras
    run.font.size = Pt(taille)
    run.font.name = "Arial"
    if couleur:
        run.font.color.rgb = couleur


def couleur_statut(statut: str):
    """Retourne la couleur correspondant au statut d'un lot."""
    if statut == "Terminé":
        return VERT
    elif statut == "En cours":
        return GPS_BLEU
    else:
        return ORANGE_ST


def ajouter_paragraphe(doc, texte: str, taille=10, gras=False,
                        couleur=None, centrer=False, espace_avant=0, espace_apres=6):
    """
    Ajoute un paragraphe de texte au document avec la mise en forme voulue.
    """
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER if centrer else WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.space_before = Pt(espace_avant)
    para.paragraph_format.space_after = Pt(espace_apres)
    run = para.add_run(texte)
    run.bold = gras
    run.font.size = Pt(taille)
    run.font.name = "Arial"
    if couleur:
        run.font.color.rgb = couleur
    return para


def ajouter_titre_section(doc, texte: str, numero: str):
    """Ajoute un titre de section avec la ligne orange GPS."""
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(14)
    para.paragraph_format.space_after = Pt(2)
    run = para.add_run(f"{numero}  {texte.upper()}")
    run.bold = True
    run.font.size = Pt(12)
    run.font.name = "Arial"
    run.font.color.rgb = GPS_BLEU

    # Ligne de séparation orange sous le titre
    # On ajoute un bord en bas du paragraphe (couleur orange GPS)
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '12')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'E87722')
    pBdr.append(bottom)
    pPr.append(pBdr)


def generer_document(d: dict, synthese: str, analyse: str, risques: list,
                     fichier_sortie: str):
    """
    Construit le document Word complet page par page.
    
    'd'            = données du chantier (dictionnaire Python)
    'synthese'     = texte rédigé par Claude
    'analyse'      = texte rédigé par Claude
    'risques'      = liste de risques identifiés par Claude
    'fichier_sortie' = nom du fichier .docx à créer
    """
    doc = Document()

    # ── Marges du document (2 cm de chaque côté) ──────────────
    for section_doc in doc.sections:
        section_doc.top_margin    = Cm(2)
        section_doc.bottom_margin = Cm(2)
        section_doc.left_margin   = Cm(2.5)
        section_doc.right_margin  = Cm(2.5)

    # ══════════════════════════════════════════════════════════
    # PAGE DE GARDE
    # ══════════════════════════════════════════════════════════
    print("   📄 Construction de la page de garde...")

    # Bande d'en-tête bleue GPS (tableau 1 cellule)
    tbl_entete = doc.add_table(rows=1, cols=1)
    tbl_entete.alignment = WD_TABLE_ALIGNMENT.CENTER
    cellule = tbl_entete.cell(0, 0)
    set_cell_bg(cellule, "1A3C6E")
    cellule.width = Cm(17)
    # Vider le paragraphe vide automatique
    cellule.paragraphs[0].clear()
    p1 = cellule.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(14)
    r1 = p1.add_run("GLOBAL PIPELINE SERVICES")
    r1.bold = True
    r1.font.size = Pt(22)
    r1.font.name = "Arial"
    r1.font.color.rgb = GPS_BLANC
    p2 = cellule.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(14)
    r2 = p2.add_run("Services Industriels  ·  Pipeline  ·  Oil & Gas")
    r2.font.size = Pt(10)
    r2.font.name = "Arial"
    r2.font.color.rgb = RGBColor(0x93, 0xB5, 0xD8)

    doc.add_paragraph()  # espace vide

    # Titre du rapport
    ajouter_paragraphe(doc, "RAPPORT D'AVANCEMENT DE CHANTIER",
                        taille=18, gras=True, couleur=GPS_BLEU,
                        centrer=True, espace_avant=20, espace_apres=6)
    ajouter_paragraphe(doc,
                        f"Semaine {d['rapport']['semaine']}  ·  {d['rapport']['date']}",
                        taille=12, couleur=GPS_GRIS, centrer=True, espace_apres=20)

    # Ligne orange de séparation
    para_ligne = doc.add_paragraph()
    para_ligne.paragraph_format.space_before = Pt(4)
    para_ligne.paragraph_format.space_after = Pt(16)
    pPr = para_ligne._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '18')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'E87722')
    pBdr.append(bottom)
    pPr.append(pBdr)

    # Informations du chantier (tableau 2 colonnes)
    tbl_info = doc.add_table(rows=5, cols=2)
    tbl_info.alignment = WD_TABLE_ALIGNMENT.CENTER
    etiquettes = ["Chantier", "Client", "Localisation", "Chef de chantier", "Rédacteur"]
    valeurs = [
        d["chantier"]["nom"],
        d["chantier"]["client"],
        d["chantier"]["localisation"],
        d["chantier"]["chef_chantier"],
        d["rapport"]["redacteur"],
    ]
    largeurs = [Cm(4), Cm(12)]
    for i, (etiq, val) in enumerate(zip(etiquettes, valeurs)):
        ligne = tbl_info.rows[i]
        set_cell_bg(ligne.cells[0], "EBF2FA")
        ajouter_texte_cellule(ligne.cells[0], etiq, gras=True,
                               taille=10, couleur=GPS_BLEU)
        ajouter_texte_cellule(ligne.cells[1], val, taille=10)
        ligne.cells[0].width = largeurs[0]
        ligne.cells[1].width = largeurs[1]

    doc.add_page_break()  # Saut de page → début du rapport

    # ══════════════════════════════════════════════════════════
    # SECTION 1 — SYNTHÈSE EXECUTIVE + KPIs
    # ══════════════════════════════════════════════════════════
    print("   📊 Construction des KPIs...")

    ajouter_titre_section(doc, "Synthèse Executive", "1.")

    # Tableau KPIs — 4 indicateurs clés en cards colorées
    a = d["avancement"]
    k = d["kpis"]
    ecart = a["global_reel_pct"] - a["global_prevu_pct"]
    signe = "+" if ecart >= 0 else ""

    tbl_kpi = doc.add_table(rows=2, cols=4)
    tbl_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_kpi.style = "Table Grid"

    entetes_kpi = ["Avancement réel", "Mètres posés", "Conformité soudage", "Incidents sécurité"]
    valeurs_kpi = [
        f"{a['global_reel_pct']}%",
        f"{k['ml_poses']} ml",
        f"{k['conformite_soudage_pct']}%",
        f"{k['incidents']}",
    ]
    sous_kpi = [
        f"Prévu {a['global_prevu_pct']}% · Écart {signe}{ecart}%",
        f"/ {k['ml_total']} ml total",
        f"{k['joints_soudes']} joints contrôlés",
        f"{k['quasi_accidents']} quasi-accident",
    ]
    couleurs_kpi_val = [
        GPS_ORANGE if ecart >= 0 else ROUGE,
        GPS_ORANGE,
        VERT,
        VERT,
    ]

    for col_i, (en, val, sous, coul) in enumerate(
            zip(entetes_kpi, valeurs_kpi, sous_kpi, couleurs_kpi_val)):
        # Ligne d'entête (fond bleu GPS)
        c_hdr = tbl_kpi.cell(0, col_i)
        set_cell_bg(c_hdr, "1A3C6E")
        c_hdr.paragraphs[0].clear()
        p = c_hdr.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(en)
        r.bold = True; r.font.size = Pt(9); r.font.name = "Arial"
        r.font.color.rgb = GPS_BLANC

        # Ligne valeur (fond bleu clair)
        c_val = tbl_kpi.cell(1, col_i)
        set_cell_bg(c_val, "EBF2FA")
        c_val.paragraphs[0].clear()
        pv = c_val.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rv = pv.add_run(val)
        rv.bold = True; rv.font.size = Pt(20); rv.font.name = "Arial"
        rv.font.color.rgb = coul
        # Sous-titre
        ps = c_val.add_paragraph()
        ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rs = ps.add_run(sous)
        rs.font.size = Pt(8); rs.font.name = "Arial"
        rs.font.color.rgb = GPS_GRIS

    doc.add_paragraph()  # espace

    # Texte de la synthèse rédigé par Claude
    ajouter_paragraphe(doc, synthese, taille=10, espace_avant=6, espace_apres=10)

    # ══════════════════════════════════════════════════════════
    # SECTION 2 — AVANCEMENT DES TRAVAUX
    # ══════════════════════════════════════════════════════════
    print("   📋 Construction du tableau d'avancement...")

    ajouter_titre_section(doc, "Avancement des Travaux par Lot", "2.")

    # Tableau des lots (6 colonnes)
    tbl_lots = doc.add_table(rows=1 + len(a["lots"]), cols=6)
    tbl_lots.style = "Table Grid"
    tbl_lots.alignment = WD_TABLE_ALIGNMENT.CENTER

    # En-tête du tableau
    en_tetes = ["Lot de travaux", "Prévu %", "Réel %", "Écart", "Statut", "Observations"]
    larg_cols = [Cm(6), Cm(1.8), Cm(1.8), Cm(1.6), Cm(2.2), Cm(3.8)]
    for ci, (en, larg) in enumerate(zip(en_tetes, larg_cols)):
        c = tbl_lots.cell(0, ci)
        set_cell_bg(c, "1A3C6E")
        c.width = larg
        ajouter_texte_cellule(c, en, gras=True, taille=9,
                               couleur=GPS_BLANC, centrer=(ci > 0))

    # Lignes de données (une par lot)
    for ri, lot in enumerate(a["lots"], start=1):
        ligne = tbl_lots.rows[ri]
        bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
        ecart_lot = lot["reel_pct"] - lot["prevu_pct"]
        signe_lot = "+" if ecart_lot > 0 else ""
        coul_statut = couleur_statut(lot["statut"])
        coul_ecart = VERT if ecart_lot >= 0 else ROUGE

        for ci, larg in enumerate(larg_cols):
            c = ligne.cells[ci]
            set_cell_bg(c, bg)
            c.width = larg

        ajouter_texte_cellule(ligne.cells[0], lot["nom"], taille=9)
        ajouter_texte_cellule(ligne.cells[1], f"{lot['prevu_pct']}%",
                               taille=9, centrer=True)
        ajouter_texte_cellule(ligne.cells[2], f"{lot['reel_pct']}%",
                               taille=9, gras=True, couleur=coul_statut, centrer=True)
        ajouter_texte_cellule(ligne.cells[3], f"{signe_lot}{ecart_lot}%",
                               taille=9, gras=True, couleur=coul_ecart, centrer=True)
        ajouter_texte_cellule(ligne.cells[4], lot["statut"],
                               taille=9, gras=True, couleur=coul_statut, centrer=True)
        ajouter_texte_cellule(ligne.cells[5], lot["obs"], taille=8)

    # Analyse rédigée par Claude
    ajouter_paragraphe(doc, "Analyse :", taille=10, gras=True,
                        couleur=GPS_BLEU, espace_avant=10, espace_apres=2)
    ajouter_paragraphe(doc, analyse, taille=10, espace_apres=10)

    # ══════════════════════════════════════════════════════════
    # SECTION 3 — RESSOURCES
    # ══════════════════════════════════════════════════════════
    print("   👷 Construction de la section Ressources...")

    ajouter_titre_section(doc, "Ressources", "3.")

    r_data = d["ressources"]
    tbl_res = doc.add_table(rows=1, cols=2)
    tbl_res.style = "Table Grid"
    c_eff = tbl_res.cell(0, 0)
    c_mat = tbl_res.cell(0, 1)

    # Colonne effectifs
    set_cell_bg(c_eff, "F8FAFC")
    c_eff.paragraphs[0].clear()
    p_eff = c_eff.paragraphs[0]
    r_t = p_eff.add_run("EFFECTIFS")
    r_t.bold = True; r_t.font.size = Pt(9); r_t.font.name = "Arial"
    r_t.font.color.rgb = GPS_BLEU
    p2 = c_eff.add_paragraph()
    r_p = p2.add_run(f"Prévu : {r_data['effectif_prevu']} personnes")
    r_p.font.size = Pt(9); r_p.font.name = "Arial"
    p3 = c_eff.add_paragraph()
    r_pr = p3.add_run(f"Présent : {r_data['effectif_present']} personnes")
    r_pr.bold = True; r_pr.font.size = Pt(10); r_pr.font.name = "Arial"
    r_pr.font.color.rgb = GPS_BLEU

    # Colonne matériel
    set_cell_bg(c_mat, "F8FAFC")
    c_mat.paragraphs[0].clear()
    p_mat = c_mat.paragraphs[0]
    r_mt = p_mat.add_run("MATÉRIEL")
    r_mt.bold = True; r_mt.font.size = Pt(9); r_mt.font.name = "Arial"
    r_mt.font.color.rgb = GPS_BLEU
    for mat in r_data["materiel_actif"]:
        pm = c_mat.add_paragraph()
        rm = pm.add_run(f"✓ {mat}")
        rm.font.size = Pt(9); rm.font.name = "Arial"; rm.font.color.rgb = VERT
    for hs in r_data["materiel_hs"]:
        ph = c_mat.add_paragraph()
        rh = ph.add_run(f"✗ {hs}")
        rh.font.size = Pt(9); rh.font.name = "Arial"; rh.font.color.rgb = ROUGE

    # ══════════════════════════════════════════════════════════
    # SECTION 4 — QHSE
    # ══════════════════════════════════════════════════════════
    print("   🦺 Construction de la section QHSE...")

    ajouter_titre_section(doc, "Qualité – Hygiène – Sécurité – Environnement", "4.")

    q = d["qhse"]
    tbl_q = doc.add_table(rows=1, cols=2)
    tbl_q.style = "Table Grid"
    c_inc = tbl_q.cell(0, 0)
    c_act = tbl_q.cell(0, 1)

    set_cell_bg(c_inc, "F0FDF4")
    c_inc.paragraphs[0].clear()
    pi = c_inc.paragraphs[0]
    ri = pi.add_run("BILAN SÉCURITÉ")
    ri.bold = True; ri.font.size = Pt(9); ri.font.name = "Arial"; ri.font.color.rgb = VERT
    p_inc = c_inc.add_paragraph()
    r_inc = p_inc.add_run(f"Incidents : {'Aucun ✓' if not q['incidents'] else str(len(q['incidents']))}")
    r_inc.font.size = Pt(10); r_inc.bold = True; r_inc.font.name = "Arial"
    r_inc.font.color.rgb = VERT
    for qa in q["quasi_accidents"]:
        pqa = c_inc.add_paragraph()
        rqa = pqa.add_run(f"⚠ {qa}")
        rqa.font.size = Pt(9); rqa.font.name = "Arial"; rqa.font.color.rgb = ORANGE_ST
    p_epi = c_inc.add_paragraph()
    r_epi = p_epi.add_run(f"Conformité EPI : {q['epi_pct']}% ✓")
    r_epi.font.size = Pt(9); r_epi.font.name = "Arial"; r_epi.font.color.rgb = VERT

    set_cell_bg(c_act, "F8FAFC")
    c_act.paragraphs[0].clear()
    pa = c_act.paragraphs[0]
    ra = pa.add_run("ACTIONS CORRECTIVES")
    ra.bold = True; ra.font.size = Pt(9); ra.font.name = "Arial"; ra.font.color.rgb = GPS_BLEU
    for i_a, action in enumerate(q["actions"], 1):
        pac = c_act.add_paragraph()
        rac = pac.add_run(f"{i_a}. {action}")
        rac.font.size = Pt(9); rac.font.name = "Arial"

    # ══════════════════════════════════════════════════════════
    # SECTION 5 — RISQUES & RECOMMANDATIONS
    # ══════════════════════════════════════════════════════════
    print("   ⚠️  Construction des risques et recommandations...")

    ajouter_titre_section(doc, "Risques & Recommandations (Analyse IA)", "5.")

    tbl_risk = doc.add_table(rows=1 + len(risques), cols=2)
    tbl_risk.style = "Table Grid"
    set_cell_bg(tbl_risk.cell(0, 0), "1A3C6E")
    set_cell_bg(tbl_risk.cell(0, 1), "1A3C6E")
    ajouter_texte_cellule(tbl_risk.cell(0, 0), "Risque identifié",
                           gras=True, taille=9, couleur=GPS_BLANC)
    ajouter_texte_cellule(tbl_risk.cell(0, 1), "Recommandation",
                           gras=True, taille=9, couleur=GPS_BLANC)

    for ri_i, risk in enumerate(risques, start=1):
        bg = "FEF3C7" if ri_i % 2 == 1 else "FFFBEB"
        c_r = tbl_risk.cell(ri_i, 0)
        c_rec = tbl_risk.cell(ri_i, 1)
        set_cell_bg(c_r, bg)
        set_cell_bg(c_rec, "F8FAFC")
        ajouter_texte_cellule(c_r, risk["risque"], taille=9, couleur=ORANGE_ST)
        ajouter_texte_cellule(c_rec, risk["recommandation"], taille=9)

    # ══════════════════════════════════════════════════════════
    # SECTION 6 — ACTIONS SEMAINE SUIVANTE + SIGNATURE
    # ══════════════════════════════════════════════════════════
    print("   ✅ Construction des actions et de la signature...")

    ajouter_titre_section(doc,
        f"Points d'Attention & Actions Semaine {d['rapport']['semaine'] + 1}", "6.")

    for pt in d["points_attention"]:
        ajouter_paragraphe(doc, f"▸  {pt}", taille=9,
                            couleur=ORANGE_ST, espace_apres=3)

    ajouter_paragraphe(doc, f"Actions à mener — Semaine {d['rapport']['semaine'] + 1} :",
                        taille=10, gras=True, couleur=GPS_BLEU, espace_avant=8)
    for i_s, action in enumerate(d["actions_s7"], 1):
        ajouter_paragraphe(doc, f"{i_s}.  {action}", taille=9, espace_apres=3)

    # Ligne de séparation avant signature
    doc.add_paragraph()
    para_sep = doc.add_paragraph()
    pPr2 = para_sep._p.get_or_add_pPr()
    pBdr2 = OxmlElement('w:pBdr')
    bot2 = OxmlElement('w:bottom')
    bot2.set(qn('w:val'), 'single')
    bot2.set(qn('w:sz'), '6')
    bot2.set(qn('w:space'), '1')
    bot2.set(qn('w:color'), '1A3C6E')
    pBdr2.append(bot2)
    pPr2.append(pBdr2)

    # Bloc de signature
    tbl_sig = doc.add_table(rows=1, cols=2)
    c_red = tbl_sig.cell(0, 0)
    c_vis = tbl_sig.cell(0, 1)
    for c_sig in [c_red, c_vis]:
        c_sig.paragraphs[0].clear()

    ajouter_texte_cellule(c_red, "Rédacteur", gras=True, taille=9, couleur=GPS_BLEU)
    c_red.add_paragraph().add_run(d["rapport"]["redacteur"]).font.size = Pt(9)
    c_red.add_paragraph().add_run(d["rapport"]["date"]).font.size = Pt(8)

    ajouter_texte_cellule(c_vis, "Responsable Technique / Visa", gras=True,
                           taille=9, couleur=GPS_BLEU)
    c_vis.add_paragraph().add_run(" ").font.size = Pt(9)
    c_vis.add_paragraph().add_run("_" * 35).font.size = Pt(9)

    # ── Sauvegarde du fichier ────────────────────────────────
    doc.save(fichier_sortie)
    print(f"\n✅ Rapport sauvegardé : {fichier_sortie}")


# ════════════════════════════════════════════════════════════════
# SECTION 5 — PROGRAMME PRINCIPAL
# ════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  🏗️  RapportAI — Global Pipeline Services")
    print("  Abidjan, Côte d'Ivoire")
    print("=" * 60)

    # ── Récupération de la clé API ──────────────────────────
    # La clé API est le "mot de passe" pour utiliser Claude.
    # On la cherche dans les variables d'environnement (plus sécurisé
    # que de l'écrire dans le code), sinon on la demande à l'utilisateur.

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("\n🔑 CLÉ API ANTHROPIC REQUISE")
        print("   Ta clé se trouve sur : https://console.anthropic.com")
        print("   Elle commence par 'sk-ant-...'")
        api_key = input("\n   Colle ta clé ici et appuie sur Entrée : ").strip()

    if not api_key:
        print("❌ Aucune clé fournie. Arrêt.")
        sys.exit(1)

    # ── Chargement des données ──────────────────────────────
    print("\n📋 Chargement des données du chantier...")
    donnees = obtenir_donnees_chantier()
    chantier_nom = donnees["chantier"]["nom"]
    print(f"   Chantier : {chantier_nom}")
    print(f"   Semaine  : {donnees['rapport']['semaine']}")

    # ── Appels à Claude (génération des textes) ─────────────
    print("\n🤖 Génération des textes par Claude IA...")
    try:
        synthese  = generer_synthese(api_key, donnees)
        analyse   = generer_analyse_avancement(api_key, donnees)
        risques   = generer_risques(api_key, donnees)
        print("   ✓ Tous les textes ont été générés avec succès")
    except anthropic.AuthenticationError:
        print("❌ Clé API invalide. Vérifie ta clé sur https://console.anthropic.com")
        sys.exit(1)
    except Exception as e:
        print(f"❌ Erreur lors de l'appel à Claude : {e}")
        sys.exit(1)

    # ── Génération du document Word ─────────────────────────
    print("\n📄 Génération du rapport Word...")
    semaine = donnees["rapport"]["semaine"]
    date_str = donnees["rapport"]["date"].replace("/", "-")
    nom_fichier = f"../rapports/Rapport_GPS_S{semaine}_{date_str}.docx"

    generer_document(donnees, synthese, analyse, risques, nom_fichier)

    taille_ko = os.path.getsize(nom_fichier) // 1024
    print(f"   Taille : {taille_ko} Ko")
    print(f"\n{'=' * 60}")
    print(f"  🎉 RAPPORT GÉNÉRÉ AVEC SUCCÈS !")
    print(f"  📁 Fichier : {nom_fichier}")
    print(f"  ➜  Ouvre ce fichier avec Microsoft Word")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
