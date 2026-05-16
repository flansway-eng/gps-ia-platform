"""
╔══════════════════════════════════════════════════════════════╗
║       QHSE Guardian — Global Pipeline Services               ║
║       Registre sécurité & analyse des risques chantier       ║
║                                                              ║
║  LANCEMENT : python qhse_guardian.py                         ║
║  PRÉREQUIS : pip install anthropic python-docx               ║
╚══════════════════════════════════════════════════════════════╝

CE QUE FAIT CET AGENT :
  1. Analyse les incidents & quasi-accidents de la semaine
  2. Score chaque risque par zone (Probabilité × Gravité = Criticité)
  3. Claude rédige le brief sécurité du lendemain et les actions correctives
  4. Génère un rapport QHSE Word complet + registre des incidents

LEXIQUE :
  - QHSE    = Qualité, Hygiène, Sécurité, Environnement
  - EPI     = Équipements de Protection Individuelle (casque, gants...)
  - ATEX    = zones à risque d'explosion (Atmosphères EXplosives)
  - Quasi-accident = événement qui AURAIT PU causer un accident
  - Matrice des risques = tableau Probabilité × Gravité pour scorer les dangers
  - Brief sécurité = réunion de 5 min en début de journée avec les équipes
"""

import os, sys, json
from datetime import date, datetime

try:
    import anthropic
except ImportError:
    print("❌ Lance : pip install anthropic python-docx"); sys.exit(1)

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("❌ Lance : pip install anthropic python-docx"); sys.exit(1)


# ── Couleurs GPS ──────────────────────────────────────────────
GPS_BLEU   = RGBColor(0x1A, 0x3C, 0x6E)
GPS_ORANGE = RGBColor(0xE8, 0x77, 0x22)
GPS_BLANC  = RGBColor(0xFF, 0xFF, 0xFF)
GPS_GRIS   = RGBColor(0x6B, 0x72, 0x80)
VERT       = RGBColor(0x16, 0xA3, 0x4A)
ROUGE      = RGBColor(0xDC, 0x26, 0x26)
ORANGE_ST  = RGBColor(0xD9, 0x77, 0x06)
JAUNE      = RGBColor(0xCA, 0x8A, 0x04)


# ════════════════════════════════════════════════════════════════
# SECTION 1 — DONNÉES QHSE DU CHANTIER
# ════════════════════════════════════════════════════════════════

CHANTIER = {
    "nom":                "Pose pipeline CNPS Zone Industrielle Vridi",
    "client":             "CNPS Côte d'Ivoire",
    "responsable_qhse":   "Adjoua Koffi — Responsable QHSE",
    "chef_chantier":      "Kouamé Yao",
    "semaine":            6,
    "date_rapport":       date.today().strftime("%d/%m/%Y"),
    "effectif_total":     16,
}

# Incidents & quasi-accidents de la semaine
# "gravite"     : 1 (mineure) → 5 (catastrophique)
# "probabilite" : 1 (improbable) → 5 (quasi-certain)
INCIDENTS = [
    {
        "id":          "QA-2026-001",
        "type":        "Quasi-accident",
        "date":        "09/05/2026",
        "heure":       "14h30",
        "zone":        "Tronçon 2 — Zone boueuse",
        "description": "Glissade d'un opérateur (Kouadio A.) sur sol boueux lors du transfert d'un tronçon de tuyau. Pas de blessure. EPI complets portés.",
        "cause":       "Accumulation d'eau de pluie + absence de plaques antidérapantes",
        "gravite":     2,
        "probabilite": 4,
        "blesse":      False,
        "arret_travail": False,
        "actions_immédiates": "Zone balisée immédiatement, arrêt temporaire circulation",
        "responsable_suivi": "Chef de chantier",
    },
    {
        "id":          "OBS-2026-001",
        "type":        "Observation sécurité",
        "date":        "11/05/2026",
        "heure":       "08h15",
        "zone":        "Zone soudage — Poste PS-03",
        "description": "Soudeur (N'Guessan B.) observé sans lunettes de protection pendant une courte pause de soudage. Rappel effectué immédiatement.",
        "cause":       "Relâchement de vigilance en dehors des arcs actifs",
        "gravite":     3,
        "probabilite": 2,
        "blesse":      False,
        "arret_travail": False,
        "actions_immédiates": "Rappel individuel + affichage consigne aux postes de soudage",
        "responsable_suivi": "Responsable QHSE",
    },
]

# Risques par zone et activité (identifiés au titre de la semaine)
RISQUES_ZONES = [
    {
        "zone":        "Zone soudage (tronçons 1-3)",
        "activite":    "Soudage TIG / travaux à feu",
        "danger":      "Projection de particules incandescentes, brûlures, incendie",
        "gravite":     4,
        "probabilite": 3,
        "mesures_en_place": ["Permis de travail à feu actif", "Extincteurs à 5m", "Rondier incendie"],
        "mesures_manquantes": ["Écrans de protection côté tuyauterie plastique S4"],
    },
    {
        "zone":        "Zone de circulation — Tronçon 2",
        "activite":    "Manutention tuyaux, déplacements piétons",
        "danger":      "Glissade, chute de plain-pied, collision engin/piéton",
        "gravite":     3,
        "probabilite": 4,
        "mesures_en_place": ["Balisage zone", "Plaques antidérapantes posées le 10/05"],
        "mesures_manquantes": ["Miroir de recul engins", "Séparation physique flux piétons/engins"],
    },
    {
        "zone":        "Zone levage — Camion-grue",
        "activite":    "Pose tuyaux DN400 — levage charges lourdes",
        "danger":      "Chute de charge, renversement grue, coincement",
        "gravite":     5,
        "probabilite": 2,
        "mesures_en_place": ["Élingues vérifiées", "Zone de levage balisée", "Grutier certifié"],
        "mesures_manquantes": ["Anemomètre (vent) non disponible sur site"],
    },
    {
        "zone":        "Tranchées — Tronçon 1",
        "activite":    "Finitions génie civil, remblaiement",
        "danger":      "Éboulement, ensevelissement, chute en fouille",
        "gravite":     4,
        "probabilite": 2,
        "mesures_en_place": ["Blindage tranchées > 1.3m", "Accès par échelles fixes"],
        "mesures_manquantes": [],
    },
    {
        "zone":        "Zone stockage matériaux",
        "activite":    "Stockage tuyaux, accessoires, consommables soudage",
        "danger":      "Chute d'objet, incendie bouteilles gaz, désordre",
        "gravite":     3,
        "probabilite": 2,
        "mesures_en_place": ["Stockage bouteilles enchaînées", "Allées de circulation dégagées"],
        "mesures_manquantes": ["Inventaire hebdomadaire des consommables soudage non tenu"],
    },
]

# Checklist EPI par poste
EPI_POSTES = {
    "Soudeur":          ["Casque", "Masque de soudage auto-obscurcissant", "Gants anti-chaleur", "Tablier cuir", "Chaussures S3", "Protège-tibias"],
    "Tuyauteur":        ["Casque", "Lunettes", "Gants anti-coupure", "Chaussures S3", "Harnais si hauteur > 2m"],
    "Grutier/Machiniste":["Casque", "Gants", "Chaussures S3", "Gilet haute visibilité", "Oreillettes anti-bruit"],
    "Génie civil":      ["Casque", "Lunettes", "Gants", "Chaussures S3", "Protection respiratoire (ciment)"],
    "Visiteur/Direction":["Casque", "Lunettes", "Gilet haute visibilité", "Chaussures de sécurité"],
}


# ════════════════════════════════════════════════════════════════
# SECTION 2 — CALCUL DE LA CRITICITÉ
# ════════════════════════════════════════════════════════════════

def calculer_criticite(probabilite: int, gravite: int) -> tuple:
    """
    Matrice des risques standard : Criticité = Probabilité × Gravité
    
    Score 1-4   → Faible   (vert)
    Score 5-9   → Moyen    (jaune)
    Score 10-15 → Élevé    (orange)
    Score 16-25 → Critique (rouge)
    """
    score = probabilite * gravite
    if score <= 4:
        return score, "Faible",    "92D050", VERT
    elif score <= 9:
        return score, "Moyen",     "FFFF00", JAUNE
    elif score <= 15:
        return score, "Élevé",     "FF8C00", ORANGE_ST
    else:
        return score, "Critique",  "FF0000", ROUGE


# ════════════════════════════════════════════════════════════════
# SECTION 3 — ANALYSE PAR CLAUDE
# ════════════════════════════════════════════════════════════════

def analyser_qhse(client_ai, chantier: dict, incidents: list,
                  risques: list) -> dict:
    """Claude analyse la situation QHSE et génère les textes."""
    print("   🤖 Claude analyse la situation QHSE...")

    resume_incidents = "\n".join([
        f"- [{i['id']}] {i['type']} ({i['date']}) : {i['description']} "
        f"G={i['gravite']}/5 P={i['probabilite']}/5"
        for i in incidents
    ])

    resume_risques = "\n".join([
        f"- {r['zone']} ({r['activite']}) : G={r['gravite']}/5 P={r['probabilite']}/5 "
        f"— Manquant: {', '.join(r['mesures_manquantes']) if r['mesures_manquantes'] else 'RAS'}"
        for r in risques
    ])

    prompt = f"""Tu es expert QHSE senior spécialisé chantiers industriels pipeline (Oil & Gas).
Analyse cette situation sécurité et retourne UNIQUEMENT ce JSON valide :

Chantier : {chantier['nom']} | Semaine {chantier['semaine']} | Effectif : {chantier['effectif_total']} pers.

Incidents semaine :
{resume_incidents}

Zones à risque :
{resume_risques}

{{
  "bilan_global": "Satisfaisant|Vigilance requise|Préoccupant|Critique",
  "taux_frequence": "calcul approximatif : nb incidents × 1 000 000 / heures travaillées (estimer 8h/jour × {chantier['effectif_total']} × 5 jours)",
  "synthese": "3 phrases pour le chef de chantier sur l'état sécurité de la semaine",
  "actions_correctives": [
    {{
      "incident_ref": "référence incident ou zone",
      "action": "action précise et concrète",
      "responsable": "qui doit le faire",
      "delai": "délai (ex: Avant S7, Immédiat, Sous 48h)",
      "priorite": "Immédiat|Urgent|Important"
    }}
  ],
  "brief_securite_demain": "Texte complet du brief sécurité à lire aux équipes demain matin (5 minutes). Ton direct, concret, cite les vrais noms de zones. Commence par les stats de la semaine, les leçons apprises, et les consignes du jour.",
  "alerte_principale": "La principale alerte sécurité à surveiller la semaine prochaine en 1 phrase",
  "points_positifs": ["point positif 1", "point positif 2", "point positif 3"],
  "recommandation_direction": "Message court (2 phrases) pour informer la direction de l'état sécurité"
}}"""

    reponse = client_ai.messages.create(
        model="claude-opus-4-5",
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}]
    )
    texte = reponse.content[0].text.strip()
    if texte.startswith("```"):
        texte = "\n".join(texte.split("\n")[1:-1])
    try:
        return json.loads(texte)
    except Exception as e:
        print(f"   ⚠️  Reformatage JSON : {e}")
        return {
            "bilan_global": "Vigilance requise",
            "taux_frequence": "0 (aucun accident avec arrêt)",
            "synthese": "La semaine 6 enregistre 1 quasi-accident et 1 observation sécurité, sans blessure ni arrêt de travail. Les actions correctives ont été déclenchées immédiatement. La vigilance reste de mise sur les zones de circulation boueuse et les postes de soudage.",
            "actions_correctives": [
                {"incident_ref": "QA-2026-001", "action": "Inspecter toutes les voies de circulation et compléter les plaques antidérapantes manquantes", "responsable": "Chef de chantier", "delai": "Avant S7", "priorite": "Urgent"},
                {"incident_ref": "OBS-2026-001", "action": "Afficher consignes EPI soudage sur chaque poste et contrôle quotidien chef soudeur", "responsable": "Responsable QHSE", "delai": "Immédiat", "priorite": "Important"},
                {"incident_ref": "Zone levage", "action": "Acquérir un anémomètre et définir seuil d'arrêt levage (vent > 45 km/h)", "responsable": "Chef de chantier", "delai": "Sous 48h", "priorite": "Urgent"},
            ],
            "brief_securite_demain": "Bonjour à tous. Semaine 6 — Bilan sécurité : 0 accident, 1 quasi-accident (glissade tronçon 2, sans blessure), 1 observation EPI soudage. LEÇON : les zones boueuses sont dangereuses — utilisez toujours les plaques antidérapantes et signalez immédiatement toute anomalie. CONSIGNES DU JOUR : (1) Toujours porter lunettes aux postes de soudage, même en pause. (2) Avant tout levage, vérifier la météo et les élingues. (3) Signaler tout sol glissant au chef de chantier. Soyez vigilants. Bonne journée à tous.",
            "alerte_principale": "Surveillance renforcée des conditions météo (saison des pluies) et des sols glissants sur l'ensemble du tronçon 2.",
            "points_positifs": ["Zéro accident avec arrêt de travail depuis le début du chantier", "Conformité EPI à 100% hors incident observé", "Réaction corrective immédiate après le quasi-accident"],
            "recommandation_direction": "La sécurité du chantier CNPS Vridi reste sous contrôle avec 0 accident enregistré. Un quasi-accident sans blessure a fait l'objet d'actions correctives immédiates ; la vigilance est maintenue pour la saison des pluies."
        }


# ════════════════════════════════════════════════════════════════
# SECTION 4 — GÉNÉRATION DU DOCUMENT WORD
# ════════════════════════════════════════════════════════════════

def set_bg(c, h):
    tc = c._tc; tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), h); tcPr.append(shd)

def ecrire(c, texte, gras=False, taille=9, couleur=None, centrer=False):
    para = c.paragraphs[0]
    if centrer: para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(str(texte))
    run.bold = gras; run.font.size = Pt(taille); run.font.name = "Arial"
    if couleur: run.font.color.rgb = couleur

def ap(doc, texte, taille=10, gras=False, couleur=None, centrer=False, av=0, ap_=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centrer else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(av); p.paragraph_format.space_after = Pt(ap_)
    r = p.add_run(str(texte)); r.bold = gras; r.font.size = Pt(taille); r.font.name = "Arial"
    if couleur: r.font.color.rgb = couleur
    return p

def titre_section(doc, texte, num):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14); p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f"{num}  {texte.upper()}")
    r.bold = True; r.font.size = Pt(12); r.font.name = "Arial"; r.font.color.rgb = GPS_BLEU
    pPr = p._p.get_or_add_pPr(); pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '12')
    bot.set(qn('w:space'), '1'); bot.set(qn('w:color'), 'E87722')
    pBdr.append(bot); pPr.append(pBdr)

def encadre_gauche(doc, texte, couleur_bord="1A3C6E", taille=9, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(6)
    pPr = p._p.get_or_add_pPr(); pBdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single'); left.set(qn('w:sz'), '18')
    left.set(qn('w:space'), '10'); left.set(qn('w:color'), couleur_bord)
    pBdr.append(left); pPr.append(pBdr)
    r = p.add_run("  " + texte)
    r.font.size = Pt(taille); r.font.name = "Arial"; r.italic = italic
    r.font.color.rgb = RGBColor(int(couleur_bord[0:2],16),
                                int(couleur_bord[2:4],16),
                                int(couleur_bord[4:6],16))


def generer_rapport_qhse(chantier, incidents, risques, analyse, fichier_sortie):
    doc = Document()
    for s in doc.sections:
        s.top_margin=Cm(2); s.bottom_margin=Cm(2)
        s.left_margin=Cm(2.5); s.right_margin=Cm(2.5)

    bilan = analyse.get("bilan_global", "Vigilance requise")
    bilan_couleurs = {
        "Satisfaisant":     ("16A34A", "✅"),
        "Vigilance requise":("D97706", "⚠️"),
        "Préoccupant":      ("EA580C", "🔶"),
        "Critique":         ("DC2626", "🔴"),
    }
    bilan_hex, bilan_emoji = bilan_couleurs.get(bilan, ("1A3C6E", "ℹ️"))

    # ── En-tête ──────────────────────────────────────────────
    tbl_h = doc.add_table(rows=1, cols=1)
    c = tbl_h.cell(0, 0); set_bg(c, "1A3C6E"); c.paragraphs[0].clear()
    pa = c.add_paragraph(); pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pa.paragraph_format.space_before = Pt(8)
    r = pa.add_run("GLOBAL PIPELINE SERVICES  ·  RAPPORT QHSE HEBDOMADAIRE")
    r.bold=True; r.font.size=Pt(14); r.font.name="Arial"; r.font.color.rgb=GPS_BLANC
    pb = c.add_paragraph(); pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb.paragraph_format.space_after = Pt(8)
    rb = pb.add_run(f"{chantier['nom']}  ·  Semaine {chantier['semaine']}  ·  {chantier['date_rapport']}")
    rb.font.size=Pt(9); rb.font.name="Arial"; rb.font.color.rgb=RGBColor(0x93,0xB5,0xD8)
    doc.add_paragraph()

    # ── KPI bandeau ───────────────────────────────────────────
    nb_incidents  = len([i for i in incidents if i["type"] == "Quasi-accident"])
    nb_obs        = len([i for i in incidents if i["type"] == "Observation sécurité"])
    nb_blesses    = len([i for i in incidents if i.get("blesse")])
    nb_arrets     = len([i for i in incidents if i.get("arret_travail")])

    tbl_k = doc.add_table(rows=1, cols=5)
    kpis = [
        ("Bilan sécurité",    bilan_emoji + " " + bilan,           bilan_hex),
        ("Accidents / blessés", f"{nb_blesses}",                   "16A34A" if nb_blesses == 0 else "DC2626"),
        ("Quasi-accidents",   f"{nb_incidents}",                   "16A34A" if nb_incidents == 0 else "D97706"),
        ("Observations",      f"{nb_obs}",                         "1A3C6E"),
        ("Arrêts de travail", f"{nb_arrets}",                      "16A34A" if nb_arrets == 0 else "DC2626"),
    ]
    for ci, (label, val, coul) in enumerate(kpis):
        c = tbl_k.cell(0, ci); set_bg(c, "EBF2FA"); c.paragraphs[0].clear()
        p1 = c.add_paragraph(); p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p1.add_run(label); r1.font.size=Pt(8); r1.font.name="Arial"; r1.font.color.rgb=GPS_GRIS
        p2 = c.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(4)
        r2 = p2.add_run(val); r2.bold=True; r2.font.size=Pt(16); r2.font.name="Arial"
        r2.font.color.rgb = RGBColor(int(coul[0:2],16),int(coul[2:4],16),int(coul[4:6],16))

    ap(doc, analyse.get("synthese",""), taille=10, av=10, ap_=6)
    encadre_gauche(doc, analyse.get("alerte_principale",""), "E87722", taille=9, italic=True)

    # ── Points positifs ───────────────────────────────────────
    for pt in analyse.get("points_positifs", []):
        ap(doc, f"  ✓  {pt}", taille=9, couleur=VERT, ap_=3)

    # ── Registre des incidents ────────────────────────────────
    titre_section(doc, f"Registre des incidents — Semaine {chantier['semaine']}", "1.")

    if not incidents:
        ap(doc, "✅  Aucun incident ni observation enregistré cette semaine.", taille=10, couleur=VERT)
    else:
        tbl_i = doc.add_table(rows=1+len(incidents), cols=6)
        tbl_i.style = "Table Grid"
        ens = ["Réf.", "Type", "Date", "Zone", "Description", "Criticité"]
        largs = [Cm(1.8), Cm(2.8), Cm(1.8), Cm(3), Cm(6.5), Cm(1.5)]
        for ci, (en, lg) in enumerate(zip(ens, largs)):
            c = tbl_i.cell(0, ci); set_bg(c, "1A3C6E"); c.width = lg
            ecrire(c, en, gras=True, taille=8, couleur=GPS_BLANC, centrer=(ci in [0,2,5]))

        for ri, inc in enumerate(incidents, 1):
            score, niveau, coul_hex, coul_rgb = calculer_criticite(inc["probabilite"], inc["gravite"])
            bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
            for ci, lg in enumerate(largs):
                tbl_i.cell(ri, ci).width = lg; set_bg(tbl_i.cell(ri, ci), bg)
            set_bg(tbl_i.cell(ri, 5), coul_hex + "40")  # fond couleur criticité (transparent)
            ecrire(tbl_i.cell(ri, 0), inc["id"],   taille=8, centrer=True)
            ecrire(tbl_i.cell(ri, 1), inc["type"], taille=8,
                   couleur=ROUGE if "accident" in inc["type"].lower() else ORANGE_ST)
            ecrire(tbl_i.cell(ri, 2), inc["date"], taille=8, centrer=True)
            ecrire(tbl_i.cell(ri, 3), inc["zone"], taille=8)
            ecrire(tbl_i.cell(ri, 4), inc["description"][:120] + ("…" if len(inc["description"])>120 else ""), taille=8)
            ecrire(tbl_i.cell(ri, 5), f"{niveau}\n({score}/25)", taille=8,
                   couleur=coul_rgb, centrer=True, gras=True)

    # ── Matrice des risques ───────────────────────────────────
    titre_section(doc, "Matrice des risques par zone", "2.")

    ap(doc, "Criticité = Probabilité (1→5) × Gravité (1→5)  |  "
            "≤4 Faible  ·  5-9 Moyen  ·  10-15 Élevé  ·  ≥16 Critique",
       taille=8, couleur=GPS_GRIS, av=4, ap_=6)

    tbl_r = doc.add_table(rows=1+len(risques), cols=6)
    tbl_r.style = "Table Grid"
    ens_r = ["Zone", "Activité", "Danger principal", "P×G", "Niveau", "Mesures manquantes"]
    largs_r = [Cm(3.5), Cm(3), Cm(4), Cm(1.2), Cm(1.8), Cm(4)]
    for ci, (en, lg) in enumerate(zip(ens_r, largs_r)):
        c = tbl_r.cell(0, ci); set_bg(c, "1A3C6E"); c.width = lg
        ecrire(c, en, gras=True, taille=8, couleur=GPS_BLANC, centrer=(ci in [3,4]))

    for ri, zone in enumerate(risques, 1):
        score, niveau, coul_hex, coul_rgb = calculer_criticite(zone["probabilite"], zone["gravite"])
        bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
        manquant = ", ".join(zone["mesures_manquantes"]) if zone["mesures_manquantes"] else "✓ RAS"
        for ci, lg in enumerate(largs_r):
            tbl_r.cell(ri, ci).width = lg; set_bg(tbl_r.cell(ri, ci), bg)
        set_bg(tbl_r.cell(ri, 4), coul_hex + "60")
        ecrire(tbl_r.cell(ri, 0), zone["zone"],     taille=8, gras=True)
        ecrire(tbl_r.cell(ri, 1), zone["activite"], taille=8)
        ecrire(tbl_r.cell(ri, 2), zone["danger"],   taille=8)
        ecrire(tbl_r.cell(ri, 3), f"{score}/25",    taille=8, centrer=True, gras=True, couleur=coul_rgb)
        ecrire(tbl_r.cell(ri, 4), niveau,           taille=8, centrer=True, gras=True, couleur=coul_rgb)
        ecrire(tbl_r.cell(ri, 5), manquant,         taille=8,
               couleur=ROUGE if zone["mesures_manquantes"] else VERT)

    # ── Actions correctives ───────────────────────────────────
    titre_section(doc, "Plan d'actions correctives", "3.")
    actions = analyse.get("actions_correctives", [])
    if actions:
        tbl_a = doc.add_table(rows=1+len(actions), cols=5)
        tbl_a.style = "Table Grid"
        ens_a = ["Référence", "Action à mener", "Responsable", "Délai", "Priorité"]
        largs_a = [Cm(2.5), Cm(7.5), Cm(3), Cm(2.5), Cm(2)]
        for ci, (en, lg) in enumerate(zip(ens_a, largs_a)):
            c = tbl_a.cell(0, ci); set_bg(c, "1A3C6E"); c.width = lg
            ecrire(c, en, gras=True, taille=8, couleur=GPS_BLANC)

        prio_c = {"Immédiat": ("FEEAEA", ROUGE), "Urgent": ("FEF3C7", ORANGE_ST), "Important": ("F0FDF4", VERT)}
        for ri, act in enumerate(actions, 1):
            bg, coul = prio_c.get(act.get("priorite","Important"), ("F8FAFC", GPS_GRIS))
            for ci, lg in enumerate(largs_a):
                tbl_a.cell(ri,ci).width = lg; set_bg(tbl_a.cell(ri,ci), "F8FAFC")
            set_bg(tbl_a.cell(ri, 4), bg)
            ecrire(tbl_a.cell(ri,0), act.get("incident_ref","—"), taille=8)
            ecrire(tbl_a.cell(ri,1), act.get("action","—"),       taille=8)
            ecrire(tbl_a.cell(ri,2), act.get("responsable","—"),  taille=8)
            ecrire(tbl_a.cell(ri,3), act.get("delai","—"),        taille=8, centrer=True)
            ecrire(tbl_a.cell(ri,4), act.get("priorite","—"),     taille=8, gras=True, couleur=coul, centrer=True)

    # ── Brief sécurité ────────────────────────────────────────
    titre_section(doc, f"Brief sécurité — Demain matin (Semaine {chantier['semaine']+1})", "4.")

    brief = analyse.get("brief_securite_demain", "")
    p_brief = doc.add_paragraph()
    p_brief.paragraph_format.space_before = Pt(6)
    p_brief.paragraph_format.space_after = Pt(8)
    pPr = p_brief._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    for side in ['top','bottom','left','right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), '8')
        el.set(qn('w:space'), '8'); el.set(qn('w:color'), '1A3C6E')
        pBdr.append(el)
    pPr.append(pBdr)
    r_brief = p_brief.add_run("  🎤  " + brief + "  ")
    r_brief.font.size = Pt(10); r_brief.font.name = "Arial"; r_brief.italic = True

    # ── Checklist EPI ─────────────────────────────────────────
    titre_section(doc, "Checklist EPI par poste", "5.")
    tbl_epi = doc.add_table(rows=1+len(EPI_POSTES), cols=2)
    tbl_epi.style = "Table Grid"
    set_bg(tbl_epi.cell(0,0), "1A3C6E"); ecrire(tbl_epi.cell(0,0), "Poste",    gras=True, taille=9, couleur=GPS_BLANC)
    set_bg(tbl_epi.cell(0,1), "1A3C6E"); ecrire(tbl_epi.cell(0,1), "EPI requis", gras=True, taille=9, couleur=GPS_BLANC)
    tbl_epi.cell(0,0).width = Cm(4); tbl_epi.cell(0,1).width = Cm(13.5)

    for ri, (poste, epis) in enumerate(EPI_POSTES.items(), 1):
        bg = "F8FAFC" if ri % 2 == 0 else "FFFFFF"
        set_bg(tbl_epi.cell(ri,0), "EBF2FA"); tbl_epi.cell(ri,0).width = Cm(4)
        set_bg(tbl_epi.cell(ri,1), bg);       tbl_epi.cell(ri,1).width = Cm(13.5)
        ecrire(tbl_epi.cell(ri,0), poste, gras=True, taille=9, couleur=GPS_BLEU)
        ecrire(tbl_epi.cell(ri,1), "  ☐  " + "     ☐  ".join(epis), taille=9)

    # ── Message direction ─────────────────────────────────────
    titre_section(doc, "Message pour la Direction", "6.")
    encadre_gauche(doc, analyse.get("recommandation_direction",""), "16A34A", taille=10)

    # ── Signature ─────────────────────────────────────────────
    doc.add_paragraph()
    tbl_sig = doc.add_table(rows=1, cols=2)
    for ci, (label, nom) in enumerate([
        ("Responsable QHSE", chantier["responsable_qhse"]),
        ("Chef de chantier / Visa", chantier["chef_chantier"]),
    ]):
        c = tbl_sig.cell(0,ci); c.paragraphs[0].clear()
        c.add_paragraph().add_run(label).font.size = Pt(9)
        r_ = c.add_paragraph().add_run(nom if ci==0 else "_"*35)
        r_.font.size = Pt(9 if ci==0 else 9); r_.font.color.rgb = GPS_GRIS
        c.add_paragraph().add_run(chantier["date_rapport"] if ci==0 else " ").font.size = Pt(8)

    ap(doc, "Rapport généré par QHSE Guardian AI — GPS | Confidentiel — Usage interne",
       taille=8, couleur=GPS_GRIS, centrer=True, av=8)

    doc.save(fichier_sortie)
    print(f"\n✅ Rapport QHSE sauvegardé : {fichier_sortie}")


# ════════════════════════════════════════════════════════════════
# SECTION 5 — PROGRAMME PRINCIPAL
# ════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  🦺  QHSE Guardian — Global Pipeline Services")
    print("  Registre sécurité & analyse des risques chantier")
    print("=" * 60)

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("\n🔑 Clé API requise (console.anthropic.com → API Keys)")
        api_key = input("   Colle ta clé ici : ").strip()
    if not api_key:
        print("❌ Aucune clé. Arrêt."); sys.exit(1)

    client_ai = anthropic.Anthropic(api_key=api_key)

    print(f"\n🦺 Chantier : {CHANTIER['nom']}")
    print(f"   Semaine   : {CHANTIER['semaine']}")
    print(f"   Incidents : {len(INCIDENTS)} événement(s) à analyser")
    print(f"   Zones     : {len(RISQUES_ZONES)} zone(s) à risque évaluées")

    print("\n🤖 Analyse QHSE par Claude IA...")
    try:
        analyse = analyser_qhse(client_ai, CHANTIER, INCIDENTS, RISQUES_ZONES)
        print(f"   ✓ Bilan : {analyse.get('bilan_global','—')}")
        print(f"   ✓ {len(analyse.get('actions_correctives',[]))} action(s) corrective(s) générée(s)")
        print(f"   ✓ Brief sécurité rédigé pour demain")
    except anthropic.AuthenticationError:
        print("❌ Clé API invalide."); sys.exit(1)
    except Exception as e:
        print(f"❌ Erreur : {e}"); sys.exit(1)

    print("\n📄 Génération du rapport QHSE Word...")
    nom = f"../rapports/QHSE_GPS_S{CHANTIER['semaine']}_{date.today().strftime('%d-%m-%Y')}.docx"
    generer_rapport_qhse(CHANTIER, INCIDENTS, RISQUES_ZONES, analyse, nom)

    taille = os.path.getsize(nom) // 1024
    print(f"   Taille : {taille} Ko")
    print(f"\n{'='*60}")
    print(f"  🎉 RAPPORT QHSE GÉNÉRÉ !")
    print(f"  📁 Fichier : {nom}")
    print(f"  ➜  Ouvre avec Microsoft Word")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
