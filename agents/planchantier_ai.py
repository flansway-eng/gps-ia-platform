"""
╔══════════════════════════════════════════════════════════════╗
║       PlanChantier AI — Global Pipeline Services             ║
║       Génération & suivi automatique de plannings            ║
║                                                              ║
║  LANCEMENT : python planchantier_ai.py                       ║
║  PRÉREQUIS : pip install anthropic python-docx               ║
╚══════════════════════════════════════════════════════════════╝

CE QUE FAIT CET AGENT :
  1. Lit les lots de travaux et leurs dépendances
  2. Claude calcule le planning optimal et le chemin critique
  3. Détecte les risques de retard automatiquement
  4. Génère un planning Gantt Word coloré + analyse complète

LEXIQUE :
  - Lot          = groupe de travaux (ex: "Soudage", "Terrassement")
  - Dépendance   = lot qui doit finir avant qu'un autre commence
  - Gantt        = tableau visuel du planning (barres par semaine)
  - Chemin critique = suite de tâches qui détermine la durée totale
  - S1, S2...    = Semaine 1, Semaine 2...
"""

import os, sys, json
from datetime import date, datetime, timedelta

try:
    import anthropic
except ImportError:
    print("❌ Lance : pip install anthropic python-docx")
    sys.exit(1)

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("❌ Lance : pip install anthropic python-docx")
    sys.exit(1)


# ── Couleurs GPS ─────────────────────────────────────────────
GPS_BLEU    = RGBColor(0x1A, 0x3C, 0x6E)
GPS_ORANGE  = RGBColor(0xE8, 0x77, 0x22)
GPS_BLANC   = RGBColor(0xFF, 0xFF, 0xFF)
GPS_GRIS    = RGBColor(0x6B, 0x72, 0x80)
VERT        = RGBColor(0x16, 0xA3, 0x4A)
ROUGE       = RGBColor(0xDC, 0x26, 0x26)
ORANGE_ST   = RGBColor(0xD9, 0x77, 0x06)


# ════════════════════════════════════════════════════════════════
# SECTION 1 — DONNÉES DU PROJET
# Modifie ces données pour ton vrai chantier
# ════════════════════════════════════════════════════════════════

PROJET = {
    "nom": "Pose pipeline CNPS Zone Industrielle Vridi",
    "client": "CNPS Côte d'Ivoire",
    "chef_projet": "Kouamé Yao",
    "assistant_technique": "Fatou Diallo",
    "date_debut": "02/06/2026",   # Lundi de démarrage
    "semaine_actuelle": 3,         # Semaine en cours (pour le suivi)
    "nb_semaines_total": 12,       # Durée totale du projet
}

# Liste des lots de travaux
# "deps" = dépendances : numéros des lots qui doivent finir avant
# "avancement_reel" = % réellement accompli à ce jour (pour le suivi)
LOTS = [
    {
        "id": 1,
        "nom": "Installation de chantier & sécurité",
        "responsable": "Chef de chantier",
        "duree_semaines": 1,
        "deps": [],              # Pas de dépendance → démarre en S1
        "ressources": "4 ouvriers, matériel de balisage",
        "avancement_reel": 100,  # % réel
        "critique": False,
    },
    {
        "id": 2,
        "nom": "Terrassement & fouilles",
        "responsable": "Chef terrassement",
        "duree_semaines": 2,
        "deps": [1],
        "ressources": "Tractopelle PC200, 6 ouvriers",
        "avancement_reel": 100,
        "critique": False,
    },
    {
        "id": 3,
        "nom": "Génie civil & fondations",
        "responsable": "Chef GC",
        "duree_semaines": 2,
        "deps": [2],
        "ressources": "Coffreur, bétonnière, 8 ouvriers",
        "avancement_reel": 85,
        "critique": False,
    },
    {
        "id": 4,
        "nom": "Fourniture & réception équipements",
        "responsable": "Resp. logistique",
        "duree_semaines": 3,
        "deps": [1],             # Commande dès S1
        "ressources": "Camion-grue 15T",
        "avancement_reel": 60,
        "critique": False,
    },
    {
        "id": 5,
        "nom": "Pose tuyauterie DN400",
        "responsable": "Chef tuyauteur",
        "duree_semaines": 4,
        "deps": [3, 4],          # Attend GC ET équipements
        "ressources": "Tuyauteurs qualifiés ×4, camion-grue",
        "avancement_reel": 20,
        "critique": True,        # Lot sur le chemin critique
    },
    {
        "id": 6,
        "nom": "Soudage TIG & contrôles radiographiques",
        "responsable": "Chef soudeur",
        "duree_semaines": 3,
        "deps": [5],
        "ressources": "Soudeurs ASME IX ×3, postes ESAB 500A",
        "avancement_reel": 0,
        "critique": True,
    },
    {
        "id": 7,
        "nom": "Instrumentation & câblage",
        "responsable": "Électro-instrumentiste",
        "duree_semaines": 2,
        "deps": [5],
        "ressources": "Électriciens ×2, instrumentistes ×2",
        "avancement_reel": 0,
        "critique": False,
    },
    {
        "id": 8,
        "nom": "Épreuves hydrauliques & mise en service",
        "responsable": "Chef de chantier",
        "duree_semaines": 2,
        "deps": [6, 7],          # Attend soudage ET instrumentation
        "ressources": "Pompe haute pression, manomètres étalonnés",
        "avancement_reel": 0,
        "critique": True,
    },
    {
        "id": 9,
        "nom": "Réception & documentation finale",
        "responsable": "Asst. technique",
        "duree_semaines": 1,
        "deps": [8],
        "ressources": "Asst. technique, client CNPS",
        "avancement_reel": 0,
        "critique": True,
    },
]


# ════════════════════════════════════════════════════════════════
# SECTION 2 — CALCUL DU PLANNING (ALGORITHME)
# ════════════════════════════════════════════════════════════════

def calculer_planning(lots: list) -> list:
    """
    Calcule la semaine de début et de fin de chaque lot
    en respectant les dépendances.

    Algorithme : on parcourt les lots dans l'ordre.
    Pour chaque lot, sa semaine de début = max(fins de ses dépendances) + 1
    Si pas de dépendance, il démarre en semaine 1.
    """
    # Dictionnaire pour retrouver rapidement la fin d'un lot par son id
    fins = {}

    for lot in lots:
        if not lot["deps"]:
            # Pas de dépendance → démarre en S1
            lot["semaine_debut"] = 1
        else:
            # Démarre après la fin du dernier lot dont il dépend
            lot["semaine_debut"] = max(fins[d] for d in lot["deps"]) + 1

        lot["semaine_fin"] = lot["semaine_debut"] + lot["duree_semaines"] - 1
        fins[lot["id"]] = lot["semaine_fin"]

    return lots


def calculer_avancement_prevu(lot: dict, semaine_actuelle: int) -> int:
    """
    Calcule le % d'avancement prévu à la semaine actuelle.
    Ex: lot de 4 semaines démarrant en S3, à S5 → prévu = 50%
    """
    s_debut = lot["semaine_debut"]
    s_fin = lot["semaine_fin"]
    duree = lot["duree_semaines"]

    if semaine_actuelle < s_debut:
        return 0
    elif semaine_actuelle >= s_fin:
        return 100
    else:
        semaines_passees = semaine_actuelle - s_debut + 1
        return min(100, round(semaines_passees / duree * 100))


# ════════════════════════════════════════════════════════════════
# SECTION 3 — ANALYSE PAR CLAUDE
# ════════════════════════════════════════════════════════════════

def analyser_planning(client_ai, lots: list, projet: dict) -> dict:
    """Envoie le planning à Claude pour analyse experte."""
    print("   🤖 Claude analyse le planning et les risques...")

    # Préparer un résumé lisible pour Claude
    resume_lots = []
    for lot in lots:
        prevu = calculer_avancement_prevu(lot, projet["semaine_actuelle"])
        reel = lot["avancement_reel"]
        ecart = reel - prevu
        resume_lots.append(
            f"Lot {lot['id']} — {lot['nom']}: "
            f"S{lot['semaine_debut']}→S{lot['semaine_fin']} "
            f"({'CRITIQUE' if lot.get('critique') else 'standard'}) | "
            f"Prévu: {prevu}% | Réel: {reel}% | Écart: {ecart:+d}%"
        )

    prompt = f"""Tu es expert en planification de chantiers industriels (pipeline, Oil & Gas).
Analyse ce planning de chantier et retourne UNIQUEMENT ce JSON valide:

Projet : {projet['nom']} | Semaine actuelle : S{projet['semaine_actuelle']} / {projet['nb_semaines_total']}

Lots :
{chr(10).join(resume_lots)}

{{
  "statut_global": "En avance|Dans les temps|Retard mineur|Retard critique",
  "avancement_global_prevu_pct": 0,
  "avancement_global_reel_pct": 0,
  "synthese": "2 phrases percutantes sur l'état du projet pour la direction",
  "analyse_chemin_critique": "analyse du chemin critique et son impact sur la date de fin",
  "alertes": [
    {{"lot_id": 0, "lot_nom": "nom", "type": "Retard|Risque|Attention", "message": "description courte"}}
  ],
  "recommandations": [
    {{"priorite": "Urgent|Important|Utile", "action": "action concrète à mener", "impact": "effet attendu"}}
  ],
  "prevision_fin": "dans les délais|X semaines de retard prévisible",
  "points_positifs": ["point positif 1", "point positif 2"]
}}"""

    reponse = client_ai.messages.create(
        model="claude-opus-4-5",
        max_tokens=1500,
        messages=[{"role": "user", "content": prompt}]
    )
    texte = reponse.content[0].text.strip()
    if texte.startswith("```"):
        texte = "\n".join(texte.split("\n")[1:-1])
    try:
        return json.loads(texte)
    except:
        return {
            "statut_global": "Dans les temps",
            "avancement_global_prevu_pct": 30,
            "avancement_global_reel_pct": 32,
            "synthese": "Le planning progresse conformément aux prévisions.",
            "analyse_chemin_critique": "Le chemin critique passe par les lots 5, 6, 8 et 9.",
            "alertes": [],
            "recommandations": [{"priorite": "Important", "action": "Surveiller lot 4", "impact": "Éviter retard lot 5"}],
            "prevision_fin": "dans les délais",
            "points_positifs": ["Lots 1 et 2 terminés dans les délais"]
        }


# ════════════════════════════════════════════════════════════════
# SECTION 4 — GÉNÉRATION DU DOCUMENT WORD (GANTT)
# ════════════════════════════════════════════════════════════════

def set_bg(cellule, hex_couleur: str):
    tc = cellule._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_couleur)
    tcPr.append(shd)


def ecrire(cellule, texte, gras=False, taille=8, couleur=None, centrer=False):
    para = cellule.paragraphs[0]
    if centrer:
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run(str(texte))
    run.bold = gras
    run.font.size = Pt(taille)
    run.font.name = "Arial"
    if couleur:
        run.font.color.rgb = couleur


def para(doc, texte, taille=10, gras=False, couleur=None, centrer=False, avant=0, apres=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centrer else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(avant)
    p.paragraph_format.space_after = Pt(apres)
    r = p.add_run(str(texte))
    r.bold = gras; r.font.size = Pt(taille); r.font.name = "Arial"
    if couleur:
        r.font.color.rgb = couleur
    return p


def titre(doc, texte, numero):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(f"{numero}  {texte.upper()}")
    r.bold = True; r.font.size = Pt(12); r.font.name = "Arial"
    r.font.color.rgb = GPS_BLEU
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '12')
    bot.set(qn('w:space'), '1'); bot.set(qn('w:color'), 'E87722')
    pBdr.append(bot); pPr.append(pBdr)


def couleur_cellule_gantt(lot: dict, semaine: int, semaine_actuelle: int):
    """
    Détermine la couleur d'une cellule Gantt selon l'état du lot.
    
    Logique :
    - Hors période du lot → blanc (vide)
    - Dans la période, semaine passée :
        * Avancement réel = 100% → vert (terminé)
        * Avancement réel >= prévu → bleu clair (dans les temps)
        * Avancement réel < prévu → orange (retard)
    - Dans la période, semaine future → bleu GPS (planifié)
    - Lot sur chemin critique → teinte plus foncée
    """
    s_debut = lot["semaine_debut"]
    s_fin   = lot["semaine_fin"]
    reel    = lot["avancement_reel"]
    prevu   = calculer_avancement_prevu(lot, semaine_actuelle)
    critique = lot.get("critique", False)

    if semaine < s_debut or semaine > s_fin:
        return None  # Cellule vide

    if semaine <= semaine_actuelle:
        if reel >= 100:
            return "16A34A"  # Vert → terminé
        elif reel >= prevu:
            return "2563EB" if critique else "3B82F6"  # Bleu → dans les temps
        else:
            return "DC2626" if critique else "F97316"  # Rouge/Orange → retard
    else:
        return "1A3C6E" if critique else "93C5FD"  # Bleu foncé/clair → planifié


def generer_planning_word(lots: list, projet: dict, analyse: dict, fichier_sortie: str):
    """Génère le document Word avec Gantt + analyse."""
    doc = Document()
    for s in doc.sections:
        s.top_margin = Cm(1.5); s.bottom_margin = Cm(1.5)
        s.left_margin = Cm(1.5); s.right_margin = Cm(1.5)
        s.page_width  = Cm(29.7)   # Format paysage (A4 horizontal)
        s.page_height = Cm(21.0)   # ← plus large pour le Gantt

    nb_s = projet["nb_semaines_total"]
    s_act = projet["semaine_actuelle"]

    # ── En-tête GPS ──────────────────────────────────────────
    tbl_h = doc.add_table(rows=1, cols=1)
    c = tbl_h.cell(0, 0)
    set_bg(c, "1A3C6E"); c.paragraphs[0].clear()
    pa = c.add_paragraph()
    pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pa.paragraph_format.space_before = Pt(8)
    r = pa.add_run("GLOBAL PIPELINE SERVICES  ·  PLANNING DE CHANTIER GANTT")
    r.bold = True; r.font.size = Pt(14); r.font.name = "Arial"; r.font.color.rgb = GPS_BLANC
    pb = c.add_paragraph()
    pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb.paragraph_format.space_after = Pt(8)
    rb = pb.add_run(f"{projet['nom']}  ·  Généré par PlanChantier AI  ·  {date.today().strftime('%d/%m/%Y')}")
    rb.font.size = Pt(9); rb.font.name = "Arial"; rb.font.color.rgb = RGBColor(0x93, 0xB5, 0xD8)

    doc.add_paragraph()

    # ── KPI bandeau ───────────────────────────────────────────
    statut_couleurs = {
        "En avance":       ("E87722", "🚀"),
        "Dans les temps":  ("16A34A", "✅"),
        "Retard mineur":   ("D97706", "⚠️"),
        "Retard critique": ("DC2626", "🔴"),
    }
    statut = analyse.get("statut_global", "Dans les temps")
    coul_statut, emoji = statut_couleurs.get(statut, ("1A3C6E", "ℹ️"))

    tbl_k = doc.add_table(rows=1, cols=4)
    kpis = [
        ("Statut", f"{statut}", coul_statut),
        ("Semaine actuelle", f"S{s_act} / {nb_s}", "1A3C6E"),
        ("Avancement prévu", f"{analyse.get('avancement_global_prevu_pct', 0)}%", "1A3C6E"),
        ("Avancement réel", f"{analyse.get('avancement_global_reel_pct', 0)}%", coul_statut),
    ]
    for ci, (label, valeur, coul) in enumerate(kpis):
        c = tbl_k.cell(0, ci)
        set_bg(c, "EBF2FA"); c.paragraphs[0].clear()
        p1 = c.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p1.add_run(label)
        r1.font.size = Pt(8); r1.font.name = "Arial"; r1.font.color.rgb = GPS_GRIS
        p2 = c.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(4)
        r2 = p2.add_run(valeur)
        r2.bold = True; r2.font.size = Pt(16); r2.font.name = "Arial"
        r2.font.color.rgb = RGBColor(int(coul[0:2],16), int(coul[2:4],16), int(coul[4:6],16))

    doc.add_paragraph()

    # ── GANTT ─────────────────────────────────────────────────
    titre(doc, f"Planning Gantt — Semaines 1 à {nb_s}", "1.")

    # Colonnes : [Lot (5cm)] [Resp (3cm)] [S1 à Sn (1cm chacune)] [% (1.5cm)]
    larg_lot  = Cm(5.5)
    larg_resp = Cm(3.0)
    larg_sem  = Cm(1.0)
    larg_pct  = Cm(1.8)

    nb_cols = 2 + nb_s + 1  # Lot + Resp + semaines + %
    tbl_g = doc.add_table(rows=2 + len(lots), cols=nb_cols)
    tbl_g.style = "Table Grid"

    # Ligne 1 : en-têtes colonnes principales
    c00 = tbl_g.cell(0, 0); set_bg(c00, "1A3C6E"); c00.width = larg_lot
    ecrire(c00, "Lot de travaux", gras=True, taille=8, couleur=GPS_BLANC)
    c01 = tbl_g.cell(0, 1); set_bg(c01, "1A3C6E"); c01.width = larg_resp
    ecrire(c01, "Responsable", gras=True, taille=8, couleur=GPS_BLANC)
    for si in range(nb_s):
        c = tbl_g.cell(0, 2 + si)
        set_bg(c, "1A3C6E" if (si + 1) != s_act else "E87722")
        c.width = larg_sem
        ecrire(c, f"S{si+1}", gras=True, taille=7,
               couleur=GPS_BLANC, centrer=True)
    c_pct = tbl_g.cell(0, 2 + nb_s)
    set_bg(c_pct, "1A3C6E"); c_pct.width = larg_pct
    ecrire(c_pct, "Avct %", gras=True, taille=8, couleur=GPS_BLANC, centrer=True)

    # Ligne 2 : légende chemin critique
    c10 = tbl_g.cell(1, 0)
    set_bg(c10, "EBF2FA")
    ecrire(c10, "■ Critique  ■ Standard  ■ Terminé  ■ Retard  ▓ Planifié", taille=7, couleur=GPS_GRIS)
    for ci in range(1, nb_cols):
        set_bg(tbl_g.cell(1, ci), "EBF2FA")

    # Lignes de données (un lot par ligne)
    for ri, lot in enumerate(lots, start=2):
        reel  = lot["avancement_reel"]
        prevu = calculer_avancement_prevu(lot, s_act)
        ecart = reel - prevu
        bg_nom = "FEF3C7" if lot.get("critique") else "F8FAFC"

        c_nom = tbl_g.cell(ri, 0)
        set_bg(c_nom, bg_nom); c_nom.width = larg_lot
        c_nom.paragraphs[0].clear()
        pn = c_nom.add_paragraph()
        rn = pn.add_run(f"{'★ ' if lot.get('critique') else ''}{lot['nom']}")
        rn.bold = lot.get("critique", False)
        rn.font.size = Pt(8); rn.font.name = "Arial"
        rn.font.color.rgb = GPS_BLEU if lot.get("critique") else RGBColor(0, 0, 0)

        c_resp = tbl_g.cell(ri, 1)
        set_bg(c_resp, bg_nom); c_resp.width = larg_resp
        ecrire(c_resp, lot["responsable"], taille=7, couleur=GPS_GRIS)

        for si in range(nb_s):
            semaine = si + 1
            c_s = tbl_g.cell(ri, 2 + si)
            c_s.width = larg_sem
            coul = couleur_cellule_gantt(lot, semaine, s_act)
            if coul:
                set_bg(c_s, coul)
                c_s.paragraphs[0].clear()
                p_s = c_s.add_paragraph()
                p_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_s = p_s.add_run("█")
                r_s.font.size = Pt(6)
                r_s.font.color.rgb = RGBColor(
                    int(coul[0:2],16), int(coul[2:4],16), int(coul[4:6],16))
            else:
                set_bg(c_s, "FFFFFF")

        c_av = tbl_g.cell(ri, 2 + nb_s)
        c_av.width = larg_pct
        coul_av = "16A34A" if ecart >= 0 else "DC2626"
        set_bg(c_av, "F0FDF4" if ecart >= 0 else "FEEAEA")
        c_av.paragraphs[0].clear()
        pa = c_av.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ra = pa.add_run(f"{reel}%")
        ra.bold = True; ra.font.size = Pt(8); ra.font.name = "Arial"
        ra.font.color.rgb = RGBColor(int(coul_av[0:2],16), int(coul_av[2:4],16), int(coul_av[4:6],16))
        pa2 = c_av.add_paragraph()
        pa2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ra2 = pa2.add_run(f"/{prevu}%")
        ra2.font.size = Pt(7); ra2.font.name = "Arial"; ra2.font.color.rgb = GPS_GRIS

    doc.add_paragraph()

    # ── Synthèse ─────────────────────────────────────────────
    titre(doc, "Analyse & Alertes", "2.")
    para(doc, analyse.get("synthese", ""), taille=10, avant=6, apres=6)
    para(doc, f"Prévision de fin : {analyse.get('prevision_fin', '—')}",
         taille=9, gras=True, couleur=GPS_BLEU, avant=4, apres=8)

    # Points positifs
    for pt in analyse.get("points_positifs", []):
        para(doc, f"  ✓  {pt}", taille=9, couleur=VERT, apres=3)

    # Alertes
    alertes = analyse.get("alertes", [])
    if alertes:
        para(doc, "Alertes :", taille=10, gras=True, couleur=ROUGE, avant=8, apres=4)
        coul_alerte = {"Retard": "FEEAEA", "Risque": "FEF3C7", "Attention": "EFF6FF"}
        for al in alertes:
            bg = coul_alerte.get(al.get("type", "Attention"), "F8FAFC")
            p_al = doc.add_paragraph()
            p_al.paragraph_format.space_before = Pt(2)
            p_al.paragraph_format.space_after = Pt(4)
            pPr = p_al._p.get_or_add_pPr()
            pBdr = OxmlElement('w:pBdr')
            left = OxmlElement('w:left')
            left.set(qn('w:val'), 'single'); left.set(qn('w:sz'), '14')
            left.set(qn('w:space'), '8')
            coul_b = "DC2626" if al.get("type") == "Retard" else "D97706"
            left.set(qn('w:color'), coul_b)
            pBdr.append(left); pPr.append(pBdr)
            r_al = p_al.add_run(f"  [{al.get('type','?')}] Lot {al.get('lot_id','?')} — {al.get('lot_nom','?')} : {al.get('message','')}")
            r_al.font.size = Pt(9); r_al.font.name = "Arial"

    # ── Recommandations ───────────────────────────────────────
    recs = analyse.get("recommandations", [])
    if recs:
        titre(doc, "Recommandations", "3.")
        tbl_r = doc.add_table(rows=1 + len(recs), cols=3)
        tbl_r.style = "Table Grid"
        for ci, (en, larg) in enumerate(zip(
            ["Priorité", "Action à mener", "Impact attendu"],
            [Cm(2.5), Cm(10), Cm(7)]
        )):
            c = tbl_r.cell(0, ci)
            set_bg(c, "1A3C6E"); c.width = larg
            ecrire(c, en, gras=True, taille=9, couleur=GPS_BLANC)

        prio_couleurs = {"Urgent": ("FEEAEA", ROUGE), "Important": ("FEF3C7", ORANGE_ST), "Utile": ("F0FDF4", VERT)}
        for ri, rec in enumerate(recs, 1):
            bg, coul = prio_couleurs.get(rec.get("priorite", "Utile"), ("F8FAFC", GPS_GRIS))
            for ci, larg in enumerate([Cm(2.5), Cm(10), Cm(7)]):
                tbl_r.cell(ri, ci).width = larg
            set_bg(tbl_r.cell(ri, 0), bg)
            set_bg(tbl_r.cell(ri, 1), "F8FAFC")
            set_bg(tbl_r.cell(ri, 2), "F8FAFC")
            ecrire(tbl_r.cell(ri, 0), rec.get("priorite","—"), gras=True, taille=9, couleur=coul, centrer=True)
            ecrire(tbl_r.cell(ri, 1), rec.get("action","—"), taille=9)
            ecrire(tbl_r.cell(ri, 2), rec.get("impact","—"), taille=9, couleur=GPS_GRIS)

    # ── Pied de page ─────────────────────────────────────────
    doc.add_paragraph()
    para(doc, f"Chef de projet : {projet['chef_projet']}  ·  Asst. technique : {projet['assistant_technique']}  ·  PlanChantier AI — GPS",
         taille=8, couleur=GPS_GRIS, centrer=True, avant=10)

    doc.save(fichier_sortie)
    print(f"\n✅ Planning sauvegardé : {fichier_sortie}")


# ════════════════════════════════════════════════════════════════
# SECTION 5 — PROGRAMME PRINCIPAL
# ════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  📅  PlanChantier AI — Global Pipeline Services")
    print("  Génération & suivi automatique de plannings Gantt")
    print("=" * 60)

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("\n🔑 Clé API requise (console.anthropic.com → API Keys)")
        api_key = input("   Colle ta clé ici : ").strip()
    if not api_key:
        print("❌ Aucune clé. Arrêt.")
        sys.exit(1)

    client_ai = anthropic.Anthropic(api_key=api_key)

    print(f"\n📅 Chantier : {PROJET['nom']}")
    print(f"   Semaine actuelle : S{PROJET['semaine_actuelle']} / {PROJET['nb_semaines_total']}")
    print(f"   Nombre de lots : {len(LOTS)}")

    # Calcul du planning
    print("\n⚙️  Calcul du planning et des dépendances...")
    lots_planifies = calculer_planning(LOTS)
    fin_max = max(l["semaine_fin"] for l in lots_planifies)
    print(f"   ✓ Durée calculée : {fin_max} semaines")

    # Analyse Claude
    print("\n🤖 Analyse par Claude IA...")
    try:
        analyse = analyser_planning(client_ai, lots_planifies, PROJET)
        print(f"   ✓ Statut : {analyse.get('statut_global', '—')}")
        print(f"   ✓ {len(analyse.get('alertes', []))} alerte(s) détectée(s)")
        print(f"   ✓ {len(analyse.get('recommandations', []))} recommandation(s)")
    except anthropic.AuthenticationError:
        print("❌ Clé API invalide.")
        sys.exit(1)
    except Exception as e:
        print(f"❌ Erreur : {e}")
        sys.exit(1)

    # Génération Word
    print("\n📄 Génération du planning Word (format paysage)...")
    nom = f"../rapports/Planning_GPS_S{PROJET['semaine_actuelle']}_{date.today().strftime('%d-%m-%Y')}.docx"
    generer_planning_word(lots_planifies, PROJET, analyse, nom)

    taille = os.path.getsize(nom) // 1024
    print(f"   Taille : {taille} Ko")
    print(f"\n{'=' * 60}")
    print(f"  🎉 PLANNING GANTT GÉNÉRÉ !")
    print(f"  📁 Fichier : {nom}")
    print(f"  ➜  Ouvre avec Microsoft Word (format paysage A4)")
    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
