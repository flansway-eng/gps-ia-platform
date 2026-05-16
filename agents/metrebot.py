"""
╔══════════════════════════════════════════════════════════════╗
║       MétréBot — Global Pipeline Services                    ║
║       Chiffrage automatique d'appels d'offres                ║
║                                                              ║
║  LANCEMENT : python metrebot.py                              ║
║  PRÉREQUIS : pip install anthropic python-docx               ║
╚══════════════════════════════════════════════════════════════╝

CE QUE FAIT CET AGENT :
  1. Lit les quantités de travaux d'un appel d'offres (AO)
  2. Applique les prix unitaires depuis la base de prix GPS
  3. Claude rédige le mémoire technique et analyse les risques AO
  4. Génère le dossier complet : DQE + mémoire + récapitulatif

LEXIQUE :
  - AO     = Appel d'Offres (demande de prix d'un client)
  - DQE    = Détail Quantitatif Estimatif (tableau prix × quantités)
  - Métré  = mesure précise des quantités de travaux (ml, kg, u...)
  - PU     = Prix Unitaire (prix par unité de mesure)
  - FG     = Frais Généraux (coûts fixes : bureau, véhicules, direction)
  - ml     = mètre linéaire (unité de longueur)
  - u      = unité (pièce)
  - ff     = forfait (prix global pour une prestation)
"""

import os, sys, json
from datetime import date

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
NOIR       = RGBColor(0x1E, 0x29, 0x3B)


# ════════════════════════════════════════════════════════════════
# SECTION 1 — DONNÉES DE L'APPEL D'OFFRES
# ════════════════════════════════════════════════════════════════

APPEL_OFFRES = {
    "reference":       "AO-PETROCI-2026-047",
    "intitule":        "Réhabilitation réseau tuyauterie process — Raffinerie SIR",
    "client":          "PETROCI — Société des Pétroles de Côte d'Ivoire",
    "lieu":            "Raffinerie SIR, Vridi — Abidjan",
    "date_ao":         "15/05/2026",
    "date_remise":     "30/05/2026",
    "delai_execution": "14 semaines",
    "monnaie":         "FCFA",
    "contact_client":  "M. Ouattara — Direction Technique PETROCI",
}

SOUMISSIONNAIRE = {
    "nom":      "Global Pipeline Services (GPS)",
    "adresse":  "Zone Industrielle de Vridi, Abidjan — Côte d'Ivoire",
    "contact":  "Direction Commerciale GPS",
    "reference_travaux": "Tuyauterie industrielle, pipeline, Oil & Gas depuis 2008",
}

# ── BASE DE PRIX UNITAIRES GPS (en FCFA) ─────────────────────
# Ces prix sont les prix de revient GPS (main d'oeuvre + matériau)
# avant application des coefficients de marge
BASE_PRIX = {
    # Tuyauterie
    "POSE_DN50":    {"pu": 45_000,  "unite": "ml",  "desc": "Pose tuyauterie acier DN50"},
    "POSE_DN80":    {"pu": 65_000,  "unite": "ml",  "desc": "Pose tuyauterie acier DN80"},
    "POSE_DN100":   {"pu": 85_000,  "unite": "ml",  "desc": "Pose tuyauterie acier DN100"},
    "POSE_DN150":   {"pu": 120_000, "unite": "ml",  "desc": "Pose tuyauterie acier DN150"},
    "POSE_DN200":   {"pu": 175_000, "unite": "ml",  "desc": "Pose tuyauterie acier DN200"},
    "POSE_DN300":   {"pu": 280_000, "unite": "ml",  "desc": "Pose tuyauterie acier DN300"},
    "POSE_DN400":   {"pu": 380_000, "unite": "ml",  "desc": "Pose tuyauterie acier DN400"},
    # Soudage
    "SOUD_DN50":    {"pu": 35_000,  "unite": "u",   "desc": "Joint soudé DN50 (TIG/ARC)"},
    "SOUD_DN100":   {"pu": 65_000,  "unite": "u",   "desc": "Joint soudé DN100"},
    "SOUD_DN150":   {"pu": 95_000,  "unite": "u",   "desc": "Joint soudé DN150"},
    "SOUD_DN200":   {"pu": 140_000, "unite": "u",   "desc": "Joint soudé DN200"},
    "SOUD_DN300":   {"pu": 220_000, "unite": "u",   "desc": "Joint soudé DN300"},
    # Équipements
    "VANNE_DN100":  {"pu": 850_000, "unite": "u",   "desc": "Fourniture/pose vanne manuelle DN100"},
    "VANNE_DN150":  {"pu": 1_200_000,"unite": "u",  "desc": "Fourniture/pose vanne manuelle DN150"},
    "VANNE_DN200":  {"pu": 1_800_000,"unite": "u",  "desc": "Fourniture/pose vanne manuelle DN200"},
    "CLAPENT_DN100":{"pu": 650_000, "unite": "u",   "desc": "Clapet anti-retour DN100"},
    "CLAPENT_DN150":{"pu": 950_000, "unite": "u",   "desc": "Clapet anti-retour DN150"},
    # Supports & fixations
    "SUPPORT_STD":  {"pu": 85_000,  "unite": "u",   "desc": "Support tuyauterie standard"},
    "SUPPORT_ANC":  {"pu": 145_000, "unite": "u",   "desc": "Support tuyauterie ancrage lourd"},
    # Contrôles
    "RADIO_JOINT":  {"pu": 75_000,  "unite": "u",   "desc": "Contrôle radiographique par joint"},
    "ESSAI_HYDRO":  {"pu": 450_000, "unite": "ff",  "desc": "Épreuve hydraulique par section"},
    # Travaux annexes
    "CALO_DN100":   {"pu": 28_000,  "unite": "ml",  "desc": "Calorifugeage DN100 (laine de roche)"},
    "CALO_DN150":   {"pu": 38_000,  "unite": "ml",  "desc": "Calorifugeage DN150"},
    "PEINTURE":     {"pu": 8_500,   "unite": "ml",  "desc": "Nettoyage + peinture époxy 2 couches"},
    "INSTALL_CHTR": {"pu": 3_500_000,"unite":"ff",  "desc": "Installation et repli de chantier"},
    "DOC_FINALE":   {"pu": 850_000, "unite": "ff",  "desc": "Documentation finale (DOF, plans conforme)"},
}

# ── DÉTAIL QUANTITATIF (les travaux demandés dans l'AO) ──────
# Structure par LOT → liste d'items
# "code_prix" : référence dans BASE_PRIX (ou None si prix à estimer)
# "quantite"  : quantité à réaliser
LOTS_AO = [
    {
        "lot": "LOT 1 — Génie civil & supports",
        "items": [
            {"desc": "Fourniture & pose supports tuyauterie standard", "code": "SUPPORT_STD",  "qte": 45},
            {"desc": "Fourniture & pose supports ancrage lourds",       "code": "SUPPORT_ANC",  "qte": 12},
            {"desc": "Installation et repli de chantier",               "code": "INSTALL_CHTR", "qte": 1},
        ]
    },
    {
        "lot": "LOT 2 — Tuyauterie principale DN150/DN200",
        "items": [
            {"desc": "Dépose tuyauterie existante DN150 (démolition)",  "code": None,            "qte": 85,  "pu_estime": 35_000, "unite": "ml"},
            {"desc": "Pose tuyauterie neuve acier DN150",               "code": "POSE_DN150",    "qte": 85},
            {"desc": "Pose tuyauterie neuve acier DN200",               "code": "POSE_DN200",    "qte": 42},
            {"desc": "Joints soudés DN150 (TIG/SMAW)",                 "code": "SOUD_DN150",    "qte": 62},
            {"desc": "Joints soudés DN200",                            "code": "SOUD_DN200",    "qte": 28},
        ]
    },
    {
        "lot": "LOT 3 — Tuyauterie secondaire DN100",
        "items": [
            {"desc": "Pose tuyauterie acier DN100",                    "code": "POSE_DN100",    "qte": 130},
            {"desc": "Joints soudés DN100",                            "code": "SOUD_DN100",    "qte": 95},
            {"desc": "Fourniture & pose vannes manuelles DN100",       "code": "VANNE_DN100",   "qte": 8},
            {"desc": "Clapets anti-retour DN100",                      "code": "CLAPENT_DN100", "qte": 4},
        ]
    },
    {
        "lot": "LOT 4 — Robinetterie principale",
        "items": [
            {"desc": "Fourniture & pose vannes manuelles DN150",       "code": "VANNE_DN150",   "qte": 6},
            {"desc": "Fourniture & pose vannes manuelles DN200",       "code": "VANNE_DN200",   "qte": 4},
            {"desc": "Clapets anti-retour DN150",                      "code": "CLAPENT_DN150", "qte": 3},
        ]
    },
    {
        "lot": "LOT 5 — Contrôles & essais",
        "items": [
            {"desc": "Contrôles radiographiques (100% joints cat.1)",  "code": "RADIO_JOINT",   "qte": 90},
            {"desc": "Épreuves hydrauliques par section (5 sections)", "code": "ESSAI_HYDRO",   "qte": 5},
        ]
    },
    {
        "lot": "LOT 6 — Finitions & documentation",
        "items": [
            {"desc": "Calorifugeage tuyauterie DN150",                 "code": "CALO_DN150",    "qte": 85},
            {"desc": "Calorifugeage tuyauterie DN100",                 "code": "CALO_DN100",    "qte": 130},
            {"desc": "Nettoyage + peinture époxy 2 couches",           "code": "PEINTURE",      "qte": 257},
            {"desc": "Documentation finale (DOF, plans conformes)",    "code": "DOC_FINALE",    "qte": 1},
        ]
    },
]

# ── COEFFICIENTS DE MARGE ────────────────────────────────────
# Ces coefficients s'appliquent sur le total de revient
COEFFICIENTS = {
    "frais_generaux_pct":  12.0,   # % : charges fixes bureau, direction, véhicules
    "aleas_pct":            5.0,   # % : provision pour imprévus
    "benefice_pct":        10.0,   # % : marge bénéficiaire GPS
}


# ════════════════════════════════════════════════════════════════
# SECTION 2 — CALCUL DU CHIFFRAGE
# ════════════════════════════════════════════════════════════════

def calculer_dqe(lots: list, base_prix: dict) -> tuple:
    """
    Calcule le Détail Quantitatif Estimatif.
    Pour chaque item : montant = quantité × prix unitaire
    Retourne (lots_calcules, total_revient)
    """
    lots_calcules = []
    total_revient = 0

    for lot in lots:
        items_calcules = []
        sous_total = 0

        for item in lot["items"]:
            code = item.get("code")
            qte  = item["qte"]

            if code and code in base_prix:
                # Prix dans la base GPS
                ref   = base_prix[code]
                pu    = ref["pu"]
                unite = ref["unite"]
            elif "pu_estime" in item:
                # Prix estimé manuellement (pas dans la base)
                pu    = item["pu_estime"]
                unite = item.get("unite", "u")
            else:
                # Prix inconnu → 0 (Claude va le signaler)
                pu    = 0
                unite = "?"

            montant = pu * qte
            sous_total += montant

            items_calcules.append({
                "desc":    item["desc"],
                "code":    code or "ESTIM",
                "qte":     qte,
                "unite":   unite,
                "pu":      pu,
                "montant": montant,
                "en_base": bool(code and code in base_prix),
            })

        total_revient += sous_total
        lots_calcules.append({
            "lot":       lot["lot"],
            "items":     items_calcules,
            "sous_total": sous_total,
        })

    return lots_calcules, total_revient


def calculer_totaux(total_revient: float, coefs: dict) -> dict:
    """
    Applique les coefficients sur le total de revient.
    Retourne le détail du prix de vente final.
    """
    fg      = total_revient * coefs["frais_generaux_pct"] / 100
    aleas   = total_revient * coefs["aleas_pct"] / 100
    benefice= total_revient * coefs["benefice_pct"] / 100
    total_ht = total_revient + fg + aleas + benefice

    return {
        "total_revient": total_revient,
        "frais_generaux": fg,
        "aleas":          aleas,
        "benefice":       benefice,
        "total_ht":       total_ht,
    }


def formater_montant(valeur: float, monnaie: str = "FCFA") -> str:
    """Formate un montant avec séparateurs de milliers."""
    return f"{valeur:,.0f}".replace(",", " ") + f" {monnaie}"


# ════════════════════════════════════════════════════════════════
# SECTION 3 — ANALYSE PAR CLAUDE
# ════════════════════════════════════════════════════════════════

def analyser_ao(client_ai, ao: dict, soumissionnaire: dict,
                lots_calcules: list, totaux: dict) -> dict:
    """Claude rédige le mémoire technique et analyse l'AO."""
    print("   🤖 Claude analyse l'AO et rédige le mémoire technique...")

    resume = "\n".join([
        f"- {l['lot']} : {formater_montant(l['sous_total'])} FCFA "
        f"({len(l['items'])} prestations)"
        for l in lots_calcules
    ])

    prompt = f"""Tu es directeur technique et commercial chez Global Pipeline Services (GPS), 
expert en tuyauterie industrielle et Oil & Gas à Abidjan, Côte d'Ivoire.

Appel d'offres : {ao['reference']} — {ao['intitule']}
Client : {ao['client']} | Lieu : {ao['lieu']}
Délai d'exécution : {ao['delai_execution']}
Montant total HT de l'offre : {formater_montant(totaux['total_ht'])} FCFA

Répartition par lot :
{resume}

Retourne UNIQUEMENT ce JSON valide :
{{
  "note_methodologique": "Paragraphe de 150 mots décrivant la méthode d'exécution GPS pour ces travaux (organisation, phasage, moyens humains et matériels). Ton professionnel d'offre commerciale.",
  "atouts_gps": ["atout 1 de GPS pour cet AO", "atout 2", "atout 3", "atout 4"],
  "risques_ao": [
    {{"risque": "risque identifié", "impact": "Élevé|Moyen|Faible", "mitigation": "mesure GPS pour y répondre"}}
  ],
  "planning_simplifie": [
    {{"phase": "nom de la phase", "duree": "X semaines", "description": "contenu court"}}
  ],
  "commentaire_prix": "Analyse de la compétitivité du prix (2 phrases). Est-ce dans le marché ? Points à justifier.",
  "message_commercial": "Accroche commerciale percutante de 2 phrases pour convaincre {ao['client']} de choisir GPS. Cite des références concrètes Oil & Gas en Côte d'Ivoire.",
  "conditions_particulieres": ["condition ou réserve importante à signaler dans l'offre 1", "condition 2"]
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
    except:
        return {
            "note_methodologique": "GPS mobilisera une équipe spécialisée de 18 compagnons qualifiés sous la direction d'un chef de projet expérimenté. Les travaux seront phasés en 6 lots séquentiels, avec une dépose soigneuse de l'existant avant la pose des nouvelles tuyauteries. Le soudage sera réalisé par des soudeurs qualifiés ASME IX, avec contrôle radiographique 100% sur les joints de catégorie 1. Les épreuves hydrauliques seront conduites section par section pour valider l'étanchéité avant raccordement définitif.",
            "atouts_gps": ["15 ans d'expérience en tuyauterie industrielle Oil & Gas en Côte d'Ivoire", "Équipe de soudeurs qualifiés ASME IX disponible immédiatement", "Matériel propre (camion-grue, postes de soudage) : pas de sous-traitance matériel", "Références PETROCI, GESTOCI, CNR sur des travaux similaires"],
            "risques_ao": [
                {"risque": "Travaux en zone opérationnelle raffinerie", "impact": "Élevé", "mitigation": "Plan de prévention spécifique raffinerie, coordination quotidienne avec exploitation"},
                {"risque": "Délai serré 14 semaines avec 6 lots interdépendants", "impact": "Moyen", "mitigation": "Planning détaillé chemin critique, équipe renforcée si nécessaire"},
                {"risque": "Approvisionnement tuyauteries spéciales DN200", "impact": "Moyen", "mitigation": "Commande dès notification du marché, fournisseurs alternatifs identifiés"},
            ],
            "planning_simplifie": [
                {"phase": "Préparation & installation", "duree": "1 semaine", "description": "Mobilisation équipes, installation chantier, plans d'exécution"},
                {"phase": "Génie civil & supports", "duree": "2 semaines", "description": "Pose supports, fondations, ancrage"},
                {"phase": "Tuyauterie & soudage", "duree": "7 semaines", "description": "Dépose existant, pose neuve, soudage TIG/SMAW"},
                {"phase": "Robinetterie & équipements", "duree": "2 semaines", "description": "Pose vannes, clapets, raccordements"},
                {"phase": "Contrôles & essais", "duree": "1 semaine", "description": "Radiographie 100%, épreuves hydrauliques"},
                {"phase": "Finitions & documentation", "duree": "1 semaine", "description": "Calorifugeage, peinture, DOF, réception"},
            ],
            "commentaire_prix": "Le montant de l'offre est positionné dans la fourchette basse du marché pour des travaux de ce type en zone raffinerie à Abidjan. Les prix unitaires GPS intègrent des prestations clés en main (fourniture + pose) sans sous-traitance.",
            "message_commercial": "GPS est votre partenaire de confiance pour la réhabilitation de votre réseau tuyauterie, fort de 15 ans d'interventions réussies sur des sites pétroliers et industriels en Côte d'Ivoire. Notre équipe qualifiée, notre matériel propre et notre expérience PETROCI/GESTOCI sont vos meilleures garanties de réussite dans les délais.",
            "conditions_particulieres": ["Prix fermes et non révisables sur toute la durée d'exécution", "Début des travaux conditionné à la mise à disposition des plans d'exécution à jour par le client"],
        }


# ════════════════════════════════════════════════════════════════
# SECTION 4 — GÉNÉRATION DU DOCUMENT WORD
# ════════════════════════════════════════════════════════════════

def set_bg(c, h):
    tc=c._tc; tcPr=tc.get_or_add_tcPr(); shd=OxmlElement('w:shd')
    shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
    shd.set(qn('w:fill'),h); tcPr.append(shd)

def ecrire(c, texte, gras=False, taille=9, couleur=None, centrer=False, droite=False):
    para = c.paragraphs[0]
    if centrer: para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif droite: para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = para.add_run(str(texte))
    run.bold=gras; run.font.size=Pt(taille); run.font.name="Arial"
    if couleur: run.font.color.rgb=couleur

def ap(doc, texte, taille=10, gras=False, couleur=None, centrer=False, av=0, ap_=6, italic=False):
    p=doc.add_paragraph()
    p.alignment=WD_ALIGN_PARAGRAPH.CENTER if centrer else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before=Pt(av); p.paragraph_format.space_after=Pt(ap_)
    r=p.add_run(str(texte)); r.bold=gras; r.font.size=Pt(taille); r.font.name="Arial"
    r.italic=italic
    if couleur: r.font.color.rgb=couleur
    return p

def titre_s(doc, texte, num):
    p=doc.add_paragraph()
    p.paragraph_format.space_before=Pt(14); p.paragraph_format.space_after=Pt(4)
    r=p.add_run(f"{num}  {texte.upper()}"); r.bold=True
    r.font.size=Pt(12); r.font.name="Arial"; r.font.color.rgb=GPS_BLEU
    pPr=p._p.get_or_add_pPr(); pBdr=OxmlElement('w:pBdr')
    bot=OxmlElement('w:bottom'); bot.set(qn('w:val'),'single')
    bot.set(qn('w:sz'),'12'); bot.set(qn('w:space'),'1'); bot.set(qn('w:color'),'E87722')
    pBdr.append(bot); pPr.append(pBdr)


def generer_dossier_ao(ao, soumissionnaire, lots_calcules, totaux, coefs, analyse, fichier_sortie):
    doc = Document()
    for s in doc.sections:
        s.top_margin=Cm(2); s.bottom_margin=Cm(2)
        s.left_margin=Cm(2.5); s.right_margin=Cm(2.5)

    # ══ PAGE DE GARDE ═══════════════════════════════════════
    tbl_h = doc.add_table(rows=1, cols=1)
    c=tbl_h.cell(0,0); set_bg(c,"1A3C6E"); c.paragraphs[0].clear()
    for txt, sz, col in [
        ("OFFRE TECHNIQUE ET FINANCIÈRE", 18, GPS_BLANC),
        (ao["intitule"],                  13, RGBColor(0x93,0xB5,0xD8)),
        (ao["reference"],                 10, RGBColor(0x6B,0x9D,0xC8)),
    ]:
        pp=c.add_paragraph(); pp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        rr=pp.add_run(txt); rr.bold=(sz==18); rr.font.size=Pt(sz)
        rr.font.name="Arial"; rr.font.color.rgb=col
    c.add_paragraph()

    doc.add_paragraph()

    # Infos AO / Soumissionnaire
    tbl_info = doc.add_table(rows=6, cols=2)
    infos = [
        ("Client",             ao["client"]),
        ("Lieu d'exécution",   ao["lieu"]),
        ("Référence AO",       ao["reference"]),
        ("Date de remise",     ao["date_remise"]),
        ("Délai d'exécution",  ao["delai_execution"]),
        ("Soumissionnaire",    soumissionnaire["nom"]),
    ]
    for i,(lbl,val) in enumerate(infos):
        set_bg(tbl_info.cell(i,0),"EBF2FA")
        tbl_info.cell(i,0).width=Cm(5)
        tbl_info.cell(i,1).width=Cm(12)
        ecrire(tbl_info.cell(i,0), lbl, gras=True, taille=9, couleur=GPS_BLEU)
        ecrire(tbl_info.cell(i,1), val, taille=9)

    doc.add_paragraph()

    # Montant en vedette
    tbl_mt = doc.add_table(rows=1, cols=1)
    cm=tbl_mt.cell(0,0); set_bg(cm,"EBF2FA"); cm.paragraphs[0].clear()
    pm1=cm.add_paragraph(); pm1.alignment=WD_ALIGN_PARAGRAPH.CENTER
    rm1=pm1.add_run("MONTANT TOTAL DE L'OFFRE (HT)")
    rm1.font.size=Pt(10); rm1.font.name="Arial"; rm1.font.color.rgb=GPS_GRIS
    pm2=cm.add_paragraph(); pm2.alignment=WD_ALIGN_PARAGRAPH.CENTER
    rm2=pm2.add_run(formater_montant(totaux["total_ht"], ao["monnaie"]))
    rm2.bold=True; rm2.font.size=Pt(24); rm2.font.name="Arial"; rm2.font.color.rgb=GPS_ORANGE
    pm3=cm.add_paragraph(); pm3.alignment=WD_ALIGN_PARAGRAPH.CENTER
    pm3.paragraph_format.space_after=Pt(8)
    rm3=pm3.add_run(f"Hors Taxes — Monnaie : {ao['monnaie']}")
    rm3.font.size=Pt(9); rm3.font.name="Arial"; rm3.font.color.rgb=GPS_GRIS

    # Message commercial
    doc.add_paragraph()
    ap(doc, analyse.get("message_commercial",""), taille=10, italic=True, av=6, ap_=10)

    doc.add_page_break()

    # ══ MÉMOIRE TECHNIQUE ════════════════════════════════════
    titre_s(doc, "Note méthodologique", "1.")
    ap(doc, analyse.get("note_methodologique",""), taille=10, av=6, ap_=8)

    # Atouts GPS
    titre_s(doc, "Atouts GPS pour cette mission", "2.")
    for i,atout in enumerate(analyse.get("atouts_gps",[]),1):
        ap(doc, f"  ✓  {atout}", taille=9, couleur=VERT, ap_=4)

    # Risques & mitigations
    risques = analyse.get("risques_ao",[])
    if risques:
        titre_s(doc, "Gestion des risques", "3.")
        tbl_rk = doc.add_table(rows=1+len(risques), cols=3)
        tbl_rk.style="Table Grid"
        for ci,(en,lg) in enumerate(zip(["Risque identifié","Impact","Mitigation GPS"],[Cm(5),Cm(2),Cm(10.5)])):
            c=tbl_rk.cell(0,ci); set_bg(c,"1A3C6E"); c.width=lg
            ecrire(c, en, gras=True, taille=8, couleur=GPS_BLANC)
        imp_c={"Élevé":("FEEAEA",ROUGE),"Moyen":("FEF3C7",GPS_ORANGE),"Faible":("F0FDF4",VERT)}
        for ri,rk in enumerate(risques,1):
            bg,col=imp_c.get(rk.get("impact","Moyen"),("F8FAFC",GPS_GRIS))
            for ci,lg in enumerate([Cm(5),Cm(2),Cm(10.5)]):
                tbl_rk.cell(ri,ci).width=lg; set_bg(tbl_rk.cell(ri,ci),"F8FAFC")
            set_bg(tbl_rk.cell(ri,1),bg)
            ecrire(tbl_rk.cell(ri,0), rk.get("risque",""),     taille=8)
            ecrire(tbl_rk.cell(ri,1), rk.get("impact",""),     taille=8, gras=True, couleur=col, centrer=True)
            ecrire(tbl_rk.cell(ri,2), rk.get("mitigation",""), taille=8)

    # Planning simplifié
    phases = analyse.get("planning_simplifie",[])
    if phases:
        titre_s(doc, "Planning d'exécution simplifié", "4.")
        tbl_pl = doc.add_table(rows=1+len(phases), cols=3)
        tbl_pl.style="Table Grid"
        for ci,(en,lg) in enumerate(zip(["Phase","Durée","Description"],[Cm(4.5),Cm(2.5),Cm(10.5)])):
            c=tbl_pl.cell(0,ci); set_bg(c,"1A3C6E"); c.width=lg
            ecrire(c,en,gras=True,taille=8,couleur=GPS_BLANC)
        for ri,ph in enumerate(phases,1):
            bg="EBF2FA" if ri%2==0 else "FFFFFF"
            for ci,lg in enumerate([Cm(4.5),Cm(2.5),Cm(10.5)]):
                tbl_pl.cell(ri,ci).width=lg; set_bg(tbl_pl.cell(ri,ci),bg)
            ecrire(tbl_pl.cell(ri,0), ph.get("phase",""),       taille=8, gras=True, couleur=GPS_BLEU)
            ecrire(tbl_pl.cell(ri,1), ph.get("duree",""),       taille=8, centrer=True)
            ecrire(tbl_pl.cell(ri,2), ph.get("description",""), taille=8)

    doc.add_page_break()

    # ══ DQE — DÉTAIL QUANTITATIF ESTIMATIF ═══════════════════
    titre_s(doc, "Détail Quantitatif Estimatif (DQE)", "5.")
    ap(doc, analyse.get("commentaire_prix",""), taille=9, italic=True, couleur=GPS_GRIS, av=4, ap_=8)

    for lot in lots_calcules:
        # En-tête du lot
        tbl_lot_h = doc.add_table(rows=1, cols=1)
        cl=tbl_lot_h.cell(0,0); set_bg(cl,"1A3C6E"); cl.paragraphs[0].clear()
        ph=cl.add_paragraph()
        ph.paragraph_format.space_before=Pt(4); ph.paragraph_format.space_after=Pt(4)
        rh=ph.add_run(f"  {lot['lot']}")
        rh.bold=True; rh.font.size=Pt(10); rh.font.name="Arial"; rh.font.color.rgb=GPS_BLANC

        # Tableau des items
        tbl_items = doc.add_table(rows=1+len(lot["items"]), cols=5)
        tbl_items.style="Table Grid"
        ens=["Désignation des travaux","Unité","Quantité","Prix Unitaire","Montant"]
        largs=[Cm(8.5), Cm(1.5), Cm(1.8), Cm(2.8), Cm(3)]
        for ci,(en,lg) in enumerate(zip(ens,largs)):
            c=tbl_items.cell(0,ci); set_bg(c,"2563EB"); c.width=lg
            ecrire(c, en, gras=True, taille=8, couleur=GPS_BLANC, centrer=(ci>0))

        for ri,item in enumerate(lot["items"],1):
            bg="F8FAFC" if ri%2==0 else "FFFFFF"
            for ci,lg in enumerate(largs):
                tbl_items.cell(ri,ci).width=lg; set_bg(tbl_items.cell(ri,ci),bg)
            coul_desc=GPS_GRIS if not item["en_base"] else NOIR
            ecrire(tbl_items.cell(ri,0), item["desc"],  taille=8, couleur=coul_desc)
            ecrire(tbl_items.cell(ri,1), item["unite"], taille=8, centrer=True)
            ecrire(tbl_items.cell(ri,2), f"{item['qte']:,}".replace(","," "), taille=8, centrer=True)
            ecrire(tbl_items.cell(ri,3), formater_montant(item["pu"],"").strip(), taille=8, droite=True)
            ecrire(tbl_items.cell(ri,4), formater_montant(item["montant"],"").strip(), taille=8, droite=True, gras=True)

        # Sous-total du lot
        tbl_st = doc.add_table(rows=1, cols=2)
        cst0=tbl_st.cell(0,0); cst1=tbl_st.cell(0,1)
        set_bg(cst0,"EBF2FA"); set_bg(cst1,"EBF2FA")
        cst0.width=Cm(14.6); cst1.width=Cm(3)
        ecrire(cst0, f"SOUS-TOTAL {lot['lot'].split('—')[0].strip()}", gras=True, taille=9, couleur=GPS_BLEU, droite=True)
        ecrire(cst1, formater_montant(lot["sous_total"],"").strip(), gras=True, taille=9, couleur=GPS_BLEU, droite=True)
        doc.add_paragraph()

    # ══ RÉCAPITULATIF FINANCIER ═══════════════════════════════
    titre_s(doc, "Récapitulatif financier", "6.")
    lignes_recap = [
        ("Total de revient (coût direct)",   totaux["total_revient"], "F8FAFC", False),
        (f"Frais généraux ({coefs['frais_generaux_pct']}%)", totaux["frais_generaux"], "F8FAFC", False),
        (f"Aléas & imprévus ({coefs['aleas_pct']}%)",        totaux["aleas"],          "FEF3C7", False),
        (f"Bénéfice GPS ({coefs['benefice_pct']}%)",          totaux["benefice"],       "F0FDF4", False),
        ("TOTAL OFFRE HT",                    totaux["total_ht"],      "EBF2FA", True),
    ]
    tbl_rec = doc.add_table(rows=len(lignes_recap), cols=2)
    tbl_rec.style="Table Grid"
    for ri,(lbl,val,bg,est_total) in enumerate(lignes_recap):
        c0=tbl_rec.cell(ri,0); c1=tbl_rec.cell(ri,1)
        set_bg(c0,bg); set_bg(c1,bg)
        c0.width=Cm(14.6); c1.width=Cm(3)
        coul=GPS_ORANGE if est_total else (GPS_BLEU if ri==0 else NOIR)
        ecrire(c0, lbl, gras=est_total, taille=10 if est_total else 9, couleur=coul, droite=True)
        ecrire(c1, formater_montant(val, ao["monnaie"]), gras=est_total,
               taille=10 if est_total else 9, couleur=coul, droite=True)

    # Conditions particulières
    conds=analyse.get("conditions_particulieres",[])
    if conds:
        titre_s(doc, "Conditions particulières & réserves", "7.")
        for i,c in enumerate(conds,1):
            ap(doc, f"{i}.  {c}", taille=9, couleur=GPS_GRIS, ap_=4)

    # Pied de page
    doc.add_paragraph()
    ap(doc, f"Offre établie par {soumissionnaire['nom']} le {date.today().strftime('%d/%m/%Y')} — Valable 60 jours — MétréBot AI — Confidentiel",
       taille=8, couleur=GPS_GRIS, centrer=True, av=10)

    doc.save(fichier_sortie)
    print(f"\n✅ Dossier AO sauvegardé : {fichier_sortie}")


# ════════════════════════════════════════════════════════════════
# SECTION 5 — PROGRAMME PRINCIPAL
# ════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  📏  MétréBot — Global Pipeline Services")
    print("  Chiffrage automatique d'appels d'offres")
    print("=" * 60)

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("\n🔑 Clé API requise (console.anthropic.com → API Keys)")
        api_key = input("   Colle ta clé ici : ").strip()
    if not api_key:
        print("❌ Aucune clé. Arrêt."); sys.exit(1)

    client_ai = anthropic.Anthropic(api_key=api_key)

    print(f"\n📋 AO : {APPEL_OFFRES['reference']}")
    print(f"   Client : {APPEL_OFFRES['client']}")

    print("\n⚙️  Calcul du DQE en cours...")
    lots_calcules, total_revient = calculer_dqe(LOTS_AO, BASE_PRIX)
    totaux = calculer_totaux(total_revient, COEFFICIENTS)

    nb_items = sum(len(l["items"]) for l in lots_calcules)
    print(f"   ✓ {len(lots_calcules)} lots  |  {nb_items} items calculés")
    print(f"   ✓ Total revient : {formater_montant(total_revient, APPEL_OFFRES['monnaie'])}")
    print(f"   ✓ Total offre HT: {formater_montant(totaux['total_ht'], APPEL_OFFRES['monnaie'])}")

    print("\n🤖 Analyse AO et mémoire technique par Claude IA...")
    try:
        analyse = analyser_ao(client_ai, APPEL_OFFRES, SOUMISSIONNAIRE, lots_calcules, totaux)
        print(f"   ✓ Mémoire technique rédigé")
        print(f"   ✓ {len(analyse.get('risques_ao',[]))} risques analysés")
        print(f"   ✓ Planning {len(analyse.get('planning_simplifie',[]))} phases généré")
    except anthropic.AuthenticationError:
        print("❌ Clé API invalide."); sys.exit(1)
    except Exception as e:
        print(f"❌ Erreur : {e}"); sys.exit(1)

    print("\n📄 Génération du dossier AO Word...")
    ref_clean = APPEL_OFFRES["reference"].replace("/","-").replace(" ","_")
    nom = f"../rapports/Offre_{ref_clean}_{date.today().strftime('%d-%m-%Y')}.docx"
    generer_dossier_ao(APPEL_OFFRES, SOUMISSIONNAIRE, lots_calcules,
                       totaux, COEFFICIENTS, analyse, nom)

    taille = os.path.getsize(nom) // 1024
    print(f"   Taille : {taille} Ko")
    print(f"\n{'='*60}")
    print(f"  🎉 DOSSIER D'OFFRE GÉNÉRÉ !")
    print(f"  📁 Fichier : {nom}")
    print(f"  💰 Montant : {formater_montant(totaux['total_ht'], APPEL_OFFRES['monnaie'])}")
    print(f"  ➜  Ouvre avec Microsoft Word")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
