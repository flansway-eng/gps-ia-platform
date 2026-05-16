import os
from fastapi import FastAPI, HTTPException
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from pydantic import BaseModel
from dotenv import load_dotenv
import anthropic
load_dotenv()

app = FastAPI(title="GPS IA Platform")
API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")

SYSTEM_PROMPTS = {
    "metrebot": "Tu es directeur technique et commercial chez Global Pipeline Services (GPS), Abidjan. Analyse cette demande de cotation. Genere : **Resume du projet**, **DQE** (tableau Designation|Unite|Quantite|Remarques), **Observations techniques**, **Questions au client**, **Avis GPS**.",
    "techdoc":  "Tu es expert tuyauterie industrielle chez GPS Abidjan. Analyse ce document technique. Genere : **Resume**, **Registre equipements** (tableau Tag|Type|Specification|Criticite), **Specifications cles** (tableau Categorie|Valeur|Norme), **Exigences QHSE** (tableau Type|Exigence|Niveau), **Risques** (tableau Risque|Niveau|Recommandation), **Points de vigilance**.",
    "rapport":  "Tu es assistant technique senior chez GPS Abidjan. Analyse ces donnees de chantier. Genere : **Synthese executive** (3 phrases), **Avancement par lot** (tableau Lot|Prevu %|Reel %|Ecart|Statut), **Ressources**, **QHSE**, **Points d attention**, **Actions semaine suivante**.",
    "planning": "Tu es expert planification chantiers pipeline chez GPS Abidjan. Analyse ces donnees. Genere : **Resume**, **Planning** (tableau Lot|S.debut|S.fin|Duree|Responsable|Avancement %), **Chemin critique**, **Alertes**, **Recommandations** (tableau Priorite|Action|Impact).",
    "qhse":     "Tu es expert QHSE chantiers Oil & Gas chez GPS Abidjan. Analyse ces donnees. Genere : **Bilan securite**, **Registre incidents** (tableau Ref|Type|Date|Zone|Description|Criticite), **Matrice risques** (tableau Zone|Activite|Danger|PxG|Niveau|Mesures manquantes), **Plan d actions** (tableau Reference|Action|Responsable|Delai|Priorite), **Brief securite** (texte a lire aux equipes).",
}

class Demande(BaseModel):
    agent: str
    contenu: str

class Resultat(BaseModel):
    texte: str

@app.post("/analyser", response_model=Resultat)
async def analyser(demande: Demande):
    if not API_KEY:
        raise HTTPException(status_code=500, detail="ANTHROPIC_API_KEY non configuree sur Render.")
    if demande.agent not in SYSTEM_PROMPTS:
        raise HTTPException(status_code=400, detail=f"Agent inconnu : {demande.agent}")
    if not demande.contenu.strip():
        raise HTTPException(status_code=400, detail="Contenu vide.")
    if len(demande.contenu) > 20000:
        raise HTTPException(status_code=400, detail="Document trop long (max 20 000 caracteres).")
    try:
        client = anthropic.Anthropic(api_key=API_KEY)
        rep = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=2500,
            system=SYSTEM_PROMPTS[demande.agent],
            messages=[{"role": "user", "content": f"Document a analyser :\n\n{demande.contenu}"}]
        )
        return Resultat(texte=rep.content[0].text)
    except anthropic.AuthenticationError:
        raise HTTPException(status_code=401, detail="Cle API invalide.")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/health")
async def health():
    return {"status": "ok", "api_key": bool(API_KEY)}

app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/")
async def root():
    return FileResponse("static/index.html")
