import re
from datetime import datetime
from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel
from sqlalchemy import text, func
from sqlalchemy.orm import Session

from database import get_db
from models import Association, Membre, Cotisation

router = APIRouter(prefix="/public/membre", tags=["Espace Membre"])

NOMS_MOIS = {
    1: "Janvier", 2: "Février", 3: "Mars", 4: "Avril",
    5: "Mai", 6: "Juin", 7: "Juillet", 8: "Août",
    9: "Septembre", 10: "Octobre", 11: "Novembre", 12: "Décembre"
}

class MembreConsultationRequest(BaseModel):
    matricule: str
    telephone: str
    annee: int | None = None

def _normaliser_tel(tel: str) -> str:
    return re.sub(r"[\s\-\.\(\)]", "", (tel or "").strip())

@router.post("/consultation")
def consulter_situation_membre(data: MembreConsultationRequest, db: Session = Depends(get_db)):
    mat_clean = (data.matricule or "").strip().upper()
    tel_clean = _normaliser_tel(data.telephone)

    if not mat_clean or not tel_clean:
        raise HTTPException(status_code=400, detail="Veuillez renseigner votre matricule et votre numéro de téléphone.")

    candidats = (
        db.query(Membre)
        .filter(func.upper(Membre.matricule) == mat_clean)
        .all()
    )

    membre_trouve = None
    for m in candidats:
        if m.telephone and _normaliser_tel(m.telephone) == tel_clean:
            membre_trouve = m
            break

    if not membre_trouve:
        raise HTTPException(status_code=401, detail="Matricule ou numéro de téléphone incorrect.")

    asso = db.query(Association).filter(Association.id == membre_trouve.association_id).first()
    if not asso or asso.statut != "ACTIF":
        raise HTTPException(status_code=403, detail="L'espace de consultation de cette association n'est pas actif.")

    maintenant = datetime.now()
    annee_cible = data.annee or maintenant.year

    cotisations = (
        db.query(Cotisation)
        .filter(
            Cotisation.association_id == asso.id,
            Cotisation.membre_id == membre_trouve.id,
            Cotisation.annee == annee_cible
        )
        .all()
    )
    paiements_par_mois = {c.mois: c for c in cotisations}

    detail_mois = []
    mois_payes = 0
    mois_retard = 0
    total_paye_annee = 0.0

    for num_mois in range(1, 13):
        cot = paiements_par_mois.get(num_mois)
        if cot:
            montant = float(cot.montant)
            statut_mois = "PAYE"
            mois_payes += 1
            total_paye_annee += montant
            date_p = str(cot.date_paiement) if cot.date_paiement else None
            mode_p = cot.mode_paiement
        else:
            montant = 0.0
            date_p = None
            mode_p = None
            if annee_cible < maintenant.year or (annee_cible == maintenant.year and num_mois <= maintenant.month):
                statut_mois = "EN_RETARD"
                mois_retard += 1
            else:
                statut_mois = "A_VENIR"

        detail_mois.append({
            "mois": num_mois,
            "nom_mois": NOMS_MOIS[num_mois],
            "montant_paye": montant,
            "statut": statut_mois,
            "date_paiement": date_p,
            "mode_paiement": mode_p,
        })

    balance_row = db.execute(
        text("SELECT * FROM vue_balances_associations WHERE association_id = :asso_id"),
        {"asso_id": asso.id}
    ).mappings().first()

    cot_defaut = float(asso.cotisation_mensuelle_defaut or 0)

    return {
        "association": {
            "nom": asso.nom,
            "sigle": asso.sigle,
            "devise": asso.devise,
            "cotisation_mensuelle_defaut": cot_defaut,
        },
        "membre": {
            "matricule": membre_trouve.matricule,
            "nom": membre_trouve.nom,
            "prenoms": membre_trouve.prenoms,
            "statut": membre_trouve.statut,
            "date_adhesion": str(membre_trouve.date_adhesion),
        },
        "caisse_association": {
            "solde_actuel": float(balance_row["solde_actuel"]) if balance_row else 0.0,
            "total_cotisations": float(balance_row["total_cotisations"]) if balance_row else 0.0,
            "total_dons": float(balance_row["total_dons"]) if balance_row else 0.0,
            "total_depenses": float(balance_row["total_depenses"]) if balance_row else 0.0,
        },
        "annee": annee_cible,
        "resume_membre": {
            "mois_payes": mois_payes,
            "mois_retard": mois_retard,
            "total_paye_annee": total_paye_annee,
            "montant_retard_estime": mois_retard * cot_defaut,
        },
        "mois": detail_mois,
    }
