from datetime import date
from decimal import Decimal
from typing import Optional
from pydantic import BaseModel, EmailStr, Field

class AssociationInscription(BaseModel):
    nom_association: str
    sigle: Optional[str] = None
    devise: str = "XOF"
    cotisation_mensuelle_defaut: Decimal = Field(ge=0)
    admin_nom_complet: str
    admin_email: Optional[str] = None
    admin_telephone: Optional[str] = None
    admin_mot_de_passe: str = Field(min_length=8)

class LoginRequest(BaseModel):
    email: Optional[str] = None
    mot_de_passe: str

class TokenResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    role: str
    association_id: Optional[int]

class ChangePasswordRequest(BaseModel):
    ancien_mot_de_passe: str
    nouveau_mot_de_passe: str = Field(min_length=8)

class ForgotPasswordRequest(BaseModel):
    email: Optional[str] = None
    telephone: str
    nouveau_mot_de_passe: str = Field(min_length=8)

class AdminResetPasswordRequest(BaseModel):
    nouveau_mot_de_passe: str = Field(min_length=8)

class BureauAdminCreate(BaseModel):
    nom_complet: str
    email: Optional[str] = None
    telephone: Optional[str] = None
    role: str = "TRESORIER"
    mot_de_passe: str = Field(min_length=8)

class MembreConsultationRequest(BaseModel):
    matricule: str
    telephone: str
    annee: Optional[int] = None

class MembreCreate(BaseModel):
    matricule: Optional[str] = None
    nom: str
    prenoms: str
    telephone: Optional[str] = None
    email: Optional[str] = None

class MembreOut(MembreCreate):
    id: int
    statut: str
    date_adhesion: date
    class Config:
        from_attributes = True

class CotisationCreate(BaseModel):
    membre_id: int
    annee: int = Field(ge=2000, le=2100)
    mois: int = Field(ge=1, le=12)
    montant: Decimal = Field(gt=0)
    mode_paiement: str = "ESPECES"
    reference_recu: Optional[str] = None
    date_paiement: Optional[date] = None

class DonCreate(BaseModel):
    membre_id: Optional[int] = None
    donateur_nom: str
    montant: Decimal = Field(gt=0)
    motif: Optional[str] = None
    date_don: Optional[date] = None

class DepenseCreate(BaseModel):
    libelle: str
    categorie: str = "FONCTIONNEMENT"
    montant: Decimal = Field(gt=0)
    beneficiaire: Optional[str] = None
    date_depense: Optional[date] = None

class BalanceOut(BaseModel):
    association_id: int
    association_nom: str
    devise: str
    nombre_membres: int = 0
    total_cotisations: Decimal
    total_dons: Decimal
    total_depenses: Decimal
    solde_actuel: Decimal
