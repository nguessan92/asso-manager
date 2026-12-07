from sqlalchemy import Column, Integer, String, Numeric, Boolean, Date, Text, ForeignKey, DateTime, SmallInteger
from sqlalchemy.sql import func
from database import Base

class Association(Base):
    __tablename__ = "associations"
    id = Column(Integer, primary_key=True, index=True)
    nom = Column(String(150), nullable=False)
    sigle = Column(String(30))
    devise = Column(String(10), nullable=False, default="XOF")
    cotisation_mensuelle_defaut = Column(Numeric(14, 2), nullable=False, default=0)
    statut = Column(String(20), nullable=False, default="EN_ATTENTE")
    created_at = Column(DateTime(timezone=True), server_default=func.now())

class Utilisateur(Base):
    __tablename__ = "utilisateurs"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=True)
    nom_complet = Column(String(150), nullable=False)
    email = Column(String(150), unique=True, nullable=False, index=True)
    telephone = Column(String(30))
    mot_de_passe_hash = Column(Text, nullable=False)
    role = Column(String(20), nullable=False)
    actif = Column(Boolean, nullable=False, default=True)

class Membre(Base):
    __tablename__ = "membres"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=False)
    matricule = Column(String(50))
    nom = Column(String(100), nullable=False)
    prenoms = Column(String(150), nullable=False)
    telephone = Column(String(30))
    email = Column(String(150))
    statut = Column(String(20), nullable=False, default="ACTIF")
    date_adhesion = Column(Date, server_default=func.current_date())

class Cotisation(Base):
    __tablename__ = "cotisations"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=False)
    membre_id = Column(Integer, ForeignKey("membres.id", ondelete="RESTRICT"), nullable=False)
    annee = Column(SmallInteger, nullable=False)
    mois = Column(SmallInteger, nullable=False)
    montant = Column(Numeric(14, 2), nullable=False)
    mode_paiement = Column(String(30), nullable=False, default="ESPECES")
    reference_recu = Column(String(80))
    date_paiement = Column(Date, server_default=func.current_date())
    enregistre_par = Column(Integer, ForeignKey("utilisateurs.id", ondelete="SET NULL"))

class Don(Base):
    __tablename__ = "dons"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=False)
    membre_id = Column(Integer, ForeignKey("membres.id", ondelete="SET NULL"), nullable=True)
    donateur_nom = Column(String(150), nullable=False)
    montant = Column(Numeric(14, 2), nullable=False)
    motif = Column(Text)
    date_don = Column(Date, server_default=func.current_date())
    enregistre_par = Column(Integer, ForeignKey("utilisateurs.id", ondelete="SET NULL"))

class Depense(Base):
    __tablename__ = "depenses"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=False)
    libelle = Column(String(200), nullable=False)
    categorie = Column(String(50), nullable=False, default="FONCTIONNEMENT")
    montant = Column(Numeric(14, 2), nullable=False)
    beneficiaire = Column(String(150))
    justificatif_url = Column(Text)
    date_depense = Column(Date, server_default=func.current_date())
    enregistre_par = Column(Integer, ForeignKey("utilisateurs.id", ondelete="SET NULL"))


class AuditLog(Base):
    __tablename__ = "audit_logs"
    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, ForeignKey("associations.id", ondelete="CASCADE"), nullable=False)
    utilisateur_id = Column(Integer, ForeignKey("utilisateurs.id", ondelete="SET NULL"), nullable=True)
    utilisateur_nom = Column(String(150), nullable=False)
    utilisateur_role = Column(String(50), nullable=False)
    action = Column(String(80), nullable=False)
    entite = Column(String(80), nullable=False)
    details = Column(Text, nullable=False)
    created_at = Column(DateTime, server_default=func.now())
