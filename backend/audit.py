from fastapi import APIRouter, Depends
from sqlalchemy import Column, Integer, String, Text, DateTime, func
from sqlalchemy.orm import Session

from database import Base, get_db
from models import Utilisateur
from auth import require_active_association

class JournalAudit(Base):
    __tablename__ = "journal_audit"
    __table_args__ = {"extend_existing": True}

    id = Column(Integer, primary_key=True, index=True)
    association_id = Column(Integer, nullable=True, index=True)
    utilisateur_id = Column(Integer, nullable=True)
    utilisateur_nom = Column(String(150), nullable=False)
    utilisateur_role = Column(String(50), nullable=False)
    action = Column(String(80), nullable=False, index=True)
    details = Column(Text, nullable=False)
    created_at = Column(DateTime(timezone=True), server_default=func.now(), nullable=False)

def init_audit_table(engine):
    JournalAudit.__table__.create(bind=engine, checkfirst=True)

def enregistrer_audit(
    db: Session,
    user: Utilisateur,
    action: str,
    details: str,
    association_id: int | None = None
):
    asso_id = association_id if association_id is not None else user.association_id
    if asso_id is None:
        return
    log = JournalAudit(
        association_id=asso_id,
        utilisateur_id=user.id,
        utilisateur_nom=user.nom_complet,
        utilisateur_role=user.role,
        action=action,
        details=details,
    )
    db.add(log)

router = APIRouter(prefix="/audit", tags=["Audit"])

@router.get("")
def lister_journal_audit(
    action: str = "",
    limit: int = 150,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    query = db.query(JournalAudit).filter(JournalAudit.association_id == user.association_id)
    if action:
        query = query.filter(JournalAudit.action == action)
    logs = query.order_by(JournalAudit.created_at.desc(), JournalAudit.id.desc()).limit(limit).all()
    return [
        {
            "id": l.id,
            "utilisateur_nom": l.utilisateur_nom,
            "utilisateur_role": l.utilisateur_role,
            "action": l.action,
            "details": l.details,
            "created_at": l.created_at,
        }
        for l in logs
    ]
