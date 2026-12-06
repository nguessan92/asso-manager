import os
from datetime import datetime, timedelta, timezone
import bcrypt
import jwt
from fastapi import Depends, HTTPException, status
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from sqlalchemy.orm import Session
from database import get_db
from models import Utilisateur, Association

SECRET_KEY = os.getenv("JWT_SECRET", "CLE_SECRETE_A_CHANGER_EN_PRODUCTION_2026")
ALGORITHM = "HS256"
security = HTTPBearer()

def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")

def verify_password(plain_password: str, hashed_password: str) -> bool:
    return bcrypt.checkpw(plain_password.encode("utf-8"), hashed_password.encode("utf-8"))

def create_access_token(user: Utilisateur) -> str:
    payload = {
        "sub": str(user.id),
        "asso_id": user.association_id,
        "role": user.role,
        "exp": datetime.now(timezone.utc) + timedelta(hours=12),
    }
    return jwt.encode(payload, SECRET_KEY, algorithm=ALGORITHM)

def get_current_user(
    credentials: HTTPAuthorizationCredentials = Depends(security),
    db: Session = Depends(get_db)
) -> Utilisateur:
    try:
        payload = jwt.decode(credentials.credentials, SECRET_KEY, algorithms=[ALGORITHM])
        user_id = int(payload["sub"])
    except Exception:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="Token invalide ou expiré")

    user = db.query(Utilisateur).filter(Utilisateur.id == user_id, Utilisateur.actif == True).first()
    if not user:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="Utilisateur introuvable ou inactif")
    return user

def require_active_association(
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
) -> Utilisateur:
    if not user.association_id:
        raise HTTPException(status_code=403, detail="Action réservée au compte d'une association")
    asso = db.query(Association).filter(Association.id == user.association_id).first()
    if not asso or asso.statut != "ACTIF":
        raise HTTPException(status_code=403, detail="Compte association en attente de validation ou suspendu")
    return user
