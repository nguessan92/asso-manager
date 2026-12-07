from fastapi.staticfiles import StaticFiles
from exports import router as exports_router
import csv
import io
import re
import unicodedata
from contextlib import asynccontextmanager
from pathlib import Path
from typing import List
import openpyxl
from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from sqlalchemy import text, func
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session

from database import get_db, SessionLocal, engine
from models import Association, Utilisateur, Membre, Cotisation, Don, Depense
from schemas import (
    AssociationInscription, LoginRequest, TokenResponse,
    ChangePasswordRequest, ForgotPasswordRequest, AdminResetPasswordRequest,
    BureauAdminCreate, MembreCreate, MembreOut, CotisationCreate, DonCreate, DepenseCreate, BalanceOut
)
from auth import hash_password, verify_password, create_access_token, get_current_user, require_active_association
from audit import router as audit_router, enregistrer_audit, init_audit_table
from membre_portal import router as membre_portal_router

@asynccontextmanager
async def lifespan(app: FastAPI):
    init_sql = Path(__file__).resolve().parent.parent / "db" / "init.sql"
    if init_sql.exists():
        with engine.begin() as conn:
            existe = conn.execute(text("SELECT to_regclass('public.associations')")).scalar()
            if not existe:
                conn.exec_driver_sql(init_sql.read_text(encoding="utf-8"))
    init_audit_table(engine)
    db = SessionLocal()
    try:
        admin_existe = db.query(Utilisateur).filter(Utilisateur.role == "SUPER_ADMIN").first()
        if not admin_existe:
            super_admin = Utilisateur(
                association_id=None,
                nom_complet="Super Administrateur",
                email="superadmin@assomanager.com",
                mot_de_passe_hash=hash_password("Admin2026!"),
                role="SUPER_ADMIN"
            )
            db.add(super_admin)
            db.commit()
    finally:
        db.close()
    yield

app = FastAPI(title="AssoManager API - Plateforme Multi-Associations", lifespan=lifespan)
app.include_router(audit_router)
app.include_router(membre_portal_router)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# --- OUTILS ---

def obtenir_prefixe_association(asso: Association) -> str:
    base = (asso.sigle or "").strip()
    if not base:
        mots = re.sub(r"[^A-Za-z0-9\s]", "", unicodedata.normalize("NFKD", asso.nom)).split()
        base = "".join(m[0] for m in mots[:4]) if len(mots) >= 2 else (mots[0][:4] if mots else "ASSO")
    nettoye = unicodedata.normalize("NFKD", base).encode("ascii", "ignore").decode("ascii")
    nettoye = re.sub(r"[^A-Za-z0-9]", "", nettoye).upper()
    return nettoye or "ASSO"

def obtenir_dernier_numero_matricule(db: Session, association_id: int, prefixe: str) -> int:
    existants = (
        db.query(Membre.matricule)
        .filter(
            Membre.association_id == association_id,
            Membre.matricule.like(f"{prefixe}-%")
        )
        .all()
    )
    max_num = 0
    for (mat,) in existants:
        if mat and "-" in mat:
            suffixe = mat.rsplit("-", 1)[1]
            if suffixe.isdigit():
                max_num = max(max_num, int(suffixe))
    return max_num

def normaliser_telephone(tel: str) -> str:
    return re.sub(r"[\s\-\.\(\)]", "", (tel or "").strip())

# --- 1. AUTHENTIFICATION, PROFILS & MOTS DE PASSE ---

@app.post("/auth/inscription-association", status_code=201)
def inscrire_association(data: AssociationInscription, db: Session = Depends(get_db)):
    if db.query(Utilisateur).filter(Utilisateur.email == data.admin_email).first():
        raise HTTPException(status_code=400, detail="Cet email est déjà utilisé")

    nouvelle_asso = Association(
        nom=data.nom_association,
        sigle=data.sigle,
        devise=data.devise,
        cotisation_mensuelle_defaut=data.cotisation_mensuelle_defaut,
        statut="EN_ATTENTE"
    )
    db.add(nouvelle_asso)
    db.flush()

    admin_asso = Utilisateur(
        association_id=nouvelle_asso.id,
        nom_complet=data.admin_nom_complet,
        email=data.admin_email,
        telephone=data.admin_telephone,
        mot_de_passe_hash=hash_password(data.admin_mot_de_passe),
        role="ADMIN_ASSO"
    )
    db.add(admin_asso)
    db.commit()
    return {
        "message": "Association enregistrée. En attente de validation par l'administrateur de la plateforme.",
        "association_id": nouvelle_asso.id
    }

@app.post("/auth/login", response_model=TokenResponse)
def login(data: LoginRequest, db: Session = Depends(get_db)):
    user = db.query(Utilisateur).filter(Utilisateur.email == data.email).first()
    if not user or not verify_password(data.mot_de_passe, user.mot_de_passe_hash):
        raise HTTPException(status_code=401, detail="Identifiants incorrects")
    return TokenResponse(
        access_token=create_access_token(user),
        role=user.role,
        association_id=user.association_id
    )

@app.get("/auth/profils-admin")
def lister_profils_admin_connecte(
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role == "SUPER_ADMIN":
        profils = (
            db.query(Utilisateur)
            .filter(Utilisateur.role == "SUPER_ADMIN")
            .order_by(Utilisateur.id.asc())
            .all()
        )
    else:
        profils = (
            db.query(Utilisateur)
            .filter(Utilisateur.association_id == user.association_id)
            .order_by(Utilisateur.id.asc())
            .all()
        )

    return {
        "utilisateur_courant": {
            "id": user.id,
            "nom_complet": user.nom_complet,
            "email": user.email,
            "telephone": user.telephone,
            "role": user.role,
        },
        "profils_admin": [
            {
                "id": p.id,
                "nom_complet": p.nom_complet,
                "email": p.email,
                "telephone": p.telephone,
                "role": p.role,
                "actif": p.actif,
            }
            for p in profils
        ],
    }

@app.post("/association/profils-admin", status_code=201)
def ajouter_profil_admin_bureau(
    data: BureauAdminCreate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    if user.role != "ADMIN_ASSO":
        raise HTTPException(status_code=403, detail="Seul l'administrateur principal peut créer des profils admin")
    if data.role not in ("ADMIN_ASSO", "TRESORIER", "SECRETAIRE"):
        raise HTTPException(status_code=400, detail="Profil invalide (ADMIN_ASSO, TRESORIER ou SECRETAIRE)")
    if db.query(Utilisateur).filter(Utilisateur.email == data.email).first():
        raise HTTPException(status_code=400, detail="Cet email est déjà utilisé")

    nouveau_profil = Utilisateur(
        association_id=user.association_id,
        nom_complet=data.nom_complet,
        email=data.email,
        telephone=data.telephone,
        mot_de_passe_hash=hash_password(data.mot_de_passe),
        role=data.role
    )
    db.add(nouveau_profil)
    enregistrer_audit(db, user, 'CREATION_PROFIL_BUREAU', f'Création du profil {data.role} pour {data.nom_complet} ({data.email})')
    db.commit()
    return {"message": f"Profil {data.role} créé pour {data.nom_complet}"}

@app.post("/auth/changer-mot-de-passe")
def changer_mot_de_passe(
    data: ChangePasswordRequest,
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if not verify_password(data.ancien_mot_de_passe, user.mot_de_passe_hash):
        raise HTTPException(status_code=400, detail="L'ancien mot de passe est incorrect")
    user.mot_de_passe_hash = hash_password(data.nouveau_mot_de_passe)
    enregistrer_audit(db, user, 'CHANGEMENT_MOT_DE_PASSE', 'Modification personnelle du mot de passe')
    db.commit()
    return {"message": "Votre mot de passe a été modifié avec succès"}

@app.post("/auth/reinitialiser-mot-de-passe")
def reinitialiser_mot_de_passe(data: ForgotPasswordRequest, db: Session = Depends(get_db)):
    user = db.query(Utilisateur).filter(Utilisateur.email == data.email).first()
    if not user or not user.telephone:
        raise HTTPException(
            status_code=400,
            detail="Aucun numéro de téléphone associé à ce compte. Contactez l'administrateur de la plateforme."
        )
    if normaliser_telephone(user.telephone) != normaliser_telephone(data.telephone):
        raise HTTPException(status_code=400, detail="Email ou numéro de téléphone incorrect")
    user.mot_de_passe_hash = hash_password(data.nouveau_mot_de_passe)
    enregistrer_audit(db, user, 'CHANGEMENT_MOT_DE_PASSE', 'Modification personnelle du mot de passe')
    db.commit()
    return {"message": "Mot de passe réinitialisé avec succès. Vous pouvez vous connecter."}

# --- 2. SUPER ADMIN (GESTION DES COMPTES CLIENTS) ---

@app.get("/super-admin/associations")
def lister_associations(
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role != "SUPER_ADMIN":
        raise HTTPException(status_code=403, detail="Accès réservé au Super Admin")
    assos = db.query(Association).order_by(Association.created_at.desc()).all()
    resultat = []
    for a in assos:
        nb_membres = db.query(func.count(Membre.id)).filter(Membre.association_id == a.id).scalar() or 0
        admin_user = (
            db.query(Utilisateur)
            .filter(Utilisateur.association_id == a.id)
            .order_by(Utilisateur.id.asc())
            .first()
        )
        resultat.append({
            "id": a.id,
            "nom": a.nom,
            "sigle": a.sigle,
            "devise": a.devise,
            "cotisation_mensuelle_defaut": float(a.cotisation_mensuelle_defaut),
            "statut": a.statut,
            "created_at": a.created_at,
            "nombre_membres": nb_membres,
            "admin_id": admin_user.id if admin_user else None,
            "admin_nom": admin_user.nom_complet if admin_user else "-",
            "admin_email": admin_user.email if admin_user else "-",
            "admin_telephone": admin_user.telephone if admin_user else "-",
        })
    return resultat

@app.get("/super-admin/associations/{association_id}/details")
def details_association(
    association_id: int,
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role != "SUPER_ADMIN":
        raise HTTPException(status_code=403, detail="Accès réservé au Super Admin")
    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    nb_membres = db.query(func.count(Membre.id)).filter(Membre.association_id == asso.id).scalar() or 0
    utilisateurs = (
        db.query(Utilisateur)
        .filter(Utilisateur.association_id == asso.id)
        .order_by(Utilisateur.id.asc())
        .all()
    )
    balance = db.execute(
        text("SELECT * FROM vue_balances_associations WHERE association_id = :asso_id"),
        {"asso_id": asso.id}
    ).mappings().first()

    return {
        "association": {
            "id": asso.id,
            "nom": asso.nom,
            "sigle": asso.sigle,
            "devise": asso.devise,
            "cotisation_mensuelle_defaut": float(asso.cotisation_mensuelle_defaut),
            "statut": asso.statut,
            "created_at": asso.created_at,
            "nombre_membres": nb_membres,
        },
        "utilisateurs": [
            {
                "id": u.id,
                "nom_complet": u.nom_complet,
                "email": u.email,
                "telephone": u.telephone,
                "role": u.role,
                "actif": u.actif,
            }
            for u in utilisateurs
        ],
        "finances": {
            "total_cotisations": float(balance["total_cotisations"]) if balance else 0.0,
            "total_dons": float(balance["total_dons"]) if balance else 0.0,
            "total_depenses": float(balance["total_depenses"]) if balance else 0.0,
            "solde_actuel": float(balance["solde_actuel"]) if balance else 0.0,
        }
    }

@app.post("/super-admin/utilisateurs/{user_id}/reset-password")
def admin_reset_password(
    user_id: int,
    data: AdminResetPasswordRequest,
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role != "SUPER_ADMIN":
        raise HTTPException(status_code=403, detail="Accès réservé au Super Admin")
    cible = db.query(Utilisateur).filter(Utilisateur.id == user_id).first()
    if not cible:
        raise HTTPException(status_code=404, detail="Compte utilisateur introuvable")
    cible.mot_de_passe_hash = hash_password(data.nouveau_mot_de_passe)
    db.commit()
    return {"message": f"Mot de passe réinitialisé avec succès pour {cible.nom_complet}"}

@app.patch("/super-admin/associations/{association_id}/statut")
def changer_statut_association(
    association_id: int,
    statut: str,
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role != "SUPER_ADMIN":
        raise HTTPException(status_code=403, detail="Accès réservé au Super Admin")
    if statut not in ("EN_ATTENTE", "ACTIF", "SUSPENDU"):
        raise HTTPException(status_code=400, detail="Statut invalide")

    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")
    asso.statut = statut
    db.commit()
    return {"association_id": asso.id, "nouveau_statut": asso.statut}

# --- 3. GESTION DES MEMBRES & IMPORT EXCEL/CSV ---

@app.post("/membres", response_model=MembreOut, status_code=201)
def ajouter_membre(
    data: MembreCreate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    payload = data.model_dump()
    matricule_saisi = (payload.get("matricule") or "").strip()

    if not matricule_saisi:
        asso = db.query(Association).filter(Association.id == user.association_id).first()
        prefixe = obtenir_prefixe_association(asso)
        prochain_num = obtenir_dernier_numero_matricule(db, user.association_id, prefixe) + 1
        payload["matricule"] = f"{prefixe}-{prochain_num:04d}"
    else:
        payload["matricule"] = matricule_saisi

    membre = Membre(association_id=user.association_id, **payload)
    db.add(membre)
    enregistrer_audit(db, user, 'AJOUT_MEMBRE', f'Inscription de {payload["nom"]} {payload["prenoms"]} ({payload["matricule"]})')
    try:
        db.commit()
        db.refresh(membre)
    except IntegrityError:
        db.rollback()
        raise HTTPException(status_code=400, detail="Ce matricule existe déjà dans votre association")
    return membre

@app.post("/membres/import", status_code=201)
async def importer_membres(
    file: UploadFile = File(...),
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    contenu = await file.read()
    nom_fichier = (file.filename or "").lower()
    lignes = []

    if nom_fichier.endswith(".xlsx"):
        wb = openpyxl.load_workbook(io.BytesIO(contenu), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            raise HTTPException(status_code=400, detail="Le fichier Excel est vide")
        entetes = [str(c).strip().lower() if c else "" for c in rows[0]]
        for r in rows[1:]:
            lignes.append(dict(zip(entetes, r)))
    elif nom_fichier.endswith(".csv"):
        try:
            texte = contenu.decode("utf-8-sig")
        except UnicodeDecodeError:
            texte = contenu.decode("latin-1")
        premiere_ligne = texte.splitlines()[0] if texte.splitlines() else ""
        separateur = ";" if ";" in premiere_ligne else ","
        reader = csv.DictReader(io.StringIO(texte), delimiter=separateur)
        for r in reader:
            lignes.append({k.strip().lower(): v for k, v in r.items() if k})
    else:
        raise HTTPException(status_code=400, detail="Format non supporté. Utilisez un fichier .xlsx ou .csv")

    asso = db.query(Association).filter(Association.id == user.association_id).first()
    prefixe = obtenir_prefixe_association(asso)
    compteur = obtenir_dernier_numero_matricule(db, user.association_id, prefixe)

    matricules_existants = {
        m.matricule for m in db.query(Membre.matricule)
        .filter(Membre.association_id == user.association_id, Membre.matricule.isnot(None))
        .all()
    }

    ajoutes = 0
    ignores = 0

    for ligne in lignes:
        nom = str(ligne.get("nom") or "").strip()
        prenoms = str(ligne.get("prenoms") or ligne.get("prenom") or "").strip()
        if not nom or not prenoms:
            ignores += 1
            continue

        matricule = str(ligne.get("matricule") or "").strip()
        if not matricule:
            compteur += 1
            matricule = f"{prefixe}-{compteur:04d}"
            while matricule in matricules_existants:
                compteur += 1
                matricule = f"{prefixe}-{compteur:04d}"
        elif matricule in matricules_existants:
            ignores += 1
            continue

        telephone = str(ligne.get("telephone") or ligne.get("tel") or "").strip() or None
        email = str(ligne.get("email") or "").strip() or None

        db.add(Membre(
            association_id=user.association_id,
            matricule=matricule,
            nom=nom,
            prenoms=prenoms,
            telephone=telephone,
            email=email
        ))
        matricules_existants.add(matricule)
        ajoutes += 1

    if ajoutes > 0:
        enregistrer_audit(db, user, 'IMPORT_MEMBRES', f'Importation massive de {ajoutes} membre(s) depuis {file.filename}')
    db.commit()
    return {
        "message": "Importation terminée",
        "membres_importes": ajoutes,
        "lignes_ignorees": ignores
    }

@app.get("/membres", response_model=List[MembreOut])
def lister_membres(
    recherche: str = "",
    skip: int = 0,
    limit: int = 100,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    query = db.query(Membre).filter(Membre.association_id == user.association_id)
    if recherche:
        terme = f"%{recherche}%"
        query = query.filter(
            (Membre.nom.ilike(terme)) | (Membre.prenoms.ilike(terme)) | (Membre.matricule.ilike(terme))
        )
    return query.order_by(Membre.id.desc()).offset(skip).limit(limit).all()

# --- 4. COTISATIONS, GRILLE ANNUELLE, DONS, DÉPENSES & BALANCE ---

@app.post("/cotisations", status_code=201)
def enregistrer_cotisation(
    data: CotisationCreate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    membre = db.query(Membre).filter(
        Membre.id == data.membre_id,
        Membre.association_id == user.association_id
    ).first()
    if not membre:
        raise HTTPException(status_code=404, detail="Membre introuvable dans votre association")

    cotisation = Cotisation(
        association_id=user.association_id,
        enregistre_par=user.id,
        **data.model_dump(exclude_none=True)
    )
    db.add(cotisation)
    enregistrer_audit(db, user, 'ENCAISSEMENT_COTISATION', f'Cotisation {data.mois:02d}/{data.annee} de {data.montant} ({data.mode_paiement}) pour {membre.nom} {membre.prenoms} [{membre.matricule}]')
    try:
        db.commit()
    except IntegrityError:
        db.rollback()
        raise HTTPException(status_code=400, detail="La cotisation pour ce mois est déjà enregistrée pour ce membre")
    return {"message": "Cotisation enregistrée avec succès"}

@app.get("/cotisations/grille/{annee}")
def grille_cotisations_annuelle(
    annee: int,
    recherche: str = "",
    skip: int = 0,
    limit: int = 100,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    query = db.query(Membre).filter(Membre.association_id == user.association_id)
    if recherche:
        terme = f"%{recherche}%"
        query = query.filter(
            (Membre.nom.ilike(terme)) | (Membre.prenoms.ilike(terme)) | (Membre.matricule.ilike(terme))
        )
    membres = query.order_by(Membre.matricule.asc(), Membre.nom.asc()).offset(skip).limit(limit).all()
    membre_ids = [m.id for m in membres]

    cotisations = db.query(Cotisation).filter(
        Cotisation.association_id == user.association_id,
        Cotisation.annee == annee,
        Cotisation.membre_id.in_(membre_ids) if membre_ids else False
    ).all()

    paiements_map = {}
    for c in cotisations:
        paiements_map.setdefault(c.membre_id, {})[c.mois] = float(c.montant)

    resultat = []
    for m in membres:
        mois_membre = {mois: paiements_map.get(m.id, {}).get(mois, 0.0) for mois in range(1, 13)}
        resultat.append({
            "membre_id": m.id,
            "matricule": m.matricule,
            "nom_complet": f"{m.nom} {m.prenoms}",
            "mois": mois_membre,
            "total_annuel": sum(mois_membre.values())
        })

    # Calcul des totaux mensuels globaux de l'association sur l'année
    totaux_rows = (
        db.query(Cotisation.mois, func.coalesce(func.sum(Cotisation.montant), 0))
        .filter(
            Cotisation.association_id == user.association_id,
            Cotisation.annee == annee
        )
        .group_by(Cotisation.mois)
        .all()
    )
    totaux_mensuels = {mois: 0.0 for mois in range(1, 13)}
    for mois_num, somme in totaux_rows:
        if 1 <= mois_num <= 12:
            totaux_mensuels[mois_num] = float(somme)

    return {
        "annee": annee,
        "membres": resultat,
        "totaux_mensuels": totaux_mensuels,
        "total_general_annuel": sum(totaux_mensuels.values())
    }

@app.post("/dons", status_code=201)
def enregistrer_don(
    data: DonCreate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    don = Don(
        association_id=user.association_id,
        enregistre_par=user.id,
        **data.model_dump(exclude_none=True)
    )
    db.add(don)
    enregistrer_audit(db, user, 'ENREGISTREMENT_DON', f'Don de {data.montant} reçu de {data.donateur_nom}' + (f' ({data.motif})' if data.motif else ''))
    db.commit()
    return {"message": "Don enregistré avec succès"}

@app.get("/dons")
def lister_dons(
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    return (
        db.query(Don)
        .filter(Don.association_id == user.association_id)
        .order_by(Don.date_don.desc(), Don.id.desc())
        .limit(100)
        .all()
    )

@app.post("/depenses", status_code=201)
def enregistrer_depense(
    data: DepenseCreate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    depense = Depense(
        association_id=user.association_id,
        enregistre_par=user.id,
        **data.model_dump(exclude_none=True)
    )
    db.add(depense)
    enregistrer_audit(db, user, 'ENREGISTREMENT_DEPENSE', f'Dépense [{data.categorie}] de {data.montant} : {data.libelle}')
    db.commit()
    return {"message": "Dépense enregistrée avec succès"}

@app.get("/depenses")
def lister_depenses(
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    return (
        db.query(Depense)
        .filter(Depense.association_id == user.association_id)
        .order_by(Depense.date_depense.desc(), Depense.id.desc())
        .limit(100)
        .all()
    )

@app.get("/balance", response_model=BalanceOut)
def consulter_balance(
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    row = db.execute(
        text("SELECT * FROM vue_balances_associations WHERE association_id = :asso_id"),
        {"asso_id": user.association_id}
    ).mappings().first()
    if not row:
        raise HTTPException(status_code=404, detail="Balance introuvable")
    nb_membres = (
        db.query(func.count(Membre.id))
        .filter(Membre.association_id == user.association_id)
        .scalar()
        or 0
    )
    data = dict(row)
    data["nombre_membres"] = nb_membres
    return data

app.include_router(exports_router)


# --- MONTAGE DES FICHIERS STATIQUES (IMAGES, CSS, JS) ---
app.mount("/static", StaticFiles(directory=str(Path(__file__).resolve().parent.parent / "frontend")), name="static")

FRONTEND_FILE = Path(__file__).resolve().parent.parent / "frontend" / "index.html"

@app.get("/", include_in_schema=False)
def servir_interface():
    return FileResponse(FRONTEND_FILE)

from pydantic import BaseModel
from typing import Optional

# --- Schémas Pydantic pour la validation du corps des requêtes (PUT) ---
class MembreUpdate(BaseModel):
    nom: str
    prenoms: str
    telephone: Optional[str] = None
    email: Optional[str] = None
    statut: str = "ACTIF"

class DonUpdate(BaseModel):
    donateur_nom: str
    montant: float
    motif: Optional[str] = None

class DepenseUpdate(BaseModel):
    libelle: str
    categorie: str
    montant: float
    beneficiaire: Optional[str] = None


# --- Endpoints de modification ---

@app.put("/membres/{membre_id}")
def modifier_membre(
    membre_id: int,
    data: MembreUpdate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    m = db.query(Membre).filter(Membre.id == membre_id, Membre.association_id == user.association_id).first()
    if not m:
        raise HTTPException(status_code=404, detail="Membre introuvable")
    
    m.nom = data.nom
    m.prenoms = data.prenoms
    m.telephone = data.telephone
    m.email = data.email.strip() if data.email and data.email.strip() else None
    m.statut = data.statut.upper()
    db.commit()
    enregistrer_audit(db, user, "MODIFICATION_MEMBRE", f"Mise à jour du membre {data.nom} {data.prenoms}")
    return {"message": "Membre mis à jour avec succès"}

@app.put("/dons/{don_id}")
def modifier_don(
    don_id: int,
    data: DonUpdate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    d = db.query(Don).filter(Don.id == don_id, Don.association_id == user.association_id).first()
    if not d:
        raise HTTPException(status_code=404, detail="Don introuvable")
    
    d.donateur_nom = data.donateur_nom
    d.montant = data.montant
    d.motif = data.motif
    db.commit()
    enregistrer_audit(db, user, "MODIFICATION_DON", f"Mise à jour du don de {data.donateur_nom} ({data.montant})")
    return {"message": "Don mis à jour avec succès"}

@app.put("/depenses/{depense_id}")
def modifier_depense(
    depense_id: int,
    data: DepenseUpdate,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    dep = db.query(Depense).filter(Depense.id == depense_id, Depense.association_id == user.association_id).first()
    if not dep:
        raise HTTPException(status_code=404, detail="Dépense introuvable")
    
    dep.libelle = data.libelle
    dep.categorie = data.categorie
    dep.montant = data.montant
    dep.beneficiaire = data.beneficiaire
    db.commit()
    enregistrer_audit(db, user, "MODIFICATION_DEPENSE", f"Mise à jour de la dépense {data.libelle}")
    return {"message": "Dépense mise à jour avec succès"}
@app.patch("/super-admin/utilisateurs/{user_id}/toggle-actif")
def toggle_utilisateur_actif(
    user_id: int,
    user: Utilisateur = Depends(get_current_user),
    db: Session = Depends(get_db)
):
    if user.role != "SUPER_ADMIN":
        raise HTTPException(status_code=403, detail="Accès réservé au Super Admin")
    
    cible = db.query(Utilisateur).filter(Utilisateur.id == user_id).first()
    if not cible:
        raise HTTPException(status_code=404, detail="Compte utilisateur introuvable")
    
    cible.actif = not cible.actif
    db.commit()
    
    etat = "activé" if cible.actif else "désactivé"
    return {"ok": True, "actif": cible.actif, "message": f"Compte de {cible.nom_complet} {etat} avec succès."}
