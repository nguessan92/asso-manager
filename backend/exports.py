import io
from datetime import datetime, date
from typing import Optional
from fastapi import APIRouter, Depends, HTTPException, Query
from fastapi.responses import StreamingResponse
from fpdf import FPDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from sqlalchemy import text, func, extract
from sqlalchemy.orm import Session

from database import get_db
from models import Association, Utilisateur, Membre, Cotisation, Don, Depense
from auth import require_active_association
from audit import enregistrer_audit

ROLES_BUREAU_EXPORTS = {"ADMIN", "ADMIN_ASSO", "PRESIDENT", "TRESORIER", "SECRETAIRE", "BUREAU"}


def require_bureau_export(
    user: Utilisateur = Depends(require_active_association),
) -> Utilisateur:
    role = (user.role or "").strip().upper()
    if role == "MEMBRE" or (role and role not in ROLES_BUREAU_EXPORTS):
        raise HTTPException(
            status_code=403,
            detail="Accès refusé : les exports sont réservés aux membres du bureau.",
        )
    return user


router = APIRouter(
    prefix="/exports",
    tags=["Exports Comptables"],
    dependencies=[Depends(require_bureau_export)],
)

MOIS_COURTS = ["Jan", "Fev", "Mar", "Avr", "Mai", "Juin", "Juil", "Aout", "Sep", "Oct", "Nov", "Dec"]


class AssoPDF(FPDF):
    def __init__(self, footer_left: str = "", *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.footer_left = footer_left
        self.alias_nb_pages()

    def footer(self):
        self.set_y(-11)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(120, 120, 120)
        self.cell(0, 5, _pdf_safe(self.footer_left), align="L")
        self.set_x(self.l_margin)
        self.cell(0, 5, f"Page {self.page_no()}/{{nb}}", align="R")


def _pdf_safe(val) -> str:
    if val is None:
        return "-"
    s = str(val)
    remplacements = {
        "’": "'", "‘": "'", "“": '"', "”": '"',
        "—": "-", "–": "-", "…": "...", "€": "EUR", "\u00a0": " ",
        "•": "-",
    }
    for k, v in remplacements.items():
        s = s.replace(k, v)
    return s.encode("latin-1", errors="replace").decode("latin-1")


def _fmt_num(val) -> str:
    return f"{int(round(float(val or 0))):,}".replace(",", " ")


def _fmt_date(val) -> str:
    if not val:
        return "-"
    if hasattr(val, "strftime"):
        return val.strftime("%d/%m/%Y")
    return str(val)


def _collecter_donnees_grille(
    db: Session,
    association_id: int,
    annee: int,
    mois_debut: int = 1,
    mois_fin: int = 12,
    date_debut: Optional[date] = None,
    date_fin: Optional[date] = None,
):
    if date_debut and date_fin and date_debut > date_fin:
        raise HTTPException(status_code=400, detail="La date de début doit être antérieure ou égale à la date de fin")
    if mois_debut > mois_fin:
        raise HTTPException(status_code=400, detail="Le mois de début doit être antérieur ou égal au mois de fin")

    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    if date_debut and date_debut.year == annee:
        mois_debut = max(mois_debut, date_debut.month)
    if date_fin and date_fin.year == annee:
        mois_fin = min(mois_fin, date_fin.month)
    if mois_debut > mois_fin:
        mois_fin = mois_debut

    mois_indices = list(range(mois_debut, mois_fin + 1))
    mois_labels = [MOIS_COURTS[i - 1] for i in mois_indices]

    membres = (
        db.query(Membre)
        .filter(Membre.association_id == association_id)
        .order_by(Membre.matricule.asc(), Membre.nom.asc())
        .all()
    )
    query_cot = db.query(Cotisation).filter(
        Cotisation.association_id == association_id,
        Cotisation.annee == annee,
        Cotisation.mois >= mois_debut,
        Cotisation.mois <= mois_fin,
    )
    if date_debut:
        query_cot = query_cot.filter(Cotisation.date_paiement >= date_debut)
    if date_fin:
        query_cot = query_cot.filter(Cotisation.date_paiement <= date_fin)
    cotisations = query_cot.all()

    paiements_map = {}
    totaux_mensuels = {m: 0.0 for m in mois_indices}
    for c in cotisations:
        mnt = float(c.montant or 0)
        if mois_debut <= c.mois <= mois_fin:
            membre_mois = paiements_map.setdefault(c.membre_id, {})
            membre_mois[c.mois] = membre_mois.get(c.mois, 0.0) + mnt
            totaux_mensuels[c.mois] += mnt

    lignes = []
    cotisants_par_mois = [0] * len(mois_indices)
    nb_actifs = 0
    for m in membres:
        statut = (m.statut or "ACTIF").upper()
        if statut == "ACTIF":
            nb_actifs += 1
        mois_vals = [paiements_map.get(m.id, {}).get(i, 0.0) for i in mois_indices]
        for idx_m, val_m in enumerate(mois_vals):
            if val_m > 0:
                cotisants_par_mois[idx_m] += 1
        lignes.append({
            "matricule": m.matricule or "-",
            "nom_complet": f"{m.nom} {m.prenoms}",
            "statut": statut,
            "mois": mois_vals,
            "total": sum(mois_vals),
        })

    stats = {
        "total_membres": len(membres),
        "nb_actifs": nb_actifs,
        "nb_inactifs": len(membres) - nb_actifs,
        "cotisants_par_mois": cotisants_par_mois,
        "mois_labels": mois_labels,
        "periode_txt": (
            f" (du {date_debut.strftime('%d/%m/%Y')} au {date_fin.strftime('%d/%m/%Y')})"
            if (date_debut and date_fin)
            else (
                f" (à partir du {date_debut.strftime('%d/%m/%Y')})"
                if date_debut
                else (
                    f" (jusqu'au {date_fin.strftime('%d/%m/%Y')})"
                    if date_fin
                    else ("" if (mois_debut == 1 and mois_fin == 12) else f" ({mois_labels[0]} - {mois_labels[-1]})")
                )
            )
        ),
    }
    return asso, lignes, [totaux_mensuels[i] for i in mois_indices], sum(totaux_mensuels.values()), stats


def _collecter_donnees_bilan(db: Session, association_id: int, annee: int):
    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    balance = db.execute(
        text("SELECT * FROM vue_balances_associations WHERE association_id = :asso_id"),
        {"asso_id": association_id},
    ).mappings().first()

    nb_membres = db.query(func.count(Membre.id)).filter(Membre.association_id == association_id).scalar() or 0
    nb_actifs = (
        db.query(func.count(Membre.id))
        .filter(Membre.association_id == association_id, Membre.statut == "ACTIF")
        .scalar()
        or 0
    )

    cot_stats = (
        db.query(
            func.coalesce(func.sum(Cotisation.montant), 0),
            func.count(Cotisation.id),
        )
        .filter(Cotisation.association_id == association_id, Cotisation.annee == annee)
        .first()
    )
    cot_annee = float(cot_stats[0] or 0)
    nb_cotisations = int(cot_stats[1] or 0)

    dons = (
        db.query(Don)
        .filter(Don.association_id == association_id, extract("year", Don.date_don) == annee)
        .order_by(Don.date_don.asc(), Don.id.asc())
        .all()
    )
    depenses = (
        db.query(Depense)
        .filter(Depense.association_id == association_id, extract("year", Depense.date_depense) == annee)
        .order_by(Depense.date_depense.asc(), Depense.id.asc())
        .all()
    )
    return asso, balance, nb_membres, nb_actifs, cot_annee, nb_cotisations, dons, depenses


# --- 1. EXPORT GRILLE ANNUELLE (EXCEL) ---

@router.get("/grille/{annee}/excel")
def exporter_grille_excel(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso, lignes, totaux_mensuels, total_general, stats = _collecter_donnees_grille(
        db, user.association_id, annee, mois_debut, mois_fin, date_debut, date_fin
    )
    mois_labels = stats["mois_labels"]
    nb_mois = len(mois_labels)
    total_col_idx = 4 + nb_mois
    last_month_letter = get_column_letter(3 + nb_mois)
    total_col_letter = get_column_letter(total_col_idx)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Cotisations {annee}"

    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    sub_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    bold_font = Font(bold=True, size=10)
    inactif_font = Font(color="B91C1C", italic=True, size=9)
    actif_font = Font(color="065F46", bold=True, size=9)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.merge_cells(f"A1:{total_col_letter}1")
    ws["A1"] = f"{asso.nom} ({asso.sigle or 'ASSO'}) — Grille des Cotisations {annee}{stats['periode_txt']} ({asso.devise})"
    ws["A1"].font = Font(bold=True, size=13, color="065F46")

    ws.merge_cells(f"A2:{total_col_letter}2")
    ws["A2"] = (
        f"Généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')} • "
        f"Effectif : {stats['total_membres']} ({stats['nb_actifs']} actif(s), {stats['nb_inactifs']} inactif(s))"
    )
    ws["A2"].font = Font(italic=True, size=9, color="475569")

    entetes = ["Matricule", "Nom & Prénoms", "Statut"] + mois_labels + [f"Total ({asso.devise})"]
    ws.append([])
    ws.append(entetes)
    for col_idx in range(1, total_col_idx + 1):
        cell = ws.cell(row=4, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center" if col_idx >= 3 else "left")
        cell.border = thin_border

    row_num = 5
    for item in lignes:
        formule_total = f"=SUM(D{row_num}:{last_month_letter}{row_num})"
        vals = [item["matricule"], item["nom_complet"], item["statut"]] + item["mois"] + [formule_total]
        ws.append(vals)
        for col_idx in range(1, total_col_idx + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = thin_border
            if col_idx == 3:
                cell.alignment = Alignment(horizontal="center")
                cell.font = actif_font if item["statut"] == "ACTIF" else inactif_font
            elif col_idx >= 4:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            if col_idx == total_col_idx:
                cell.font = bold_font
        row_num += 1

    last_member_row = row_num - 1

    if lignes:
        formules_mois = [
            f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}{last_member_row})"
            for c in range(4, 4 + nb_mois)
        ]
        formule_grand_total = f"=SUM({total_col_letter}5:{total_col_letter}{last_member_row})"
    else:
        formules_mois = [0] * nb_mois
        formule_grand_total = 0

    tot_row = ["", "TOTAL MENSUEL ASSOCIATION", ""] + formules_mois + [formule_grand_total]
    ws.append(tot_row)
    for col_idx in range(1, total_col_idx + 1):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.fill = total_fill
        cell.font = bold_font
        cell.border = thin_border
        if col_idx >= 4:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")

    row_count = row_num + 1
    if lignes:
        formules_nb = [
            f'=COUNTIF({get_column_letter(c)}5:{get_column_letter(c)}{last_member_row}, ">0")'
            for c in range(4, 4 + nb_mois)
        ]
        formule_nb_tot = f'=COUNTIF({total_col_letter}5:{total_col_letter}{last_member_row}, ">0")'
    else:
        formules_nb = [0] * nb_mois
        formule_nb_tot = 0

    nb_row = ["", "MEMBRES AYANT COTISÉ", ""] + formules_nb + [formule_nb_tot]
    ws.append(nb_row)
    for col_idx in range(1, total_col_idx + 1):
        cell = ws.cell(row=row_count, column=col_idx)
        cell.fill = sub_fill
        cell.font = Font(italic=True, bold=True, size=9, color="334155")
        cell.border = thin_border
        if col_idx >= 4:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "D5"
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 12
    for col_idx in range(4, 4 + nb_mois):
        ws.column_dimensions[get_column_letter(col_idx)].width = 12
    ws.column_dimensions[total_col_letter].width = 17

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export Excel de la grille des cotisations {annee}{stats['periode_txt']}")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Grille_Cotisations_{annee}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# --- 2. EXPORT GRILLE ANNUELLE (PDF PAYSAGE) ---

@router.get("/grille/{annee}/pdf")
def exporter_grille_pdf(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso, lignes, totaux_mensuels, total_general, stats = _collecter_donnees_grille(
        db, user.association_id, annee, mois_debut, mois_fin, date_debut, date_fin
    )
    mois_labels = stats["mois_labels"]
    nb_mois = len(mois_labels)

    pdf = AssoPDF(
        footer_left=f"{asso.nom} - Grille des cotisations {annee}{stats['periode_txt']}",
        orientation="L",
        unit="mm",
        format="A4",
    )
    pdf.set_margins(8, 10, 8)
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 7, _pdf_safe(f"{asso.nom} - Grille des Cotisations {annee}{stats['periode_txt']}"), ln=True)

    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(
        0,
        5,
        _pdf_safe(
            f"Devise : {asso.devise} | Effectif : {stats['total_membres']} "
            f"({stats['nb_actifs']} actif(s), {stats['nb_inactifs']} inactif(s)) | "
            f"Edité le {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        ),
        ln=True,
    )
    pdf.ln(3)

    month_w = round(165.6 / nb_mois, 2)
    col_widths = [22, 50, 16] + [month_w] * nb_mois + [27.4]
    headers = ["Matricule", "Membre", "Statut"] + mois_labels + ["Total"]

    def draw_table_header():
        pdf.set_fill_color(6, 95, 70)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 7.5)
        for i, h in enumerate(headers):
            align = "L" if i < 2 else "C"
            pdf.cell(col_widths[i], 7, _pdf_safe(h), border=1, align=align, fill=True)
        pdf.ln()

    draw_table_header()
    pdf.set_text_color(30, 30, 30)
    pdf.set_font("Helvetica", "", 7)

    for idx, item in enumerate(lignes):
        if pdf.get_y() > 184:
            pdf.add_page()
            draw_table_header()
            pdf.set_text_color(30, 30, 30)
            pdf.set_font("Helvetica", "", 7)

        fill = idx % 2 == 1
        pdf.set_fill_color(248, 250, 252)
        pdf.cell(col_widths[0], 6, _pdf_safe(item["matricule"][:13]), border=1, align="L", fill=fill)
        pdf.cell(col_widths[1], 6, _pdf_safe(item["nom_complet"][:29]), border=1, align="L", fill=fill)

        if item["statut"] == "ACTIF":
            pdf.set_text_color(6, 95, 70)
        else:
            pdf.set_text_color(185, 28, 28)
        pdf.cell(col_widths[2], 6, _pdf_safe(item["statut"]), border=1, align="C", fill=fill)
        pdf.set_text_color(30, 30, 30)

        for m_val in item["mois"]:
            txt = _fmt_num(m_val) if m_val > 0 else "-"
            pdf.cell(col_widths[3], 6, txt, border=1, align="R", fill=fill)
        pdf.set_font("Helvetica", "B", 7)
        pdf.cell(col_widths[-1], 6, _fmt_num(item["total"]), border=1, align="R", fill=fill)
        pdf.set_font("Helvetica", "", 7)
        pdf.ln()

    if pdf.get_y() > 180:
        pdf.add_page()
        draw_table_header()

    # Ligne Total Mensuel Association
    pdf.set_fill_color(209, 250, 229)
    pdf.set_text_color(6, 78, 59)
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.cell(
        col_widths[0] + col_widths[1] + col_widths[2],
        7,
        _pdf_safe("TOTAL MENSUEL ASSOCIATION"),
        border=1,
        align="L",
        fill=True,
    )
    for t_val in totaux_mensuels:
        pdf.cell(col_widths[3], 7, _fmt_num(t_val), border=1, align="R", fill=True)
    pdf.cell(col_widths[-1], 7, _pdf_safe(f"{_fmt_num(total_general)} {asso.devise}"), border=1, align="R", fill=True)
    pdf.ln()

    # Ligne Membres ayant cotisé
    pdf.set_fill_color(241, 245, 249)
    pdf.set_text_color(51, 65, 85)
    pdf.set_font("Helvetica", "I", 7)
    pdf.cell(
        col_widths[0] + col_widths[1] + col_widths[2],
        6,
        _pdf_safe("Nombre de membres ayant cotisé"),
        border=1,
        align="L",
        fill=True,
    )
    for nb_m in stats["cotisants_par_mois"]:
        pdf.cell(col_widths[3], 6, str(nb_m), border=1, align="R", fill=True)
    nb_cotisants_annee = sum(1 for item in lignes if item["total"] > 0)
    pdf.cell(col_widths[-1], 6, f"{nb_cotisants_annee}/{stats['total_membres']}", border=1, align="R", fill=True)
    pdf.ln()

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export PDF de la grille des cotisations {annee}")
    db.commit()

    pdf_bytes = bytes(pdf.output())
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="Grille_Cotisations_{annee}.pdf"'},
    )


# --- 3. EXPORT BILAN & GRAND LIVRE AG (EXCEL) ---


def _collecter_donnees_membres(db: Session, association_id: int, statut: Optional[str] = None):
    asso = db.query(Association).filter(Association.id == association_id).first()
    query = db.query(Membre).filter(Membre.association_id == association_id)
    
    statut_norm = statut.strip().upper() if statut else None
    if statut_norm in ["ACTIF", "INACTIF"]:
        query = query.filter(Membre.statut == statut_norm)
    
    membres = query.order_by(Membre.nom.asc(), Membre.prenoms.asc()).all()
    
    tous_membres = db.query(Membre).filter(Membre.association_id == association_id).all()
    nb_actifs = sum(1 for m in tous_membres if (m.statut or "ACTIF").upper() == "ACTIF")
    nb_inactifs = len(tous_membres) - nb_actifs
    
    return asso, membres, statut_norm, nb_actifs, nb_inactifs

@router.get("/membres/excel")

def exporter_membres_excel(
    statut: Optional[str] = Query(default=None, description="Filtrer par statut : ACTIF ou INACTIF"),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso, membres, statut_norm, nb_actifs, nb_inactifs = _collecter_donnees_membres(db, user.association_id, statut)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Membres"

    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    actif_font = Font(color="065F46", bold=True, size=9)
    inactif_font = Font(color="B91C1C", italic=True, size=9)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    filtre_txt = f" • Filtre : {statut_norm}" if statut_norm else ""
    ws.merge_cells("A1:G1")
    ws["A1"] = f"{asso.nom} ({asso.sigle or 'ASSO'}) — Répertoire des Membres"
    ws["A1"].font = Font(bold=True, size=13, color="065F46")

    ws.merge_cells("A2:G2")
    ws["A2"] = (
        f"Généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')} • "
        f"Total : {len(membres)} ({nb_actifs} actif(s), {nb_inactifs} inactif(s)){filtre_txt}"
    )
    ws["A2"].font = Font(italic=True, size=9, color="475569")

    entetes = ["Matricule", "Nom", "Prénoms", "Téléphone", "Email", "Date d'adhésion", "Statut"]
    ws.append([])
    ws.append(entetes)
    for col_idx in range(1, 8):
        cell = ws.cell(row=4, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center" if col_idx in (6, 7) else "left")
        cell.border = thin_border

    for idx, m in enumerate(membres, start=5):
        statut_m = (m.statut or "ACTIF").upper()
        ws.append([
            m.matricule or "-",
            m.nom,
            m.prenoms,
            m.telephone or "-",
            m.email or "-",
            _fmt_date(m.date_adhesion),
            statut_m,
        ])
        for col_idx in range(1, 8):
            cell = ws.cell(row=idx, column=col_idx)
            cell.border = thin_border
            if idx % 2 == 0:
                cell.fill = zebra_fill
            if col_idx == 6:
                cell.alignment = Alignment(horizontal="center")
            elif col_idx == 7:
                cell.alignment = Alignment(horizontal="center")
                cell.font = actif_font if statut_m == "ACTIF" else inactif_font

    ws.freeze_panes = "A5"
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 28
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 12

    suffixe = f"_{statut_norm}" if statut_norm else ""
    enregistrer_audit(db, user, "EXPORT_MEMBRES", f"Export Excel de la liste des membres{suffixe} ({len(membres)})")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Liste_Membres{suffixe}.xlsx"'},
    )


@router.get("/membres/pdf")
def exporter_membres_pdf(
    statut: Optional[str] = Query(default=None, description="Filtrer par statut : ACTIF ou INACTIF"),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso, membres, statut_norm, nb_actifs, nb_inactifs = _collecter_donnees_membres(db, user.association_id, statut)

    pdf = AssoPDF(
        footer_left=f"{asso.nom} - Répertoire des membres",
        orientation="L",
        unit="mm",
        format="A4",
    )
    pdf.set_margins(10, 10, 10)
    pdf.set_auto_page_break(auto=True, margin=14)
    pdf.add_page()

    filtre_txt = f" | Filtre : {statut_norm}" if statut_norm else ""
    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 7, _pdf_safe(f"{asso.nom} - Répertoire Officiel des Membres"), ln=True)

    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(
        0,
        5,
        _pdf_safe(
            f"Total : {len(membres)} membre(s) ({nb_actifs} actif(s), {nb_inactifs} inactif(s)){filtre_txt} | "
            f"Edité le {datetime.now().strftime('%d/%m/%Y à %H:%M')}"
        ),
        ln=True,
    )
    pdf.ln(3)

    # Largeur utile A4 paysage = 297 - 20 = 277 mm
    col_widths = [26, 42, 52, 34, 65, 30, 28]
    headers = ["Matricule", "Nom", "Prénoms", "Téléphone", "Email", "Adhésion", "Statut"]

    def draw_header():
        pdf.set_fill_color(6, 95, 70)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8)
        for i, h in enumerate(headers):
            align = "C" if i >= 5 else "L"
            pdf.cell(col_widths[i], 7, _pdf_safe(h), border=1, align=align, fill=True)
        pdf.ln()

    draw_header()
    pdf.set_text_color(30, 30, 30)
    pdf.set_font("Helvetica", "", 8)

    if membres:
        for idx, m in enumerate(membres):
            if pdf.get_y() > 184:
                pdf.add_page()
                draw_header()
                pdf.set_text_color(30, 30, 30)
                pdf.set_font("Helvetica", "", 8)

            fill = idx % 2 == 1
            statut_m = (m.statut or "ACTIF").upper()
            pdf.set_fill_color(248, 250, 252)
            pdf.cell(col_widths[0], 6.5, _pdf_safe((m.matricule or "-")[:15]), border=1, fill=fill)
            pdf.cell(col_widths[1], 6.5, _pdf_safe((m.nom or "")[:24]), border=1, fill=fill)
            pdf.cell(col_widths[2], 6.5, _pdf_safe((m.prenoms or "")[:30]), border=1, fill=fill)
            pdf.cell(col_widths[3], 6.5, _pdf_safe((m.telephone or "-")[:18]), border=1, fill=fill)
            pdf.cell(col_widths[4], 6.5, _pdf_safe((m.email or "-")[:36]), border=1, fill=fill)
            pdf.cell(col_widths[5], 6.5, _pdf_safe(_fmt_date(m.date_adhesion)), border=1, align="C", fill=fill)

            if statut_m == "ACTIF":
                pdf.set_text_color(6, 95, 70)
            else:
                pdf.set_text_color(185, 28, 28)
            pdf.set_font("Helvetica", "B", 7.5)
            pdf.cell(col_widths[6], 6.5, _pdf_safe(statut_m), border=1, align="C", fill=fill)
            pdf.set_text_color(30, 30, 30)
            pdf.set_font("Helvetica", "", 8)
            pdf.ln()
    else:
        pdf.cell(sum(col_widths), 7, _pdf_safe("Aucun membre enregistré."), border=1, align="C")
        pdf.ln()

    suffixe = f"_{statut_norm}" if statut_norm else ""
    enregistrer_audit(db, user, "EXPORT_MEMBRES", f"Export PDF de la liste des membres{suffixe} ({len(membres)})")
    db.commit()

    pdf_bytes = bytes(pdf.output())
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="Liste_Membres{suffixe}.pdf"'},
    )


@router.get("/bilan/{annee}/excel")
def exporter_bilan_excel(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso = db.query(Association).filter(Association.id == user.association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    # Filtrage strict : si date_debut et date_fin sont spécifiées, elles ont priorité totale.
    if date_debut and date_fin:
        # Si des dates précises sont données, on déduit les mois concernés ou on filtre
        cotisations = (
            db.query(Cotisation.mois, func.sum(Cotisation.montant))
            .filter(
                Cotisation.association_id == user.association_id,
                Cotisation.annee == annee
            )
            .group_by(Cotisation.mois)
            .all()
        )
        dons = (
            db.query(Don)
            .filter(
                Don.association_id == user.association_id,
                Don.date_don >= date_debut,
                Don.date_don <= date_fin
            )
            .all()
        )
        depenses = (
            db.query(Depense)
            .filter(
                Depense.association_id == user.association_id,
                Depense.date_depense >= date_debut,
                Depense.date_depense <= date_fin
            )
            .all()
        )
    else:
        cotisations = (
            db.query(Cotisation.mois, func.sum(Cotisation.montant))
            .filter(
                Cotisation.association_id == user.association_id,
                Cotisation.annee == annee,
                Cotisation.mois >= mois_debut,
                Cotisation.mois <= mois_fin
            )
            .group_by(Cotisation.mois)
            .all()
        )
        dons = (
            db.query(Don)
            .filter(
                Don.association_id == user.association_id,
                extract('year', Don.date_don) == annee,
                extract('month', Don.date_don) >= mois_debut,
                extract('month', Don.date_don) <= mois_fin
            )
            .all()
        )
        depenses = (
            db.query(Depense)
            .filter(
                Depense.association_id == user.association_id,
                extract('year', Depense.date_depense) == annee,
                extract('month', Depense.date_depense) >= mois_debut,
                extract('month', Depense.date_depense) <= mois_fin
            )
            .all()
        )

    cotis_map = {m: float(tot) for m, tot in cotisations}
    total_dons = sum(float(d.montant or 0) for d in dons)
    total_depenses = sum(float(dep.montant or 0) for dep in depenses)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Bilan Financier {annee}"

    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    bold_font = Font(bold=True, size=10)

    ws.merge_cells("A1:D1")
    ws["A1"] = f"{asso.nom} — Bilan Synthétique {annee}" + (f" du {date_debut} au {date_fin}" if date_debut and date_fin else f" (Mois {mois_debut} à {mois_fin})")
    ws["A1"].font = Font(bold=True, size=13, color="065F46")

    ws.merge_cells("A2:D2")
    ws["A2"] = f"Généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')}"
    ws["A2"].font = Font(italic=True, size=9, color="475569")

    # 1. Cotisations
    ws.append([])
    ws.append(["1. SYNTHÈSE DES COTISATIONS", "", "", ""])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = bold_font
    ws.cell(row=ws.max_row, column=1).fill = total_fill

    ws.append(["Mois", "Libellé", "", f"Montant ({asso.devise})"])
    for col in range(1, 5):
        cell = ws.cell(row=ws.max_row, column=col)
        cell.fill = header_fill
        cell.font = header_font

    total_cotis = 0.0
    for m in range(mois_debut, mois_fin + 1):
        mnt = cotis_map.get(m, 0.0)
        total_cotis += mnt
        ws.append([m, MOIS_COURTS[m-1], "", mnt])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    ws.append(["", "TOTAL COTISATIONS", "", total_cotis])
    ws.cell(row=ws.max_row, column=2).font = bold_font
    ws.cell(row=ws.max_row, column=4).font = bold_font
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    # 2. Dons
    ws.append([])
    ws.append(["2. SYNTHÈSE DES DONS", "", "", ""])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = bold_font
    ws.cell(row=ws.max_row, column=1).fill = total_fill

    ws.append(["Date", "Donateur", "Motif", f"Montant ({asso.devise})"])
    for col in range(1, 5):
        cell = ws.cell(row=ws.max_row, column=col)
        cell.fill = header_fill
        cell.font = header_font

    for d in dons:
        ws.append([str(d.date_don), d.donateur_nom, d.motif or "-", float(d.montant or 0)])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    ws.append(["", "TOTAL DONS", "", total_dons])
    ws.cell(row=ws.max_row, column=2).font = bold_font
    ws.cell(row=ws.max_row, column=4).font = bold_font
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    # 3. Dépenses
    ws.append([])
    ws.append(["3. SYNTHÈSE DES DÉPENSES", "", "", ""])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = bold_font
    ws.cell(row=ws.max_row, column=1).fill = total_fill

    ws.append(["Date", "Libellé", "Catégorie", f"Montant ({asso.devise})"])
    for col in range(1, 5):
        cell = ws.cell(row=ws.max_row, column=col)
        cell.fill = header_fill
        cell.font = header_font

    for dep in depenses:
        ws.append([str(dep.date_depense), dep.libelle, dep.categorie, float(dep.montant or 0)])
        ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    ws.append(["", "TOTAL DÉPENSES", "", total_depenses])
    ws.cell(row=ws.max_row, column=2).font = bold_font
    ws.cell(row=ws.max_row, column=4).font = bold_font
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    # 4. Résultat
    ws.append([])
    ws.append(["4. RÉSULTAT FINANCIER GLOBAL", "", "", ""])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = bold_font
    ws.cell(row=ws.max_row, column=1).fill = total_fill

    total_recettes = total_cotis + total_dons
    solde_net = total_recettes - total_depenses

    ws.append(["Total Recettes (Cotisations + Dons)", "", "", total_recettes])
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"
    ws.append(["Total Dépenses", "", "", total_depenses])
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"
    ws.append(["SOLDE NET DE LA PÉRIODE", "", "", solde_net])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=11, color="065F46")
    ws.cell(row=ws.max_row, column=4).font = Font(bold=True, size=11, color="065F46")
    ws.cell(row=ws.max_row, column=4).number_format = "#,##0"

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 25
    ws.column_dimensions["D"].width = 20

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export Excel du Bilan Synthétique {annee}")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Bilan_Synthetique_{annee}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.get("/bilan/{annee}/pdf")
def exporter_bilan_pdf(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso = db.query(Association).filter(Association.id == user.association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    if date_debut and date_fin:
        # Si des dates précises sont données, on déduit les mois concernés ou on filtre
        cotisations = (
            db.query(Cotisation.mois, func.sum(Cotisation.montant))
            .filter(
                Cotisation.association_id == user.association_id,
                Cotisation.annee == annee
            )
            .group_by(Cotisation.mois)
            .all()
        )
        dons = (
            db.query(Don)
            .filter(
                Don.association_id == user.association_id,
                Don.date_don >= date_debut,
                Don.date_don <= date_fin
            )
            .all()
        )
        depenses = (
            db.query(Depense)
            .filter(
                Depense.association_id == user.association_id,
                Depense.date_depense >= date_debut,
                Depense.date_depense <= date_fin
            )
            .all()
        )
    else:
        cotisations = (
            db.query(Cotisation.mois, func.sum(Cotisation.montant))
            .filter(
                Cotisation.association_id == user.association_id,
                Cotisation.annee == annee,
                Cotisation.mois >= mois_debut,
                Cotisation.mois <= mois_fin
            )
            .group_by(Cotisation.mois)
            .all()
        )
        dons = (
            db.query(Don)
            .filter(
                Don.association_id == user.association_id,
                extract('year', Don.date_don) == annee,
                extract('month', Don.date_don) >= mois_debut,
                extract('month', Don.date_don) <= mois_fin
            )
            .all()
        )
        depenses = (
            db.query(Depense)
            .filter(
                Depense.association_id == user.association_id,
                extract('year', Depense.date_depense) == annee,
                extract('month', Depense.date_depense) >= mois_debut,
                extract('month', Depense.date_depense) <= mois_fin
            )
            .all()
        )

    cotis_map = {m: float(tot) for m, tot in cotisations}
    total_dons = sum(float(d.montant or 0) for d in dons)
    total_depenses = sum(float(dep.montant or 0) for dep in depenses)

    pdf = AssoPDF(
        footer_left=f"{asso.nom} - Bilan Synthétique {annee}",
        orientation="P",
        unit="mm",
        format="A4",
    )
    pdf.set_margins(10, 10, 10)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 14)
    pdf.set_text_color(6, 95, 70)
    periode_txt = f" du {date_debut} au {date_fin}" if date_debut and date_fin else f" (Mois {mois_debut} à {mois_fin})"
    pdf.cell(0, 8, _pdf_safe(f"{asso.nom} - Bilan Synthétique {annee}{periode_txt}"), ln=True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(0, 5, _pdf_safe(f"Devise : {asso.devise} | Édité le {datetime.now().strftime('%d/%m/%Y %H:%M')}"), ln=True)
    pdf.ln(4)

    # 1. Cotisations
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 6, _pdf_safe("1. Synthèse des Cotisations"), ln=True)

    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(6, 95, 70)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(20, 6, "Mois", 1, 0, "C", True)
    pdf.cell(120, 6, "Libellé", 1, 0, "L", True)
    pdf.cell(50, 6, f"Montant ({asso.devise})", 1, 1, "R", True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(50, 50, 50)
    total_cotis = 0.0
    for m in range(mois_debut, mois_fin + 1):
        mnt = cotis_map.get(m, 0.0)
        total_cotis += mnt
        pdf.cell(20, 5.5, str(m), 1, 0, "C")
        pdf.cell(120, 5.5, _pdf_safe(MOIS_COURTS[m-1]), 1, 0, "L")
        pdf.cell(50, 5.5, f"{mnt:,.0f}".replace(",", " "), 1, 1, "R")

    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(140, 6, "TOTAL COTISATIONS", 1, 0, "L")
    pdf.cell(50, 6, f"{total_cotis:,.0f}".replace(",", " "), 1, 1, "R")
    pdf.ln(4)

    # 2. Dons
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 6, _pdf_safe("2. Synthèse des Dons"), ln=True)

    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(6, 95, 70)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(30, 6, "Date", 1, 0, "C", True)
    pdf.cell(60, 6, "Donateur", 1, 0, "L", True)
    pdf.cell(50, 6, "Motif", 1, 0, "L", True)
    pdf.cell(50, 6, f"Montant ({asso.devise})", 1, 1, "R", True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(50, 50, 50)
    for d in dons:
        pdf.cell(30, 5.5, _pdf_safe(str(d.date_don)), 1, 0, "C")
        pdf.cell(60, 5.5, _pdf_safe(d.donateur_nom), 1, 0, "L")
        pdf.cell(50, 5.5, _pdf_safe(d.motif or "-"), 1, 0, "L")
        pdf.cell(50, 5.5, f"{float(d.montant or 0):,.0f}".replace(",", " "), 1, 1, "R")

    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(140, 6, "TOTAL DONS", 1, 0, "L")
    pdf.cell(50, 6, f"{total_dons:,.0f}".replace(",", " "), 1, 1, "R")
    pdf.ln(4)

    # 3. Dépenses
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 6, _pdf_safe("3. Synthèse des Dépenses"), ln=True)

    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(6, 95, 70)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(30, 6, "Date", 1, 0, "C", True)
    pdf.cell(60, 6, "Libellé", 1, 0, "L", True)
    pdf.cell(50, 6, "Catégorie", 1, 0, "L", True)
    pdf.cell(50, 6, f"Montant ({asso.devise})", 1, 1, "R", True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(50, 50, 50)
    for dep in depenses:
        pdf.cell(30, 5.5, _pdf_safe(str(dep.date_depense)), 1, 0, "C")
        pdf.cell(60, 5.5, _pdf_safe(dep.libelle), 1, 0, "L")
        pdf.cell(50, 5.5, _pdf_safe(dep.categorie), 1, 0, "L")
        pdf.cell(50, 5.5, f"{float(dep.montant or 0):,.0f}".replace(",", " "), 1, 1, "R")

    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(140, 6, "TOTAL DÉPENSES", 1, 0, "L")
    pdf.cell(50, 6, f"{total_depenses:,.0f}".replace(",", " "), 1, 1, "R")
    pdf.ln(6)

    # 4. Résultat
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 6, _pdf_safe("4. Résultat Financier Global"), ln=True)

    total_recettes = total_cotis + total_dons
    solde_net = total_recettes - total_depenses

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(50, 50, 50)
    pdf.cell(140, 5.5, "Total Recettes (Cotisations + Dons)", 1, 0, "L")
    pdf.cell(50, 5.5, f"{total_recettes:,.0f}".replace(",", " "), 1, 1, "R")
    pdf.cell(140, 5.5, "Total Dépenses", 1, 0, "L")
    pdf.cell(50, 5.5, f"{total_depenses:,.0f}".replace(",", " "), 1, 1, "R")

    pdf.set_font("Helvetica", "B", 10)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(140, 6.5, "SOLDE NET DE LA PÉRIODE", 1, 0, "L")
    pdf.cell(50, 6.5, f"{solde_net:,.0f}".replace(",", " "), 1, 1, "R")

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export PDF du Grand Livre Synthétique {annee}")
    db.commit()

    buf = io.BytesIO()
    pdf_bytes = pdf.output()
    if isinstance(pdf_bytes, str):
        pdf_bytes = pdf_bytes.encode('latin1')
    elif isinstance(pdf_bytes, bytearray):
        pdf_bytes = bytes(pdf_bytes)
    buf.write(pdf_bytes)
    buf.seek(0)
    filename = f"Grand_Livre_Synthetique_{annee}.pdf"
    return StreamingResponse(
        buf,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.get("/bilan-cotisations/{annee}/excel")
def exporter_bilan_cotisations_excel(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso = db.query(Association).filter(Association.id == user.association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    membres = db.query(Membre).filter(Membre.association_id == user.association_id).order_by(Membre.nom.asc()).all()
    
    # Récupérer les cotisations de l'année pour la période
    q_cotis = db.query(Cotisation).filter(
        Cotisation.association_id == user.association_id,
        Cotisation.annee == annee,
        Cotisation.mois >= mois_debut,
        Cotisation.mois <= mois_fin
    )
    if date_debut:
        q_cotis = q_cotis.filter(Cotisation.date_paiement >= date_debut)
    if date_fin:
        q_cotis = q_cotis.filter(Cotisation.date_paiement <= date_fin)
    
    cotisations = q_cotis.all()
    
    # Indexation cotisations par (membre_id, mois)
    cotis_dict = {}
    for c in cotisations:
        cotis_dict[(c.membre_id, c.mois)] = float(c.montant or 0)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Bilan Cotisations {annee}"

    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    bold_font = Font(bold=True, size=10)

    ws.merge_cells("A1:N1")
    ws["A1"] = f"{asso.nom} — Bilan Nominatif des Cotisations ({annee}) du mois {mois_debut} au mois {mois_fin}"
    ws["A1"].font = Font(bold=True, size=13, color="065F46")

    ws.merge_cells("A2:N2")
    ws["A2"] = f"Généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')}"
    ws["A2"].font = Font(italic=True, size=9, color="475569")

    ws.append([]) # Ligne 3 vide

    # En-têtes : Matricule, Nom & Prénoms, Mois (de mois_debut à mois_fin), Total
    headers = ["Matricule", "Nom & Prénoms"] + [MOIS_COURTS[m-1] for m in range(mois_debut, mois_fin + 1)] + ["Total"]
    ws.append(headers)
    
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=ws.max_row, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    mois_range = list(range(mois_debut, mois_fin + 1))
    totaux_mois = {m: 0.0 for m in mois_range}
    grand_total = 0.0

    for idx, mb in enumerate(membres, start=1):
        row = [mb.matricule or f"M-{idx:03d}", f"{mb.nom} {mb.prenoms}"]
        total_membre = 0.0
        for m in mois_range:
            mnt = cotis_dict.get((mb.id, m), 0.0)
            total_membre += mnt
            totaux_mois[m] += mnt
            row.append(mnt)
        row.append(total_membre)
        grand_total += total_membre
        ws.append(row)
        
        # Formatage des montants
        for col_idx in range(3, len(row) + 1):
            ws.cell(row=ws.max_row, column=col_idx).number_format = "#,##0"

    # Ligne des totaux généraux
    row_total = ["", "TOTAL GÉNÉRAL"] + [totaux_mois[m] for m in mois_range] + [grand_total]
    ws.append(row_total)
    
    for col_idx in range(1, len(row_total) + 1):
        cell = ws.cell(row=ws.max_row, column=col_idx)
        cell.font = bold_font
        cell.fill = total_fill
        if col_idx >= 3:
            cell.number_format = "#,##0"

    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 30
    for i in range(3, len(headers) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 12

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export Excel du Bilan Nominatif des Cotisations {annee}")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Bilan_Cotisations_Nominatif_{annee}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.get("/bilan-cotisations/{annee}/pdf")
def exporter_bilan_cotisations_pdf(
    annee: int,
    mois_debut: int = Query(default=1, ge=1, le=12),
    mois_fin: int = Query(default=12, ge=1, le=12),
    date_debut: Optional[date] = Query(default=None),
    date_fin: Optional[date] = Query(default=None),
    user: Utilisateur = Depends(require_bureau_export),
    db: Session = Depends(get_db),
):
    asso = db.query(Association).filter(Association.id == user.association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    membres = db.query(Membre).filter(Membre.association_id == user.association_id).order_by(Membre.nom.asc()).all()
    
    q_cotis = db.query(Cotisation).filter(
        Cotisation.association_id == user.association_id,
        Cotisation.annee == annee,
        Cotisation.mois >= mois_debut,
        Cotisation.mois <= mois_fin
    )
    if date_debut:
        q_cotis = q_cotis.filter(Cotisation.date_paiement >= date_debut)
    if date_fin:
        q_cotis = q_cotis.filter(Cotisation.date_paiement <= date_fin)
    
    cotisations = q_cotis.all()
    cotis_dict = {}
    for c in cotisations:
        cotis_dict[(c.membre_id, c.mois)] = float(c.montant or 0)

    pdf = AssoPDF(
        footer_left=f"{asso.nom} - Bilan Nominatif des Cotisations {annee}",
        orientation="L", # Paysan (Landscape) car beaucoup de colonnes mois
        unit="mm",
        format="A4",
    )
    pdf.set_margins(10, 10, 10)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 8, _pdf_safe(f"{asso.nom} - Bilan Nominatif des Cotisations {annee} (Mois {mois_debut} à {mois_fin})"), ln=True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(0, 5, _pdf_safe(f"Devise : {asso.devise} | Édité le {datetime.now().strftime('%d/%m/%Y %H:%M')}"), ln=True)
    pdf.ln(4)

    # Tableau paysage A4 (largeur utile ~277 mm)
    # Colonnes : Nom (65mm), puis mois dynamique, puis total (25mm)
    nb_mois = mois_fin - mois_debut + 1
    col_width_mois = min(15.0, 160.0 / max(nb_mois, 1))
    
    pdf.set_font("Helvetica", "B", 8)
    pdf.set_fill_color(6, 95, 70)
    pdf.set_text_color(255, 255, 255)
    
    pdf.cell(65, 6, "Nom & Prénoms", 1, 0, "L", True)
    for m in range(mois_debut, mois_fin + 1):
        pdf.cell(col_width_mois, 6, _pdf_safe(MOIS_COURTS[m-1]), 1, 0, "C", True)
    pdf.cell(25, 6, "TOTAL", 1, 1, "R", True)

    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(50, 50, 50)
    
    mois_range = list(range(mois_debut, mois_fin + 1))
    totaux_mois = {m: 0.0 for m in mois_range}
    grand_total = 0.0

    for mb in membres:
        total_membre = 0.0
        pdf.cell(65, 5, _pdf_safe(f"{mb.nom} {mb.prenoms}"), 1, 0, "L")
        for m in mois_range:
            mnt = cotis_dict.get((mb.id, m), 0.0)
            total_membre += mnt
            totaux_mois[m] += mnt
            pdf.cell(col_width_mois, 5, f"{mnt:,.0f}".replace(",", " ") if mnt > 0 else "-", 1, 0, "R")
        pdf.cell(25, 5, f"{total_membre:,.0f}".replace(",", " "), 1, 1, "R")
        grand_total += total_membre

    # Ligne totaux
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(65, 6, "TOTAL GÉNÉRAL", 1, 0, "L")
    for m in mois_range:
        pdf.cell(col_width_mois, 6, f"{totaux_mois[m]:,.0f}".replace(",", " "), 1, 0, "R")
    pdf.cell(25, 6, f"{grand_total:,.0f}".replace(",", " "), 1, 1, "R")

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export PDF du Bilan Nominatif des Cotisations {annee}")
    db.commit()

    buf = io.BytesIO()
    pdf_bytes = pdf.output()
    if isinstance(pdf_bytes, str):
        pdf_bytes = pdf_bytes.encode('latin1')
    elif isinstance(pdf_bytes, bytearray):
        pdf_bytes = bytes(pdf_bytes)
    buf.write(pdf_bytes)
    buf.seek(0)
    filename = f"Bilan_Cotisations_Nominatif_{annee}.pdf"
    return StreamingResponse(
        buf,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
