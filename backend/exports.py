import io
from datetime import datetime
from fastapi import APIRouter, Depends, HTTPException
from fastapi.responses import StreamingResponse
from fpdf import FPDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from sqlalchemy import text, func, extract
from sqlalchemy.orm import Session

from database import get_db
from models import Association, Utilisateur, Membre, Cotisation, Don, Depense
from auth import require_active_association
from audit import enregistrer_audit

router = APIRouter(prefix="/exports", tags=["Exports Comptables"])

MOIS_COURTS = ["Jan", "Fev", "Mar", "Avr", "Mai", "Juin", "Juil", "Aout", "Sep", "Oct", "Nov", "Dec"]

def _pdf_safe(val) -> str:
    if val is None:
        return "-"
    s = str(val)
    remplacements = {
        "’": "'", "‘": "'", "“": '"', "”": '"',
        "—": "-", "–": "-", "…": "...", "€": "EUR", "\u00a0": " "
    }
    for k, v in remplacements.items():
        s = s.replace(k, v)
    return s.encode("latin-1", errors="replace").decode("latin-1")

def _fmt_num(val) -> str:
    return f"{int(round(float(val or 0))):,}".replace(",", " ")

def _collecter_donnees_grille(db: Session, association_id: int, annee: int):
    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    membres = (
        db.query(Membre)
        .filter(Membre.association_id == association_id)
        .order_by(Membre.matricule.asc(), Membre.nom.asc())
        .all()
    )
    cotisations = (
        db.query(Cotisation)
        .filter(Cotisation.association_id == association_id, Cotisation.annee == annee)
        .all()
    )

    paiements_map = {}
    totaux_mensuels = {m: 0.0 for m in range(1, 13)}
    for c in cotisations:
        mnt = float(c.montant)
        paiements_map.setdefault(c.membre_id, {})[c.mois] = mnt
        if 1 <= c.mois <= 12:
            totaux_mensuels[c.mois] += mnt

    lignes = []
    for m in membres:
        mois_vals = [paiements_map.get(m.id, {}).get(i, 0.0) for i in range(1, 13)]
        lignes.append({
            "matricule": m.matricule or "-",
            "nom_complet": f"{m.nom} {m.prenoms}",
            "mois": mois_vals,
            "total": sum(mois_vals),
        })

    return asso, lignes, [totaux_mensuels[i] for i in range(1, 13)], sum(totaux_mensuels.values())

def _collecter_donnees_bilan(db: Session, association_id: int, annee: int):
    asso = db.query(Association).filter(Association.id == association_id).first()
    if not asso:
        raise HTTPException(status_code=404, detail="Association introuvable")

    balance = db.execute(
        text("SELECT * FROM vue_balances_associations WHERE association_id = :asso_id"),
        {"asso_id": association_id}
    ).mappings().first()

    nb_membres = db.query(func.count(Membre.id)).filter(Membre.association_id == association_id).scalar() or 0

    cot_annee = (
        db.query(func.coalesce(func.sum(Cotisation.montant), 0))
        .filter(Cotisation.association_id == association_id, Cotisation.annee == annee)
        .scalar()
    )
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
    return asso, balance, nb_membres, float(cot_annee or 0), dons, depenses

# --- 1. EXPORT GRILLE ANNUELLE (EXCEL) ---

@router.get("/grille/{annee}/excel")
def exporter_grille_excel(
    annee: int,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    asso, lignes, totaux_mensuels, total_general = _collecter_donnees_grille(db, user.association_id, annee)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Cotisations {annee}"

    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    total_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    bold_font = Font(bold=True, size=10)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.merge_cells("A1:O1")
    ws["A1"] = f"{asso.nom} ({asso.sigle or 'ASSO'}) — Grille Annuelle des Cotisations {annee} ({asso.devise})"
    ws["A1"].font = Font(bold=True, size=13, color="065F46")

    ws.merge_cells("A2:O2")
    ws["A2"] = f"Document généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')} • Effectif : {len(lignes)} membre(s)"
    ws["A2"].font = Font(italic=True, size=9, color="475569")

    entetes = ["Matricule", "Nom & Prénoms"] + MOIS_COURTS + [f"Total ({asso.devise})"]
    ws.append([])
    ws.append(entetes)
    for col_idx in range(1, 16):
        cell = ws.cell(row=4, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center" if col_idx > 2 else "left")
        cell.border = thin_border

    row_num = 5
    for item in lignes:
        vals = [item["matricule"], item["nom_complet"]] + item["mois"] + [item["total"]]
        ws.append(vals)
        for col_idx in range(1, 16):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = thin_border
            if col_idx >= 3:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            if col_idx == 15:
                cell.font = bold_font
        row_num += 1

    # Ligne Total Mensuel Association
    tot_row = ["", "TOTAL MENSUEL ASSOCIATION"] + totaux_mensuels + [total_general]
    ws.append(tot_row)
    for col_idx in range(1, 16):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.fill = total_fill
        cell.font = bold_font
        cell.border = thin_border
        if col_idx >= 3:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 30
    for col_letter in ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"]:
        ws.column_dimensions[col_letter].width = 11
    ws.column_dimensions["O"].width = 16

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export Excel de la grille des cotisations {annee}")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Grille_Cotisations_{annee}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'}
    )

# --- 2. EXPORT GRILLE ANNUELLE (PDF PAYSAGE) ---

@router.get("/grille/{annee}/pdf")
def exporter_grille_pdf(
    annee: int,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    asso, lignes, totaux_mensuels, total_general = _collecter_donnees_grille(db, user.association_id, annee)

    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_margins(8, 10, 8)
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 13)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 7, _pdf_safe(f"{asso.nom} - Grille Annuelle des Cotisations {annee}"), ln=True)

    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(
        0, 5,
        _pdf_safe(f"Devise : {asso.devise} | Membres : {len(lignes)} | Edité le {datetime.now().strftime('%d/%m/%Y %H:%M')}"),
        ln=True
    )
    pdf.ln(3)

    col_widths = [24, 55] + [14.5] * 12 + [28]
    headers = ["Matricule", "Membre"] + MOIS_COURTS + ["Total"]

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
        if pdf.get_y() > 188:
            pdf.add_page()
            draw_table_header()
            pdf.set_text_color(30, 30, 30)
            pdf.set_font("Helvetica", "", 7)

        fill = (idx % 2 == 1)
        pdf.set_fill_color(248, 250, 252)
        pdf.cell(col_widths[0], 6, _pdf_safe(item["matricule"][:14]), border=1, align="L", fill=fill)
        pdf.cell(col_widths[1], 6, _pdf_safe(item["nom_complet"][:32]), border=1, align="L", fill=fill)
        for m_val in item["mois"]:
            txt = _fmt_num(m_val) if m_val > 0 else "-"
            pdf.cell(col_widths[2], 6, txt, border=1, align="R", fill=fill)
        pdf.set_font("Helvetica", "B", 7)
        pdf.cell(col_widths[-1], 6, _fmt_num(item["total"]), border=1, align="R", fill=fill)
        pdf.set_font("Helvetica", "", 7)
        pdf.ln()

    # Ligne Total Mensuel Association
    pdf.set_fill_color(209, 250, 229)
    pdf.set_text_color(6, 78, 59)
    pdf.set_font("Helvetica", "B", 7.5)
    pdf.cell(col_widths[0] + col_widths[1], 7, _pdf_safe("TOTAL MENSUEL ASSOCIATION"), border=1, align="L", fill=True)
    for t_val in totaux_mensuels:
        pdf.cell(col_widths[2], 7, _fmt_num(t_val), border=1, align="R", fill=True)
    pdf.cell(col_widths[-1], 7, _pdf_safe(f"{_fmt_num(total_general)} {asso.devise}"), border=1, align="R", fill=True)
    pdf.ln()

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export PDF de la grille des cotisations {annee}")
    db.commit()

    pdf_bytes = bytes(pdf.output())
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="Grille_Cotisations_{annee}.pdf"'}
    )

# --- 3. EXPORT BILAN & GRAND LIVRE AG (EXCEL) ---

@router.get("/bilan/{annee}/excel")
def exporter_bilan_excel(
    annee: int,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    asso, balance, nb_membres, cot_annee, dons, depenses = _collecter_donnees_bilan(db, user.association_id, annee)

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    bold_font = Font(bold=True, size=10)

    # Onglet 1 : Synthèse financière
    ws1 = wb.active
    ws1.title = "Synthese Financiere"
    ws1["A1"] = f"RAPPORT FINANCIER D'ASSEMBLÉE GÉNÉRALE — {asso.nom}"
    ws1["A1"].font = Font(bold=True, size=13, color="065F46")
    ws1["A2"] = f"Exercice {annee} • Devise : {asso.devise} • Membres inscrits : {nb_membres}"

    ws1.append([])
    ws1.append(["Rubrique", f"Montant ({asso.devise})"])
    ws1["A4"].fill = header_fill
    ws1["A4"].font = header_font
    ws1["B4"].fill = header_fill
    ws1["B4"].font = header_font

    total_dons_annee = sum(float(d.montant) for d in dons)
    total_dep_annee = sum(float(d.montant) for d in depenses)

    lignes_synthese = [
        (f"Cotisations encaissées (Année {annee})", cot_annee),
        (f"Dons reçus (Année {annee})", total_dons_annee),
        (f"Dépenses effectuées (Année {annee})", total_dep_annee),
        (f"Résultat net de l'exercice {annee}", cot_annee + total_dons_annee - total_dep_annee),
        ("SOLDE GLOBAL EN CAISSE (CUMUL TOUTES ANNÉES)", float(balance["solde_actuel"]) if balance else 0.0),
    ]
    for idx, (lbl, mnt) in enumerate(lignes_synthese, start=5):
        ws1.append([lbl, mnt])
        ws1.cell(row=idx, column=2).number_format = "#,##0"
        if idx >= 8:
            ws1.cell(row=idx, column=1).font = bold_font
            ws1.cell(row=idx, column=2).font = bold_font

    ws1.column_dimensions["A"].width = 48
    ws1.column_dimensions["B"].width = 22

    # Onglet 2 : Détail des Dons
    ws2 = wb.create_sheet(title=f"Dons {annee}")
    ws2.append(["Date", "Donateur", "Motif", f"Montant ({asso.devise})"])
    for c in range(1, 5):
        ws2.cell(row=1, column=c).fill = header_fill
        ws2.cell(row=1, column=c).font = header_font
    for r_idx, d in enumerate(dons, start=2):
        ws2.append([str(d.date_don), d.donateur_nom, d.motif or "-", float(d.montant)])
        ws2.cell(row=r_idx, column=4).number_format = "#,##0"
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 28
    ws2.column_dimensions["C"].width = 36
    ws2.column_dimensions["D"].width = 18

    # Onglet 3 : Détail des Dépenses
    ws3 = wb.create_sheet(title=f"Depenses {annee}")
    ws3.append(["Date", "Libellé", "Catégorie", f"Montant ({asso.devise})"])
    for c in range(1, 5):
        ws3.cell(row=1, column=c).fill = header_fill
        ws3.cell(row=1, column=c).font = header_font
    for r_idx, d in enumerate(depenses, start=2):
        ws3.append([str(d.date_depense), d.libelle, d.categorie, float(d.montant)])
        ws3.cell(row=r_idx, column=4).number_format = "#,##0"
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 34
    ws3.column_dimensions["C"].width = 22
    ws3.column_dimensions["D"].width = 18

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export Excel du bilan financier AG {annee}")
    db.commit()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Bilan_AG_{annee}.xlsx"'}
    )

# --- 4. EXPORT GRAND LIVRE & BILAN AG (PDF) ---

@router.get("/bilan/{annee}/pdf")
def exporter_bilan_pdf(
    annee: int,
    user: Utilisateur = Depends(require_active_association),
    db: Session = Depends(get_db)
):
    asso, balance, nb_membres, cot_annee, dons, depenses = _collecter_donnees_bilan(db, user.association_id, annee)
    total_dons_annee = sum(float(d.montant) for d in dons)
    total_dep_annee = sum(float(d.montant) for d in depenses)
    solde_global = float(balance["solde_actuel"]) if balance else 0.0

    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_margins(12, 12, 12)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # En-tête officiel
    pdf.set_font("Helvetica", "B", 14)
    pdf.set_text_color(6, 95, 70)
    pdf.cell(0, 7, _pdf_safe(f"{asso.nom}"), ln=True)
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(40, 40, 40)
    pdf.cell(0, 6, _pdf_safe(f"GRAND LIVRE & BILAN FINANCIER — EXERCICE {annee}"), ln=True)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.set_text_color(100, 100, 100)
    pdf.cell(
        0, 5,
        _pdf_safe(f"Edité le {datetime.now().strftime('%d/%m/%Y à %H:%M')} | Membres inscrits : {nb_membres} | Devise : {asso.devise}"),
        ln=True
    )
    pdf.ln(4)

    # Tableau 1 : Synthèse de caisse
    pdf.set_fill_color(6, 95, 70)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(130, 7, _pdf_safe("1. SYNTHÈSE DES MOUVEMENTS FINANCIERS"), border=1, fill=True)
    pdf.cell(56, 7, _pdf_safe(f"Montant ({asso.devise})"), border=1, align="R", fill=True)
    pdf.ln()

    pdf.set_text_color(30, 30, 30)
    pdf.set_font("Helvetica", "", 9)
    rows_synthese = [
        (f"Cotisations encaissées sur l'année {annee}", _fmt_num(cot_annee), False),
        (f"Dons enregistrés sur l'année {annee}", _fmt_num(total_dons_annee), False),
        (f"Dépenses effectuées sur l'année {annee}", f"- {_fmt_num(total_dep_annee)}", False),
        (f"Résultat net de l'exercice {annee}", _fmt_num(cot_annee + total_dons_annee - total_dep_annee), True),
        ("SOLDE GLOBAL EN CAISSE (CUMUL TOUTES ANNÉES)", _fmt_num(solde_global), True),
    ]
    for lbl, val, is_bold in rows_synthese:
        pdf.set_font("Helvetica", "B" if is_bold else "", 9)
        pdf.set_fill_color(209, 250, 229) if "SOLDE GLOBAL" in lbl else pdf.set_fill_color(255, 255, 255)
        pdf.cell(130, 6.5, _pdf_safe(lbl), border=1, fill=True)
        pdf.cell(56, 6.5, _pdf_safe(val), border=1, align="R", fill=True)
        pdf.ln()

    pdf.ln(6)

    # Tableau 2 : Détail des Dons
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_text_color(29, 78, 216)
    pdf.cell(0, 6, _pdf_safe(f"2. JOURNAL DES DONS ({annee})"), ln=True)
    pdf.set_fill_color(30, 64, 175)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(26, 6.5, "Date", border=1, fill=True)
    pdf.cell(65, 6.5, "Donateur", border=1, fill=True)
    pdf.cell(60, 6.5, "Motif", border=1, fill=True)
    pdf.cell(35, 6.5, _pdf_safe(f"Montant ({asso.devise})"), border=1, align="R", fill=True)
    pdf.ln()

    pdf.set_text_color(30, 30, 30)
    pdf.set_font("Helvetica", "", 8)
    if dons:
        for d in dons:
            pdf.cell(26, 6, _pdf_safe(d.date_don), border=1)
            pdf.cell(65, 6, _pdf_safe((d.donateur_nom or "")[:36]), border=1)
            pdf.cell(60, 6, _pdf_safe((d.motif or "-")[:34]), border=1)
            pdf.cell(35, 6, _fmt_num(d.montant), border=1, align="R")
            pdf.ln()
    else:
        pdf.cell(186, 6, _pdf_safe("Aucun don enregistré sur cet exercice."), border=1, align="C")
        pdf.ln()

    pdf.ln(6)

    # Tableau 3 : Détail des Dépenses
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_text_color(190, 18, 60)
    pdf.cell(0, 6, _pdf_safe(f"3. JOURNAL DES DÉPENSES ({annee})"), ln=True)
    pdf.set_fill_color(159, 18, 57)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8)
    pdf.cell(26, 6.5, "Date", border=1, fill=True)
    pdf.cell(75, 6.5, _pdf_safe("Libellé"), border=1, fill=True)
    pdf.cell(50, 6.5, _pdf_safe("Catégorie"), border=1, fill=True)
    pdf.cell(35, 6.5, _pdf_safe(f"Montant ({asso.devise})"), border=1, align="R", fill=True)
    pdf.ln()

    pdf.set_text_color(30, 30, 30)
    pdf.set_font("Helvetica", "", 8)
    if depenses:
        for d in depenses:
            pdf.cell(26, 6, _pdf_safe(d.date_depense), border=1)
            pdf.cell(75, 6, _pdf_safe((d.libelle or "")[:42]), border=1)
            pdf.cell(50, 6, _pdf_safe((d.categorie or "")[:26]), border=1)
            pdf.cell(35, 6, _fmt_num(d.montant), border=1, align="R")
            pdf.ln()
    else:
        pdf.cell(186, 6, _pdf_safe("Aucune dépense enregistrée sur cet exercice."), border=1, align="C")
        pdf.ln()

    # Bloc Signatures Assemblée Générale
    pdf.ln(10)
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_text_color(50, 50, 50)
    pdf.cell(93, 6, _pdf_safe("Visa du Trésorier Général"), align="C")
    pdf.cell(93, 6, _pdf_safe("Visa du Président"), align="C")
    pdf.ln(14)
    pdf.set_font("Helvetica", "I", 8)
    pdf.cell(93, 5, "Signature & Cachet", align="C")
    pdf.cell(93, 5, "Signature & Cachet", align="C")

    enregistrer_audit(db, user, "EXPORT_COMPTABLE", f"Export PDF du grand livre & bilan AG {annee}")
    db.commit()

    pdf_bytes = bytes(pdf.output())
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="Grand_Livre_AG_{annee}.pdf"'}
    )
