import os
import json
import shutil
import subprocess
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(BASE_DIR, "datos.json")
with open(DATA_PATH, "r", encoding="utf-8") as f:
    DATA = json.load(f)

CHROME_CANDIDATES = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
]
LOGO_SRC = os.path.join(
    os.path.dirname(BASE_DIR),
    "P-2026-0066-nuevo-edificio-juzgados-ciutadella-menorca-grupo-ortiz",
    "logo-ham.svg",
)
LOGO_DST = os.path.join(BASE_DIR, "logo-ham.svg")
if os.path.exists(LOGO_SRC) and not os.path.exists(LOGO_DST):
    shutil.copy2(LOGO_SRC, LOGO_DST)


def eur(val):
    if val is None:
        return "0,00 €"
    return f"{val:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def num(val, dec=2):
    if val is None:
        return "0,00"
    fmt = f"{{:,.{dec}f}}"
    return fmt.format(val).replace(",", "X").replace(".", ",").replace("X", ".")


def pct(val, signed=False):
    sign = "+" if signed and val > 0 else ""
    return f"{sign}{val:.1f}%".replace(".", ",")


def compute_aggregates():
    """Precompute exact rounded aggregates matching line-by-line billing."""
    all_items = []
    pkg_stats = {}
    blk_stats = []
    orig_stats = {
        "PROPIO": {"pem": 0.0, "cost": 0.0, "sell": 0.0, "count": 0},
        "SUBCONTRATA": {"pem": 0.0, "cost": 0.0, "sell": 0.0, "count": 0},
    }
    cost_comp = {"mat": 0.0, "log": 0.0, "mo": 0.0}

    for pkg in DATA["paquetes"]:
        p_pem = p_cost = p_sell = 0.0
        p_cnt = 0
        for blk in pkg["bloques"]:
            b_pem = b_cost = b_sell = 0.0
            for it in blk["partidas"]:
                q = it["cantidad"]
                pem_imp = round(q * it["pem_unitario"], 2)
                cost_imp = round(q * it["coste_unitario"], 2)
                sell_imp = round(q * it["venta_unitario"], 2)
                mat_imp = round(q * it["coste_mat"], 2)
                log_imp = round(q * it["coste_log"], 2)
                mo_imp = round(q * it["coste_mo"], 2)
                marg_eur = round(sell_imp - cost_imp, 2)
                marg_pct = (marg_eur / sell_imp * 100.0) if sell_imp else 0.0
                dev_eur = round(sell_imp - pem_imp, 2)
                dev_pct = (dev_eur / pem_imp * 100.0) if pem_imp else 0.0

                rec = dict(it)
                rec.update(
                    {
                        "pkg_id": pkg["id"],
                        "pkg_codigo": pkg["codigo"],
                        "blk_id": blk["id"],
                        "blk_titulo": blk["titulo"],
                        "pem_imp": pem_imp,
                        "cost_imp": cost_imp,
                        "sell_imp": sell_imp,
                        "mat_imp": mat_imp,
                        "log_imp": log_imp,
                        "mo_imp": mo_imp,
                        "marg_eur": marg_eur,
                        "marg_pct": marg_pct,
                        "dev_eur": dev_eur,
                        "dev_pct": dev_pct,
                    }
                )
                all_items.append(rec)

                b_pem = round(b_pem + pem_imp, 2)
                b_cost = round(b_cost + cost_imp, 2)
                b_sell = round(b_sell + sell_imp, 2)

                orig = it["origen"]
                orig_stats[orig]["pem"] = round(orig_stats[orig]["pem"] + pem_imp, 2)
                orig_stats[orig]["cost"] = round(orig_stats[orig]["cost"] + cost_imp, 2)
                orig_stats[orig]["sell"] = round(orig_stats[orig]["sell"] + sell_imp, 2)
                orig_stats[orig]["count"] += 1

                cost_comp["mat"] = round(cost_comp["mat"] + mat_imp, 2)
                cost_comp["log"] = round(cost_comp["log"] + log_imp, 2)
                cost_comp["mo"] = round(cost_comp["mo"] + mo_imp, 2)

            b_marg = round(b_sell - b_cost, 2)
            blk_stats.append(
                {
                    "pkg_id": pkg["id"],
                    "pkg_codigo": pkg["codigo"],
                    "blk_id": blk["id"],
                    "titulo": blk["titulo"],
                    "count": len(blk["partidas"]),
                    "pem": b_pem,
                    "cost": b_cost,
                    "sell": b_sell,
                    "marg_eur": b_marg,
                    "marg_pct": (b_marg / b_sell * 100.0) if b_sell else 0.0,
                    "dev_eur": round(b_sell - b_pem, 2),
                    "dev_pct": ((b_sell - b_pem) / b_pem * 100.0) if b_pem else 0.0,
                }
            )
            p_pem = round(p_pem + b_pem, 2)
            p_cost = round(p_cost + b_cost, 2)
            p_sell = round(p_sell + b_sell, 2)
            p_cnt += len(blk["partidas"])

        p_marg = round(p_sell - p_cost, 2)
        pkg_stats[pkg["id"]] = {
            "codigo": pkg["codigo"],
            "titulo": pkg["titulo"],
            "count": p_cnt,
            "pem": p_pem,
            "cost": p_cost,
            "sell": p_sell,
            "marg_eur": p_marg,
            "marg_pct": (p_marg / p_sell * 100.0) if p_sell else 0.0,
            "dev_eur": round(p_sell - p_pem, 2),
            "dev_pct": ((p_sell - p_pem) / p_pem * 100.0) if p_pem else 0.0,
        }

    tot_pem = round(sum(v["pem"] for v in pkg_stats.values()), 2)
    tot_cost = round(sum(v["cost"] for v in pkg_stats.values()), 2)
    tot_sell = round(sum(v["sell"] for v in pkg_stats.values()), 2)
    tot_marg = round(tot_sell - tot_cost, 2)
    tot_iva = round(tot_sell * 0.21, 2)
    tot_con_iva = round(tot_sell + tot_iva, 2)

    return {
        "items": all_items,
        "pkg_stats": pkg_stats,
        "blk_stats": blk_stats,
        "orig_stats": orig_stats,
        "cost_comp": cost_comp,
        "totals": {
            "count": len(all_items),
            "pem": tot_pem,
            "cost": tot_cost,
            "sell": tot_sell,
            "marg_eur": tot_marg,
            "marg_pct": (tot_marg / tot_sell * 100.0) if tot_sell else 0.0,
            "dev_eur": round(tot_sell - tot_pem, 2),
            "dev_pct": ((tot_sell - tot_pem) / tot_pem * 100.0) if tot_pem else 0.0,
            "iva": tot_iva,
            "con_iva": tot_con_iva,
            "peso_obra_pct": tot_pem / DATA["proyecto"]["pem_obra_total"] * 100.0,
        },
    }


AGG = compute_aggregates()


# =========================================================================
# 1. GENERACIÓN DEL LIBRO EXCEL CON FÓRMULAS ACTIVAS (5 PESTAÑAS)
# =========================================================================
def create_excel():
    wb = Workbook()

    NAVY = "0F172A"
    BLUE = "1E3A8A"
    GOLD = "B45309"
    SOFT = "F8FAFC"
    CAP_BG = "E2E8F0"
    TOT_BG = "FEF3C7"
    GREEN_BG = "DCFCE7"
    RED_BG = "FEE2E2"
    AMBER_BG = "FEF9C3"

    f_title = Font(name="Segoe UI", size=13, bold=True, color=NAVY)
    f_sub = Font(name="Segoe UI", size=9.5, bold=True, color=GOLD)
    f_hdr = Font(name="Segoe UI", size=9.5, bold=True, color="FFFFFF")
    f_cap = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    f_bold = Font(name="Segoe UI", size=9, bold=True, color="0F172A")
    f_reg = Font(name="Segoe UI", size=9, color="1E293B")
    f_muted = Font(name="Segoe UI", size=8.5, color="475569")
    f_tot = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    f_green = Font(name="Segoe UI", size=9, bold=True, color="166534")
    f_red = Font(name="Segoe UI", size=9, bold=True, color="991B1B")

    fill_hdr = PatternFill("solid", fgColor=NAVY)
    fill_blue = PatternFill("solid", fgColor=BLUE)
    fill_cap = PatternFill("solid", fgColor=CAP_BG)
    fill_soft = PatternFill("solid", fgColor=SOFT)
    fill_tot = PatternFill("solid", fgColor=TOT_BG)
    fill_green = PatternFill("solid", fgColor=GREEN_BG)
    fill_red = PatternFill("solid", fgColor=RED_BG)
    fill_amber = PatternFill("solid", fgColor=AMBER_BG)

    thin = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color=NAVY)
    dbl_navy = Side(style="double", color=NAVY)
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_tot = Border(top=Side(style="thin", color=NAVY), bottom=dbl_navy, left=thin, right=thin)

    FMT_EUR = '#,##0.00 "€"'
    FMT_QTY = "#,##0.00"
    FMT_PCT = "0.0%"
    FMT_SPCT = "+0.0%;-0.0%;0.0%"

    # ------------------------------------------------------------------
    # PESTAÑA 4 PRIMERO (ESCANDALLO INTERNO) PARA VINCULAR FÓRMULAS
    # Creamos todas las hojas en orden visual deseado
    # ------------------------------------------------------------------
    ws_res = wb.active
    ws_res.title = "Resumen Ejecutivo"
    ws_carp = wb.create_sheet("Oferta Carpinteria (29)")
    ws_estr = wb.create_sheet("Oferta Estructura (3)")
    ws_esc = wb.create_sheet("Escandallo Interno (32)")
    ws_risk = wb.create_sheet("Auditoria Riesgos y RFQ")

    # ------------------------------------------------------------------
    # HOJA 4: ESCANDALLO INTERNO (32 PARTIDAS CON FÓRMULAS)
    # ------------------------------------------------------------------
    ws_esc.merge_cells("A1:P1")
    ws_esc["A1"] = f"ESCANDALLO INTERNO CONFIDENCIAL · {DATA['codigo']} · {DATA['proyecto']['titulo']}"
    ws_esc["A1"].font = f_title
    ws_esc.merge_cells("A2:P2")
    ws_esc["A2"] = (
        f"HAM Menorca (Dixis Recursos y Soluciones S.L.) · Alcance: Suministro, flete marítimo Barcelona→Menorca, "
        f"fabricación Sant Lluís y montaje Ciutadella · Fecha: {DATA['fecha']}"
    )
    ws_esc["A2"].font = f_muted

    esc_headers = [
        "PAQ.",
        "BLOQUE",
        "CÓDIGO",
        "CONCEPTO / PARTIDA",
        "ORIGEN",
        "UD",
        "MEDICIÓN",
        "PEM UNIT.",
        "PEM IMPORTE",
        "MAT/SUBC. U.",
        "FLETE/LOG. U.",
        "MO/TALLER U.",
        "COSTE UNIT.",
        "COSTE TOTAL",
        "VENTA UNIT.",
        "VENTA TOTAL",
        "MARGEN €",
        "MARGEN %",
        "DESV. vs PEM €",
        "DESV. %",
        "RIESGO",
        "OBSERVACIONES DE AUDITORÍA",
    ]
    # Ajustar cabecera merge A1:V1
    ws_esc.unmerge_cells("A1:P1")
    ws_esc.unmerge_cells("A2:P2")
    ws_esc.merge_cells("A1:V1")
    ws_esc.merge_cells("A2:V2")

    r = 4
    for c, h in enumerate(esc_headers, 1):
        cell = ws_esc.cell(r, c, h)
        cell.fill = fill_hdr
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_cell
    ws_esc.row_dimensions[r].height = 28
    r += 1

    esc_start_row = r
    blk_row_ranges = {}
    for pkg in DATA["paquetes"]:
        for blk in pkg["bloques"]:
            b_start = r
            for idx, it in enumerate(blk["partidas"]):
                ws_esc.cell(r, 1, pkg["id"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 2, blk["id"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 3, it["codigo"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 4, it["descripcion_corta"]).alignment = Alignment(vertical="center", wrap_text=True)
                ws_esc.cell(r, 5, it["origen"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 6, it["ud"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 7, it["cantidad"]).number_format = FMT_QTY
                ws_esc.cell(r, 8, it["pem_unitario"]).number_format = FMT_EUR
                ws_esc.cell(r, 9, f"=ROUND(G{r}*H{r},2)").number_format = FMT_EUR
                ws_esc.cell(r, 10, it["coste_mat"]).number_format = FMT_EUR
                ws_esc.cell(r, 11, it["coste_log"]).number_format = FMT_EUR
                ws_esc.cell(r, 12, it["coste_mo"]).number_format = FMT_EUR
                ws_esc.cell(r, 13, f"=SUM(J{r}:L{r})").number_format = FMT_EUR
                ws_esc.cell(r, 14, f"=ROUND(G{r}*M{r},2)").number_format = FMT_EUR
                ws_esc.cell(r, 15, it["venta_unitario"]).number_format = FMT_EUR
                ws_esc.cell(r, 16, f"=ROUND(G{r}*O{r},2)").number_format = FMT_EUR
                ws_esc.cell(r, 17, f"=P{r}-N{r}").number_format = FMT_EUR
                ws_esc.cell(r, 18, f"=IF(P{r}=0,0,Q{r}/P{r})").number_format = FMT_PCT
                ws_esc.cell(r, 19, f"=P{r}-I{r}").number_format = FMT_EUR
                ws_esc.cell(r, 20, f"=IF(I{r}=0,0,S{r}/I{r})").number_format = FMT_SPCT
                ws_esc.cell(r, 21, it["riesgo"]).alignment = Alignment(horizontal="center", vertical="center")
                ws_esc.cell(r, 22, it["obs_licitacion"]).alignment = Alignment(vertical="center", wrap_text=True)

                for c in range(1, 23):
                    cell = ws_esc.cell(r, c)
                    cell.border = b_cell
                    cell.font = f_bold if c in (3, 14, 16) else f_reg
                    if idx % 2 == 1:
                        cell.fill = fill_soft
                if it["riesgo"] == "CRITICO":
                    ws_esc.cell(r, 21).fill = fill_red
                    ws_esc.cell(r, 21).font = f_red
                elif it["riesgo"] == "ALTO":
                    ws_esc.cell(r, 21).fill = fill_amber
                elif it["riesgo"] == "BAJO":
                    ws_esc.cell(r, 21).fill = fill_green
                    ws_esc.cell(r, 21).font = f_green
                ws_esc.row_dimensions[r].height = 34
                r += 1
            b_end = r - 1
            blk_row_ranges[(pkg["id"], blk["id"])] = (b_start, b_end)

    esc_end_row = r - 1
    # Fila total escandallo
    ws_esc.merge_cells(f"A{r}:F{r}")
    ws_esc.cell(r, 1, "TOTAL CONJUNTO ESTUDIO DE LICITACIÓN (32 PARTIDAS · SIN IVA)").font = f_tot
    ws_esc.cell(r, 9, f"=SUM(I{esc_start_row}:I{esc_end_row})").number_format = FMT_EUR
    ws_esc.cell(r, 14, f"=SUM(N{esc_start_row}:N{esc_end_row})").number_format = FMT_EUR
    ws_esc.cell(r, 16, f"=SUM(P{esc_start_row}:P{esc_end_row})").number_format = FMT_EUR
    ws_esc.cell(r, 17, f"=P{r}-N{r}").number_format = FMT_EUR
    ws_esc.cell(r, 18, f"=IF(P{r}=0,0,Q{r}/P{r})").number_format = FMT_PCT
    ws_esc.cell(r, 19, f"=P{r}-I{r}").number_format = FMT_EUR
    ws_esc.cell(r, 20, f"=IF(I{r}=0,0,S{r}/I{r})").number_format = FMT_SPCT
    for c in range(1, 23):
        cell = ws_esc.cell(r, c)
        cell.fill = fill_tot
        cell.border = b_tot
        if c >= 7:
            cell.font = f_tot
    ws_esc.row_dimensions[r].height = 24
    esc_tot_row = r

    esc_widths = [7, 8, 10, 42, 13, 8, 10, 11, 13, 11, 11, 11, 11, 13, 11, 13, 13, 10, 13, 10, 10, 46]
    for i, w in enumerate(esc_widths, 1):
        ws_esc.column_dimensions[get_column_letter(i)].width = w
    ws_esc.freeze_panes = "E5"

    # ------------------------------------------------------------------
    # HOJAS 2 Y 3: OFERTA CARPINTERÍA (29) Y OFERTA ESTRUCTURA (3)
    # (Misma estructura que los Excel del cliente, lista para entregar)
    # ------------------------------------------------------------------
    def build_offer_sheet(ws, pkg_obj):
        ws.merge_cells("A1:J1")
        ws["A1"] = f"{DATA['emisor']['marca_comercial']} · OFERTA {pkg_obj['codigo']} — {pkg_obj['titulo']}"
        ws["A1"].font = f_title
        ws.merge_cells("A2:J2")
        ws["A2"] = (
            f"Obra: {DATA['proyecto']['titulo']} ({DATA['proyecto']['expediente']}) · "
            f"Referencia oferta: {DATA['codigo']} · Fecha: {DATA['fecha']} · Precios en € sin IVA"
        )
        ws["A2"].font = f_muted

        headers = [
            "Código",
            "Descripción técnica de oferta",
            "Medición",
            "Ud",
            "Precio proyecto (PEM)",
            "Importe proyecto (PEM)",
            "Ámbito / zona",
            "Precio ofertado HAM",
            "Importe ofertado HAM",
            "Observaciones del ofertante",
        ]
        rr = 4
        for c, h in enumerate(headers, 1):
            cell = ws.cell(rr, c, h)
            cell.fill = fill_hdr
            cell.font = f_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = b_cell
        ws.row_dimensions[rr].height = 26
        rr += 1

        subtotal_rows = []
        for blk in pkg_obj["bloques"]:
            ws.merge_cells(f"A{rr}:J{rr}")
            ws.cell(rr, 1, blk["titulo"]).font = f_cap
            ws.cell(rr, 1).fill = fill_cap
            for c in range(1, 11):
                ws.cell(rr, c).fill = fill_cap
                ws.cell(rr, c).border = b_cell
            ws.row_dimensions[rr].height = 22
            rr += 1

            blk_start = rr
            for idx, it in enumerate(blk["partidas"]):
                ws.cell(rr, 1, it["codigo"]).alignment = Alignment(horizontal="center", vertical="center")
                ws.cell(rr, 2, it["descripcion_comercial"]).alignment = Alignment(vertical="center", wrap_text=True)
                ws.cell(rr, 3, it["cantidad"]).number_format = FMT_QTY
                ws.cell(rr, 4, it["ud"]).alignment = Alignment(horizontal="center", vertical="center")
                ws.cell(rr, 5, it["pem_unitario"]).number_format = FMT_EUR
                ws.cell(rr, 6, f"=ROUND(C{rr}*E{rr},2)").number_format = FMT_EUR
                ws.cell(rr, 7, it["ambito"]).alignment = Alignment(vertical="center", wrap_text=True)
                ws.cell(rr, 8, it["venta_unitario"]).number_format = FMT_EUR
                ws.cell(rr, 9, f"=ROUND(C{rr}*H{rr},2)").number_format = FMT_EUR
                # Observación comercial limpia (sin márgenes ni costes)
                obs_cli = it["obs_licitacion"].split("PALANCA")[0].split("HOLGURA")[0].strip()
                if not obs_cli or "margen" in obs_cli.lower() or "coste" in obs_cli.lower() or "colchón" in obs_cli.lower():
                    obs_cli = "Suministro, transporte a Menorca y montaje en obra según condiciones técnicas de la oferta."
                ws.cell(rr, 10, obs_cli).alignment = Alignment(vertical="center", wrap_text=True)

                for c in range(1, 11):
                    cell = ws.cell(rr, c)
                    cell.border = b_cell
                    cell.font = f_bold if c in (1, 8, 9) else f_reg
                    if idx % 2 == 1:
                        cell.fill = fill_soft
                ws.row_dimensions[rr].height = 46
                rr += 1

            blk_end = rr - 1
            ws.merge_cells(f"A{rr}:E{rr}")
            ws.cell(rr, 1, f"Subtotal {blk['titulo'].split('·')[0].strip()}").font = f_bold
            ws.cell(rr, 1).alignment = Alignment(horizontal="right", vertical="center")
            ws.cell(rr, 6, f"=SUM(F{blk_start}:F{blk_end})").number_format = FMT_EUR
            ws.cell(rr, 9, f"=SUM(I{blk_start}:I{blk_end})").number_format = FMT_EUR
            ws.cell(rr, 10, f"=IF(F{rr}=0,0,(I{rr}-F{rr})/F{rr})").number_format = FMT_SPCT
            for c in range(1, 11):
                cell = ws.cell(rr, c)
                cell.fill = fill_cap
                cell.border = b_cell
                if c in (6, 9, 10):
                    cell.font = f_bold
            ws.row_dimensions[rr].height = 22
            subtotal_rows.append(rr)
            rr += 1

        # Total paquete
        ws.merge_cells(f"A{rr}:E{rr}")
        ws.cell(rr, 1, f"TOTAL {pkg_obj['codigo']} (BASE IMPONIBLE SIN IVA)").font = f_tot
        ws.cell(rr, 1).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(rr, 6, "=" + "+".join(f"F{s}" for s in subtotal_rows)).number_format = FMT_EUR
        ws.cell(rr, 9, "=" + "+".join(f"I{s}" for s in subtotal_rows)).number_format = FMT_EUR
        ws.cell(rr, 10, f"=IF(F{rr}=0,0,(I{rr}-F{rr})/F{rr})").number_format = FMT_SPCT
        for c in range(1, 11):
            cell = ws.cell(rr, c)
            cell.fill = fill_tot
            cell.border = b_tot
            if c in (6, 9, 10):
                cell.font = f_tot
        ws.row_dimensions[rr].height = 24
        base_r = rr
        rr += 1

        ws.merge_cells(f"A{rr}:H{rr}")
        ws.cell(rr, 1, "IVA 21%").alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(rr, 1).font = f_bold
        ws.cell(rr, 9, f"=ROUND(I{base_r}*0.21,2)").number_format = FMT_EUR
        ws.cell(rr, 9).font = f_bold
        for c in range(1, 11):
            ws.cell(rr, c).border = b_cell
        rr += 1

        ws.merge_cells(f"A{rr}:H{rr}")
        ws.cell(rr, 1, f"TOTAL {pkg_obj['codigo']} CON IVA (21%)").alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(rr, 1).font = f_tot
        ws.cell(rr, 9, f"=I{base_r}+I{rr-1}").number_format = FMT_EUR
        ws.cell(rr, 9).font = f_tot
        for c in range(1, 11):
            ws.cell(rr, c).fill = fill_tot
            ws.cell(rr, c).border = b_tot
        ws.row_dimensions[rr].height = 24

        widths = [11, 56, 11, 9, 14, 15, 24, 15, 16, 36]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "C5"

    build_offer_sheet(ws_carp, DATA["paquetes"][0])
    build_offer_sheet(ws_estr, DATA["paquetes"][1])

    # ------------------------------------------------------------------
    # HOJA 1: RESUMEN EJECUTIVO (100% VINCULADO CON FÓRMULAS AL ESCANDALLO)
    # ------------------------------------------------------------------
    ws_res.merge_cells("A1:I1")
    ws_res["A1"] = f"ESTUDIO DE LICITACIÓN INTEGRAL · {DATA['codigo']} · JUZGADOS DE CIUTADELLA DE MENORCA"
    ws_res["A1"].font = f_title
    ws_res.merge_cells("A2:I2")
    ws_res["A2"] = (
        f"{DATA['emisor']['empresa']} ({DATA['emisor']['marca_comercial']}) · Expediente {DATA['proyecto']['expediente']} · "
        f"PEM Obra Total: {eur(DATA['proyecto']['pem_obra_total'])} · Plazo: 30 meses (Fórmula 821)"
    )
    ws_res["A2"].font = f_sub

    # Tabla 1: Resumen por Bloques
    r = 4
    ws_res.merge_cells(f"A{r}:I{r}")
    ws_res.cell(r, 1, "1. RESUMEN ECONÓMICO POR PAQUETE Y BLOQUE (FÓRMULAS VINCULADAS AL ESCANDALLO)").font = f_cap
    ws_res.cell(r, 1).fill = fill_cap
    for c in range(1, 10):
        ws_res.cell(r, c).fill = fill_cap
        ws_res.cell(r, c).border = b_cell
    r += 1

    res_hdrs = [
        "Paquete",
        "Bloque",
        "Part.",
        "PEM Proyecto (€)",
        "Coste Directo Menorca (€)",
        "Oferta Recomendada HAM (€)",
        "Margen Bruto (€)",
        "Margen %",
        "Desv. vs PEM %",
    ]
    for c, h in enumerate(res_hdrs, 1):
        cell = ws_res.cell(r, c, h)
        cell.fill = fill_hdr
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_cell
    ws_res.row_dimensions[r].height = 25
    r += 1

    blk_table_start = r
    for b in AGG["blk_stats"]:
        s_row, e_row = blk_row_ranges[(b["pkg_id"], b["blk_id"])]
        ws_res.cell(r, 1, b["pkg_codigo"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_res.cell(r, 2, b["titulo"]).alignment = Alignment(vertical="center")
        ws_res.cell(r, 3, b["count"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_res.cell(r, 4, f"=SUM('Escandallo Interno (32)'!I{s_row}:I{e_row})").number_format = FMT_EUR
        ws_res.cell(r, 5, f"=SUM('Escandallo Interno (32)'!N{s_row}:N{e_row})").number_format = FMT_EUR
        ws_res.cell(r, 6, f"=SUM('Escandallo Interno (32)'!P{s_row}:P{e_row})").number_format = FMT_EUR
        ws_res.cell(r, 7, f"=F{r}-E{r}").number_format = FMT_EUR
        ws_res.cell(r, 8, f"=IF(F{r}=0,0,G{r}/F{r})").number_format = FMT_PCT
        ws_res.cell(r, 9, f"=IF(D{r}=0,0,(F{r}-D{r})/D{r})").number_format = FMT_SPCT
        for c in range(1, 10):
            ws_res.cell(r, c).border = b_cell
            ws_res.cell(r, c).font = f_bold if c in (1, 6) else f_reg
        ws_res.row_dimensions[r].height = 21
        r += 1
    blk_table_end = r - 1

    # Total general
    ws_res.merge_cells(f"A{r}:B{r}")
    ws_res.cell(r, 1, "TOTAL CONJUNTO (PAQUETE 1 + PAQUETE 2 · SIN IVA)").font = f_tot
    ws_res.cell(r, 3, f"=SUM(C{blk_table_start}:C{blk_table_end})").alignment = Alignment(horizontal="center")
    ws_res.cell(r, 4, f"=SUM(D{blk_table_start}:D{blk_table_end})").number_format = FMT_EUR
    ws_res.cell(r, 5, f"=SUM(E{blk_table_start}:E{blk_table_end})").number_format = FMT_EUR
    ws_res.cell(r, 6, f"=SUM(F{blk_table_start}:F{blk_table_end})").number_format = FMT_EUR
    ws_res.cell(r, 7, f"=F{r}-E{r}").number_format = FMT_EUR
    ws_res.cell(r, 8, f"=IF(F{r}=0,0,G{r}/F{r})").number_format = FMT_PCT
    ws_res.cell(r, 9, f"=IF(D{r}=0,0,(F{r}-D{r})/D{r})").number_format = FMT_SPCT
    for c in range(1, 10):
        ws_res.cell(r, c).fill = fill_tot
        ws_res.cell(r, c).border = b_tot
        ws_res.cell(r, c).font = f_tot
    ws_res.row_dimensions[r].height = 24
    res_tot_row = r
    r += 1

    ws_res.merge_cells(f"A{r}:E{r}")
    ws_res.cell(r, 1, "IVA 21% sobre Oferta Recomendada HAM").alignment = Alignment(horizontal="right")
    ws_res.cell(r, 1).font = f_bold
    ws_res.cell(r, 6, f"=ROUND(F{res_tot_row}*0.21,2)").number_format = FMT_EUR
    ws_res.cell(r, 6).font = f_bold
    for c in range(1, 10):
        ws_res.cell(r, c).border = b_cell
    r += 1

    ws_res.merge_cells(f"A{r}:E{r}")
    ws_res.cell(r, 1, "TOTAL OFERTA RECOMENDADA HAM CON IVA (21%)").alignment = Alignment(horizontal="right")
    ws_res.cell(r, 1).font = f_tot
    ws_res.cell(r, 6, f"=F{res_tot_row}+F{r-1}").number_format = FMT_EUR
    ws_res.cell(r, 6).font = f_tot
    for c in range(1, 10):
        ws_res.cell(r, c).fill = fill_tot
        ws_res.cell(r, c).border = b_tot
    ws_res.row_dimensions[r].height = 23
    r += 2

    # Tabla 2: Desglose Fabricación Propia vs Subcontratas
    ws_res.merge_cells(f"A{r}:I{r}")
    ws_res.cell(r, 1, "2. DESGLOSE ESTRATÉGICO: FABRICACIÓN PROPIA HAM (SANT LLUÍS) vs SUBCONTRATAS / SUMINISTROS").font = f_cap
    for c in range(1, 10):
        ws_res.cell(r, c).fill = fill_cap
        ws_res.cell(r, c).border = b_cell
    r += 1
    for orig_key, label in [
        ("PROPIO", "Fabricación Directa HAM Menorca (Bloques E, F, Celdas 09.02.06-08 y Estructura 05.01-02)"),
        ("SUBCONTRATA", "Suministros / Subcontratas Gestionadas por HAM (Bloques A, B, Portis/Seccional, D y 13.08)"),
    ]:
        ws_res.merge_cells(f"A{r}:B{r}")
        ws_res.cell(r, 1, label).font = f_bold
        ws_res.cell(r, 3, f'=COUNTIF(\'Escandallo Interno (32)\'!E{esc_start_row}:E{esc_end_row},"{orig_key}")').alignment = Alignment(horizontal="center")
        ws_res.cell(r, 4, f'=SUMIF(\'Escandallo Interno (32)\'!E{esc_start_row}:E{esc_end_row},"{orig_key}",\'Escandallo Interno (32)\'!I{esc_start_row}:I{esc_end_row})').number_format = FMT_EUR
        ws_res.cell(r, 5, f'=SUMIF(\'Escandallo Interno (32)\'!E{esc_start_row}:E{esc_end_row},"{orig_key}",\'Escandallo Interno (32)\'!N{esc_start_row}:N{esc_end_row})').number_format = FMT_EUR
        ws_res.cell(r, 6, f'=SUMIF(\'Escandallo Interno (32)\'!E{esc_start_row}:E{esc_end_row},"{orig_key}",\'Escandallo Interno (32)\'!P{esc_start_row}:P{esc_end_row})').number_format = FMT_EUR
        ws_res.cell(r, 7, f"=F{r}-E{r}").number_format = FMT_EUR
        ws_res.cell(r, 8, f"=IF(F{r}=0,0,G{r}/F{r})").number_format = FMT_PCT
        ws_res.cell(r, 9, f"=IF(D{r}=0,0,(F{r}-D{r})/D{r})").number_format = FMT_SPCT
        for c in range(1, 10):
            ws_res.cell(r, c).border = b_cell
            if c >= 3:
                ws_res.cell(r, c).font = f_reg
        ws_res.row_dimensions[r].height = 22
        r += 1
    r += 1

    # Tabla 3: Comparativa 3 Escenarios
    ws_res.merge_cells(f"A{r}:I{r}")
    ws_res.cell(r, 1, "3. ESCENARIOS DE DECISIÓN COMERCIAL (BASE SIN IVA)").font = f_cap
    for c in range(1, 10):
        ws_res.cell(r, c).fill = fill_cap
        ws_res.cell(r, c).border = b_cell
    r += 1
    esc_cols = ["Escenario", "Criterio / Uso", "Factor", "PEM Base (€)", "Coste Estimado (€)", "Oferta Sin IVA (€)", "Margen Bruto (€)", "Margen %", "vs PEM %"]
    for c, h in enumerate(esc_cols, 1):
        cell = ws_res.cell(r, c, h)
        cell.fill = fill_blue
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_cell
    ws_res.row_dimensions[r].height = 24
    r += 1
    for i, sc in enumerate(DATA["escenarios"]):
        ws_res.cell(r, 1, sc["nombre"]).font = f_bold
        ws_res.cell(r, 2, sc["recomendacion"]).alignment = Alignment(wrap_text=True, vertical="center")
        ws_res.cell(r, 3, sc["multiplicador_venta"]).number_format = "0.000"
        ws_res.cell(r, 4, f"=D{res_tot_row}").number_format = FMT_EUR
        ws_res.cell(r, 5, sc["coste_base"]).number_format = FMT_EUR
        ws_res.cell(r, 6, sc["oferta_sin_iva"] if i != 1 else f"=F{res_tot_row}").number_format = FMT_EUR
        ws_res.cell(r, 7, f"=F{r}-E{r}").number_format = FMT_EUR
        ws_res.cell(r, 8, f"=IF(F{r}=0,0,G{r}/F{r})").number_format = FMT_PCT
        ws_res.cell(r, 9, f"=IF(D{r}=0,0,(F{r}-D{r})/D{r})").number_format = FMT_SPCT
        for c in range(1, 10):
            ws_res.cell(r, c).border = b_cell
            if i == 1:
                ws_res.cell(r, c).fill = fill_green
            if c not in (1, 2):
                ws_res.cell(r, c).font = f_bold if i == 1 else f_reg
        ws_res.row_dimensions[r].height = 38
        r += 1

    res_widths = [18, 48, 8, 16, 17, 17, 15, 11, 13]
    for i, w in enumerate(res_widths, 1):
        ws_res.column_dimensions[get_column_letter(i)].width = w

    # ------------------------------------------------------------------
    # HOJA 5: AUDITORÍA FORENSE, RIESGOS, RFQ Y UPSELL
    # ------------------------------------------------------------------
    ws_risk.merge_cells("A1:G1")
    ws_risk["A1"] = f"AUDITORÍA FORENSE DE PROYECTO, MATRIZ DE RIESGOS, RFQ Y OPORTUNIDADES · {DATA['codigo']}"
    ws_risk["A1"].font = f_title

    r = 3
    ws_risk.merge_cells(f"A{r}:G{r}")
    ws_risk.cell(r, 1, "1. HALLAZGOS CRÍTICOS DE AUDITORÍA (E.4 / E.5 / PLANOS / MEMORIA / PPT)").font = f_cap
    for c in range(1, 8):
        ws_risk.cell(r, c).fill = fill_cap
        ws_risk.cell(r, c).border = b_cell
    r += 1
    for c, h in enumerate(["ID", "Severidad", "Partida(s)", "Referencia Documental", "Hallazgo", "Impacto Económico", "Acción / Mitigación HAM"], 1):
        cell = ws_risk.cell(r, c, h)
        cell.fill = fill_hdr
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_cell
    ws_risk.row_dimensions[r].height = 24
    r += 1
    for h in DATA["hallazgos_forenses"]:
        ws_risk.cell(r, 1, h["id"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 2, h["severidad"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 3, h["partida"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 4, h["referencia"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 5, f"{h['titulo']}: {h['detalle']}").alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 6, h["impacto_economico"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 7, h["accion"]).alignment = Alignment(vertical="center", wrap_text=True)
        for c in range(1, 8):
            ws_risk.cell(r, c).border = b_cell
            ws_risk.cell(r, c).font = f_bold if c in (1, 2) else f_reg
        if h["severidad"] == "CRITICA":
            ws_risk.cell(r, 2).fill = fill_red
            ws_risk.cell(r, 2).font = f_red
        elif h["severidad"] == "ALTA":
            ws_risk.cell(r, 2).fill = fill_amber
        ws_risk.row_dimensions[r].height = 54
        r += 1

    r += 1
    ws_risk.merge_cells(f"A{r}:G{r}")
    ws_risk.cell(r, 1, "2. PLAN DE COMPRAS / RFQ PRIORITARIOS A PROVEEDORES EXTERNOS").font = f_cap
    for c in range(1, 8):
        ws_risk.cell(r, c).fill = fill_cap
        ws_risk.cell(r, c).border = b_cell
    r += 1
    for c, h in enumerate(["RFQ", "Urgencia", "Bloque / Código", "Familia de Compra", "Proveedores Objetivo", "Coste Base (€)", "Requisitos Técnicos Clave"], 1):
        cell = ws_risk.cell(r, c, h)
        cell.fill = fill_blue
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = b_cell
    r += 1
    for q in DATA["paquetes_rfq"]:
        ws_risk.cell(r, 1, q["id"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 2, q["urgencia"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 3, q["bloque"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 4, q["familia"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 5, q["proveedores_objetivo"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 6, q["peso_coste_eur"]).number_format = FMT_EUR
        ws_risk.cell(r, 7, q["clave_tecnica"]).alignment = Alignment(vertical="center", wrap_text=True)
        for c in range(1, 8):
            ws_risk.cell(r, c).border = b_cell
            ws_risk.cell(r, c).font = f_bold if c in (1, 6) else f_reg
        ws_risk.row_dimensions[r].height = 38
        r += 1

    r += 1
    ws_risk.merge_cells(f"A{r}:G{r}")
    ws_risk.cell(r, 1, "3. OPORTUNIDADES DE AMPLIACIÓN DE ALCANCE (PARTIDAS METÁLICAS FUERA DE LOS EXCEL)").font = f_cap
    for c in range(1, 8):
        ws_risk.cell(r, c).fill = fill_cap
        ws_risk.cell(r, c).border = b_cell
    r += 1
    for c, h in enumerate(["Código", "Medición", "Concepto", "PEM Proyecto (€)", "Venta Est. HAM (€)", "Nota Estratégica", ""], 1):
        cell = ws_risk.cell(r, c, h)
        cell.fill = fill_hdr
        cell.font = f_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = b_cell
    r += 1
    up_start = r
    for u in DATA["oportunidades_ampliacion"]:
        ws_risk.cell(r, 1, u["codigo"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 2, u["medicion"]).alignment = Alignment(horizontal="center", vertical="center")
        ws_risk.cell(r, 3, u["concepto"]).alignment = Alignment(vertical="center", wrap_text=True)
        ws_risk.cell(r, 4, u["pem_importe"]).number_format = FMT_EUR
        ws_risk.cell(r, 5, u["venta_ham"]).number_format = FMT_EUR
        ws_risk.merge_cells(f"F{r}:G{r}")
        ws_risk.cell(r, 6, u["nota"]).alignment = Alignment(vertical="center", wrap_text=True)
        for c in range(1, 8):
            ws_risk.cell(r, c).border = b_cell
            ws_risk.cell(r, c).font = f_reg
        ws_risk.row_dimensions[r].height = 30
        r += 1
    ws_risk.merge_cells(f"A{r}:C{r}")
    ws_risk.cell(r, 1, "POTENCIAL ADICIONAL TOTAL (UPSELL)").font = f_tot
    ws_risk.cell(r, 4, f"=SUM(D{up_start}:D{r-1})").number_format = FMT_EUR
    ws_risk.cell(r, 5, f"=SUM(E{up_start}:E{r-1})").number_format = FMT_EUR
    for c in range(1, 8):
        ws_risk.cell(r, c).fill = fill_tot
        ws_risk.cell(r, c).border = b_tot
        if c in (4, 5):
            ws_risk.cell(r, c).font = f_tot

    risk_widths = [11, 13, 22, 24, 48, 22, 38]
    for i, w in enumerate(risk_widths, 1):
        ws_risk.column_dimensions[get_column_letter(i)].width = w

    out_xlsx = os.path.join(BASE_DIR, "Estudio_Licitacion_P2026_0072_Juzgados_Ciutadella.xlsx")
    wb.save(out_xlsx)
    print("Excel generado:", out_xlsx)
    return out_xlsx


# =========================================================================
# 2. ESTUDIO DE LICITACIÓN INTERNO (CONFIDENCIAL HAM MENORCA) HTML + PDF
# =========================================================================
def build_svg_chart():
    """Generate crisp inline SVG horizontal bar chart comparing PEM vs Cost vs Offer by block."""
    blks = AGG["blk_stats"]
    max_val = max(max(b["pem"], b["sell"], b["cost"]) for b in blks)
    row_h = 38
    top_pad = 34
    left_pad = 195
    right_pad = 95
    chart_w = 500
    total_w = left_pad + chart_w + right_pad
    total_h = top_pad + len(blks) * row_h + 18

    def sx(v):
        return (v / max_val) * chart_w if max_val else 0

    lines = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {total_w} {total_h}" style="width:100%;height:auto;font-family:Segoe UI,Arial,sans-serif;">',
        f'<rect x="0" y="0" width="{total_w}" height="{total_h}" fill="#ffffff" rx="6"/>',
        # Legend
        f'<rect x="{left_pad}" y="8" width="11" height="9" fill="#94a3b8" rx="2"/><text x="{left_pad+15}" y="16" font-size="10" fill="#334155">PEM Proyecto</text>',
        f'<rect x="{left_pad+105}" y="8" width="11" height="9" fill="#1e3a8a" rx="2"/><text x="{left_pad+120}" y="16" font-size="10" fill="#334155">Coste Real Menorca</text>',
        f'<rect x="{left_pad+235}" y="8" width="11" height="9" fill="#b45309" rx="2"/><text x="{left_pad+250}" y="16" font-size="10" fill="#334155">Oferta Recomendada HAM</text>',
    ]
    # Grid lines
    for frac in [0.0, 0.25, 0.5, 0.75, 1.0]:
        gx = left_pad + frac * chart_w
        val_k = (max_val * frac) / 1000.0
        lines.append(f'<line x1="{gx:.1f}" y1="{top_pad-4}" x2="{gx:.1f}" y2="{total_h-14}" stroke="#e2e8f0" stroke-width="1"/>')
        lines.append(f'<text x="{gx:.1f}" y="{total_h-3}" font-size="8.5" fill="#64748b" text-anchor="middle">{val_k:.0f}k €</text>')

    short_labels = {
        ("CARP", "A"): "P1 · Bloque A (Lucernario + Mamparas)",
        ("CARP", "B"): "P1 · Bloque B (Cortafuegos 67 ud)",
        ("CARP", "C"): "P1 · Bloque C (Celdas + Portis/Secc.)",
        ("CARP", "D"): "P1 · Bloque D (Herrajes EN 1125/55)",
        ("CARP", "E"): "P1 · Bloque E (Cerrajería + Vidrio)",
        ("CARP", "F"): "P1 · Bloque F (Vallado 6mm + Cancelas)",
        ("ESTR", "EA"): "P2 · Bloque A (Estructura 5.792 kg)",
        ("ESTR", "EB"): "P2 · Bloque B (Intumescente REI-90)",
    }

    for i, b in enumerate(blks):
        y0 = top_pad + i * row_h
        lbl = short_labels.get((b["pkg_id"], b["blk_id"]), b["titulo"][:35])
        lines.append(f'<text x="{left_pad-8}" y="{y0+19}" font-size="9.5" font-weight="600" fill="#0f172a" text-anchor="end">{lbl}</text>')
        w_pem = max(2.0, sx(b["pem"]))
        w_cost = max(2.0, sx(b["cost"]))
        w_sell = max(2.0, sx(b["sell"]))
        lines.append(f'<rect x="{left_pad}" y="{y0+3}" width="{w_pem:.1f}" height="8" fill="#94a3b8" rx="1.5"/>')
        lines.append(f'<rect x="{left_pad}" y="{y0+13}" width="{w_cost:.1f}" height="8" fill="#1e3a8a" rx="1.5"/>')
        lines.append(f'<rect x="{left_pad}" y="{y0+23}" width="{w_sell:.1f}" height="8" fill="#b45309" rx="1.5"/>')
        dev_str = pct(b["dev_pct"], signed=True)
        dev_col = "#166534" if b["dev_pct"] <= 0 else "#b91c1c"
        x_txt = left_pad + max(w_pem, w_sell) + 6
        lines.append(f'<text x="{x_txt:.1f}" y="{y0+19}" font-size="9" font-weight="700" fill="{dev_col}">{eur(b["sell"]).replace(",00","")} ({dev_str})</text>')

    lines.append("</svg>")
    return "\n".join(lines)


def create_html_interno():
    t = AGG["totals"]
    p1 = AGG["pkg_stats"]["CARP"]
    p2 = AGG["pkg_stats"]["ESTR"]
    op = AGG["orig_stats"]["PROPIO"]
    osub = AGG["orig_stats"]["SUBCONTRATA"]
    cc = AGG["cost_comp"]

    # Filas tabla bloques
    blk_rows = ""
    for b in AGG["blk_stats"]:
        dev_cls = "pos" if b["dev_pct"] <= 0 else "neg"
        blk_rows += f"""
        <tr>
          <td><strong>{b['pkg_codigo']}</strong></td>
          <td>{b['titulo']}</td>
          <td class="c">{b['count']}</td>
          <td class="r">{eur(b['pem'])}</td>
          <td class="r">{eur(b['cost'])}</td>
          <td class="r"><strong>{eur(b['sell'])}</strong></td>
          <td class="r">{eur(b['marg_eur'])}</td>
          <td class="r">{pct(b['marg_pct'])}</td>
          <td class="r {dev_cls}">{pct(b['dev_pct'], signed=True)}</td>
        </tr>"""

    # Filas escenarios
    sc_rows = ""
    for i, sc in enumerate(DATA["escenarios"]):
        hl = ' class="highlight-row"' if i == 1 else ""
        sc_rows += f"""
        <tr{hl}>
          <td><strong>{sc['nombre']}</strong></td>
          <td class="r">{eur(sc['coste_base'])}</td>
          <td class="r"><strong>{eur(sc['oferta_sin_iva'])}</strong></td>
          <td class="r">{eur(sc['oferta_sin_iva']*1.21)}</td>
          <td class="r">{eur(sc['margen_euros'])}</td>
          <td class="r"><strong>{pct(sc['margen_pct'])}</strong></td>
          <td class="r {'pos' if sc['desviacion_pem_pct']<=0 else 'neg'}">{pct(sc['desviacion_pem_pct'], signed=True)}</td>
          <td class="small">{sc['recomendacion']}</td>
        </tr>"""

    # Filas escandallo completo (32 partidas)
    esc_rows = ""
    for pkg in DATA["paquetes"]:
        ps = AGG["pkg_stats"][pkg["id"]]
        esc_rows += f"""
        <tr class="pkg-row">
          <td colspan="11">{pkg['codigo']} · {pkg['titulo'].upper()} ({ps['count']} partidas · PEM {eur(ps['pem'])} → Oferta HAM {eur(ps['sell'])} · Margen {pct(ps['marg_pct'])})</td>
        </tr>"""
        for blk in pkg["bloques"]:
            esc_rows += f"""
            <tr class="blk-row">
              <td colspan="11">{blk['titulo']}</td>
            </tr>"""
            for it in [x for x in AGG["items"] if x["pkg_id"] == pkg["id"] and x["blk_id"] == blk["id"]]:
                r_cls = {"CRITICO": "b-crit", "ALTO": "b-high", "MEDIO": "b-med", "BAJO": "b-low"}[it["riesgo"]]
                o_cls = "b-prop" if it["origen"] == "PROPIO" else "b-sub"
                dev_cls = "pos" if it["dev_pct"] <= 0 else "neg"
                esc_rows += f"""
                <tr>
                  <td class="c"><strong>{it['codigo']}</strong></td>
                  <td>
                    <div class="item-title">{it['descripcion_corta']}</div>
                    <div class="item-obs">{it['obs_licitacion']}</div>
                  </td>
                  <td class="c"><span class="badge {o_cls}">{it['origen']}</span></td>
                  <td class="r">{num(it['cantidad'])}<br><span class="muted">{it['ud']}</span></td>
                  <td class="r">{eur(it['pem_unitario'])}<br><span class="muted">{eur(it['pem_imp'])}</span></td>
                  <td class="r">{eur(it['coste_unitario'])}<br><span class="muted">{eur(it['cost_imp'])}</span></td>
                  <td class="r"><strong>{eur(it['venta_unitario'])}</strong><br><span class="muted">{eur(it['sell_imp'])}</span></td>
                  <td class="r">{eur(it['marg_eur'])}</td>
                  <td class="r"><strong>{pct(it['marg_pct'])}</strong></td>
                  <td class="r {dev_cls}">{pct(it['dev_pct'], signed=True)}</td>
                  <td class="c"><span class="badge {r_cls}">{it['riesgo']}</span></td>
                </tr>"""

    # Hallazgos forenses
    hall_cards = ""
    for h in DATA["hallazgos_forenses"]:
        s_cls = {"CRITICA": "b-crit", "ALTA": "b-high", "MEDIA": "b-med"}[h["severidad"]]
        hall_cards += f"""
        <div class="finding-card">
          <div class="finding-head">
            <span><strong>{h['id']}</strong> · {h['partida']} — {h['titulo']}</span>
            <span class="badge {s_cls}">{h['severidad']}</span>
          </div>
          <div class="finding-ref">Ref. documental: {h['referencia']}</div>
          <p>{h['detalle']}</p>
          <div class="finding-foot">
            <div><strong>Impacto:</strong> {h['impacto_economico']}</div>
            <div><strong>Acción HAM:</strong> {h['accion']}</div>
          </div>
        </div>"""

    # RFIs
    rfi_lis = "".join(f"<li>{x}</li>" for x in DATA["aclaraciones_rfi"])

    # RFQs
    rfq_rows = ""
    for q in DATA["paquetes_rfq"]:
        rfq_rows += f"""
        <tr>
          <td class="c"><strong>{q['id']}</strong></td>
          <td class="c"><span class="badge {'b-crit' if 'CRÍTICA' in q['urgencia'] else 'b-high' if 'ALTA' in q['urgencia'] else 'b-med'}">{q['urgencia']}</span></td>
          <td><strong>{q['familia']}</strong><br><span class="muted">{q['bloque']}</span></td>
          <td>{q['proveedores_objetivo']}</td>
          <td class="r"><strong>{eur(q['peso_coste_eur'])}</strong></td>
          <td class="small">{q['clave_tecnica']}</td>
        </tr>"""

    # Upsell
    up_rows = ""
    tot_up_pem = sum(u["pem_importe"] for u in DATA["oportunidades_ampliacion"])
    tot_up_ham = sum(u["venta_ham"] for u in DATA["oportunidades_ampliacion"])
    for u in DATA["oportunidades_ampliacion"]:
        up_rows += f"""
        <tr>
          <td class="c"><strong>{u['codigo']}</strong></td>
          <td>{u['concepto']}</td>
          <td class="c">{u['medicion']}</td>
          <td class="r">{eur(u['pem_importe']) if u['pem_importe'] else 'No medido'}</td>
          <td class="r"><strong>{eur(u['venta_ham'])}</strong></td>
          <td class="small">{u['nota']}</td>
        </tr>"""

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Estudio de Licitación Interno {DATA['codigo']} · Juzgados de Ciutadella</title>
<style>
  @page {{ size: A4; margin: 11mm 10mm 13mm 10mm; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: "Segoe UI", Arial, sans-serif; color: #0f172a; background: #e2e8f0; font-size: 9.2pt; line-height: 1.38; }}
  .sheet {{ max-width: 210mm; margin: 14px auto; background: #fff; padding: 14mm 12mm; box-shadow: 0 12px 32px rgba(15,23,42,.15); }}
  @media print {{
    body {{ background: #fff; }}
    .sheet {{ max-width: none; margin: 0; padding: 0; box-shadow: none; }}
    .page-break {{ page-break-before: always; break-before: page; }}
  }}
  .top-bar {{ display: flex; justify-content: space-between; align-items: center; border-top: 5px solid #0f172a; border-bottom: 2px solid #b45309; padding: 10px 0 12px; margin-bottom: 12px; }}
  .brand {{ display: flex; align-items: center; gap: 12px; }}
  .brand img {{ height: 38px; filter: brightness(0) saturate(100%); }}
  .brand-txt h1 {{ margin: 0; font-size: 13.5pt; color: #0f172a; letter-spacing: -.2px; }}
  .brand-txt p {{ margin: 2px 0 0; font-size: 8pt; color: #475569; }}
  .doc-meta {{ text-align: right; }}
  .conf-tag {{ display: inline-block; background: #991b1b; color: #fff; font-size: 7.5pt; font-weight: 700; padding: 2px 8px; border-radius: 3px; letter-spacing: .5px; margin-bottom: 4px; }}
  .doc-code {{ font-size: 11pt; font-weight: 800; color: #0f172a; }}
  .doc-date {{ font-size: 8pt; color: #64748b; }}

  .meta-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 5px; padding: 9px 11px; margin-bottom: 12px; font-size: 8.2pt; }}
  .meta-grid div > strong:first-child {{ display: block; color: #64748b; font-size: 7pt; text-transform: uppercase; letter-spacing: .4px; }}

  .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; margin-bottom: 12px; }}
  .kpi {{ border: 1px solid #cbd5e1; border-top: 3.5px solid #0f172a; border-radius: 5px; padding: 8px 10px; background: #fff; }}
  .kpi.gold {{ border-top-color: #b45309; background: #fffbeb; }}
  .kpi.green {{ border-top-color: #166534; background: #f0fdf4; }}
  .kpi.blue {{ border-top-color: #1e3a8a; background: #eff6ff; }}
  .kpi .lbl {{ font-size: 7pt; font-weight: 700; text-transform: uppercase; color: #475569; letter-spacing: .4px; }}
  .kpi .val {{ font-size: 13pt; font-weight: 800; color: #0f172a; margin: 3px 0 2px; }}
  .kpi .sub {{ font-size: 7.4pt; color: #475569; }}

  h2 {{ font-size: 10.8pt; color: #0f172a; border-left: 4px solid #b45309; padding: 3px 0 3px 8px; margin: 14px 0 7px; background: #f8fafc; page-break-after: avoid; break-after: avoid; }}
  h3 {{ font-size: 9.5pt; color: #1e3a8a; margin: 10px 0 5px; page-break-after: avoid; }}
  p {{ margin: 4px 0 6px; }}

  .callout {{ background: #fffbeb; border: 1px solid #fcd34d; border-left: 4px solid #b45309; padding: 8px 10px; border-radius: 4px; margin: 8px 0 10px; font-size: 8.5pt; break-inside: avoid; }}
  .callout.blue {{ background: #eff6ff; border-color: #bfdbfe; border-left-color: #1e3a8a; }}
  .callout.red {{ background: #fef2f2; border-color: #fecaca; border-left-color: #991b1b; }}

  table {{ width: 100%; border-collapse: collapse; margin: 6px 0 10px; font-size: 7.8pt; }}
  thead {{ display: table-header-group; }}
  tr {{ break-inside: avoid; page-break-inside: avoid; }}
  th {{ background: #0f172a; color: #fff; padding: 5px 5px; text-align: left; font-weight: 700; border: 1px solid #0f172a; font-size: 7.3pt; }}
  td {{ padding: 4.5px 5px; border: 1px solid #cbd5e1; vertical-align: top; }}
  tbody tr:nth-child(even) {{ background: #f8fafc; }}
  .r {{ text-align: right; white-space: nowrap; }}
  .c {{ text-align: center; }}
  .small {{ font-size: 7.3pt; line-height: 1.3; }}
  .muted {{ color: #64748b; font-size: 7pt; }}
  .pos {{ color: #166534; font-weight: 700; }}
  .neg {{ color: #b91c1c; font-weight: 700; }}
  .tot-row td {{ background: #fef3c7 !important; font-weight: 800; border-top: 1.5px solid #0f172a; border-bottom: 2px solid #0f172a; }}
  .highlight-row td {{ background: #dcfce7 !important; }}
  .pkg-row td {{ background: #1e3a8a !important; color: #fff; font-weight: 700; font-size: 8pt; padding: 5px 6px; }}
  .blk-row td {{ background: #e2e8f0 !important; color: #0f172a; font-weight: 700; font-size: 7.7pt; padding: 4px 6px; }}

  .item-title {{ font-weight: 600; color: #0f172a; }}
  .item-obs {{ font-size: 7pt; color: #475569; margin-top: 2px; line-height: 1.25; }}

  .badge {{ display: inline-block; padding: 1.5px 5px; border-radius: 3px; font-size: 6.7pt; font-weight: 700; letter-spacing: .2px; }}
  .b-crit {{ background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }}
  .b-high {{ background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }}
  .b-med {{ background: #e0f2fe; color: #075985; border: 1px solid #7dd3fc; }}
  .b-low {{ background: #dcfce7; color: #166534; border: 1px solid #86efac; }}
  .b-prop {{ background: #0f172a; color: #fff; }}
  .b-sub {{ background: #e2e8f0; color: #334155; }}

  .chart-box {{ border: 1px solid #cbd5e1; border-radius: 5px; padding: 6px; margin: 8px 0 10px; background: #fff; break-inside: avoid; }}
  .two-col {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; break-inside: avoid; }}
  .box {{ border: 1px solid #cbd5e1; border-radius: 5px; padding: 8px 10px; background: #f8fafc; font-size: 8.1pt; }}
  .box h4 {{ margin: 0 0 5px; color: #0f172a; font-size: 8.8pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 3px; }}
  ul, ol {{ margin: 4px 0 6px; padding-left: 16px; }}
  li {{ margin-bottom: 3px; }}

  .finding-card {{ border: 1px solid #cbd5e1; border-radius: 5px; padding: 7px 9px; margin-bottom: 7px; background: #fff; break-inside: avoid; font-size: 8pt; }}
  .finding-head {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 2px; color: #0f172a; }}
  .finding-ref {{ font-size: 7.2pt; color: #64748b; margin-bottom: 4px; font-style: italic; }}
  .finding-foot {{ display: grid; grid-template-columns: 1fr 1fr; gap: 8px; background: #f8fafc; padding: 5px 7px; border-radius: 3px; margin-top: 5px; font-size: 7.5pt; }}

  footer {{ margin-top: 14px; border-top: 1px solid #cbd5e1; padding-top: 6px; font-size: 7.3pt; color: #64748b; display: flex; justify-content: space-between; }}
</style>
</head>
<body>
<div class="sheet">

  <div class="top-bar">
    <div class="brand">
      <img src="logo-ham.svg" alt="HAM Menorca">
      <div class="brand-txt">
        <h1>ESTUDIO INTEGRAL DE LICITACIÓN · INTERNO</h1>
        <p>{DATA['emisor']['empresa']} · {DATA['emisor']['marca_comercial']} · CIF {DATA['emisor']['cif']}</p>
        <p>{DATA['emisor']['domicilio']} ({DATA['emisor']['codigo_postal']} {DATA['emisor']['poblacion']}) · {DATA['emisor']['web']}</p>
      </div>
    </div>
    <div class="doc-meta">
      <div class="conf-tag">CONFIDENCIAL · USO INTERNO DIRECCIÓN</div>
      <div class="doc-code">{DATA['codigo']}</div>
      <div class="doc-date">Emitido: {DATA['fecha']} · Ref: {DATA['referencia']}</div>
    </div>
  </div>

  <div class="meta-grid">
    <div><strong>Obra y Expediente</strong>{DATA['proyecto']['titulo']}<br>{DATA['proyecto']['expediente']} · Carrer d'Orient S/N, Ciutadella</div>
    <div><strong>Promotor y Proyectista</strong>Ministerio de la Presidencia, Justicia y R. Cortes (SGOP)<br>Arq.: {DATA['proyecto']['arquitectos']}</div>
    <div><strong>Magnitud de la Licitación</strong>PEM Obra: {eur(DATA['proyecto']['pem_obra_total'])} · PBL: {eur(DATA['proyecto']['pbl_con_iva'])}<br>Plazo: 30 meses · Revisión: Fórmula 821</div>
    <div><strong>Alcance Estudiado</strong>Paquete 1 Carpintería Metálica (29 part.) + Paquete 2 Estructura + Intumescente (3 part.) · <strong>32 partidas</strong></div>
    <div><strong>Modalidad de Ejecución</strong>Suministro, flete marítimo Barcelona→Menorca, fabricación Sant Lluís y montaje completo en Ciutadella</div>
    <div><strong>Exposición Ambiental y Base PEM</strong>Proyecto: <strong>XS1</strong> (marino) → HAM <strong>C4/C5-M</strong><br>PEM redactado con Base Madrid (Área 2)</div>
  </div>

  <div class="kpi-grid">
    <div class="kpi">
      <div class="lbl">PEM Proyecto Combinado</div>
      <div class="val">{eur(t['pem'])}</div>
      <div class="sub">3,90% del PEM total obra · 32 partidas</div>
    </div>
    <div class="kpi blue">
      <div class="lbl">Coste Directo Real Menorca</div>
      <div class="val">{eur(t['cost'])}</div>
      <div class="sub">Mat/Subc {eur(cc['mat'])} · Log {eur(cc['log'])} · MO {eur(cc['mo'])}</div>
    </div>
    <div class="kpi gold">
      <div class="lbl">Oferta Recomendada HAM</div>
      <div class="val">{eur(t['sell'])}</div>
      <div class="sub"><strong>{pct(t['dev_pct'], signed=True)} vs PEM</strong> · Con IVA: {eur(t['con_iva'])}</div>
    </div>
    <div class="kpi green">
      <div class="lbl">Margen Bruto Objetivo</div>
      <div class="val">{eur(t['marg_eur'])}</div>
      <div class="sub"><strong>{pct(t['marg_pct'])} s/venta</strong> (Propio 32,1% · Subc 27,8%)</div>
    </div>
  </div>

  <div class="callout">
    <strong>Dictamen Ejecutivo de Viabilidad (Estrategia de Compensación):</strong> El paquete combinado es <strong>altamente atractivo y viable</strong> en modalidad lote conjunto. Aunque el PEM presenta <strong>trampas severas por errores de descompuesto de Madrid</strong> (Vallado corten 6 mm +211%, Portis EI-120 +158%, Cancelas +102%, Intumescente +83%, Puertas cortafuegos +29%), estas quedan <strong>íntegramente compensadas</strong> por la holgura positiva de Mamparas Stylewall (<strong>-85.505 € vs PEM</strong>), Barandillas vidrio 10.06 (<strong>-14.836 €</strong>), Barras antipánico (<strong>-7.913 €</strong>) y Estructura tubular 05.01 (<strong>-4.913 €</strong>). El resultado permite ofertar un <strong>-0,4% por debajo del PEM manteniendo un 29,5% de margen bruto (+166.119 €)</strong>. <u>Regla de oro:</u> si la constructora trocea los bloques, <strong>jamás ofertar Bloque F (Vallado/Cancelas) ni Bloque C (Celdas/Portis) a precios PEM</strong>.
  </div>

  <h2>1. Resumen Económico por Paquete, Bloque y Naturaleza (Propio vs Subcontrata)</h2>
  <table>
    <thead>
      <tr>
        <th>Paquete</th>
        <th>Bloque Funcional</th>
        <th class="c">Part.</th>
        <th class="r">PEM Proyecto</th>
        <th class="r">Coste Menorca</th>
        <th class="r">Oferta HAM</th>
        <th class="r">Margen €</th>
        <th class="r">Margen %</th>
        <th class="r">vs PEM</th>
      </tr>
    </thead>
    <tbody>
      {blk_rows}
      <tr class="tot-row">
        <td colspan="2">TOTAL PAQUETE 1 (Carpintería Metálica y Cerrajería)</td>
        <td class="c">{p1['count']}</td>
        <td class="r">{eur(p1['pem'])}</td>
        <td class="r">{eur(p1['cost'])}</td>
        <td class="r">{eur(p1['sell'])}</td>
        <td class="r">{eur(p1['marg_eur'])}</td>
        <td class="r">{pct(p1['marg_pct'])}</td>
        <td class="r pos">{pct(p1['dev_pct'], signed=True)}</td>
      </tr>
      <tr class="tot-row">
        <td colspan="2">TOTAL PAQUETE 2 (Estructura Metálica + Intumescente)</td>
        <td class="c">{p2['count']}</td>
        <td class="r">{eur(p2['pem'])}</td>
        <td class="r">{eur(p2['cost'])}</td>
        <td class="r">{eur(p2['sell'])}</td>
        <td class="r">{eur(p2['marg_eur'])}</td>
        <td class="r">{pct(p2['marg_pct'])}</td>
        <td class="r pos">{pct(p2['dev_pct'], signed=True)}</td>
      </tr>
      <tr class="tot-row">
        <td colspan="2">GRAN TOTAL COMBINADO (BASE IMPONIBLE SIN IVA)</td>
        <td class="c">{t['count']}</td>
        <td class="r">{eur(t['pem'])}</td>
        <td class="r">{eur(t['cost'])}</td>
        <td class="r">{eur(t['sell'])}</td>
        <td class="r">{eur(t['marg_eur'])}</td>
        <td class="r">{pct(t['marg_pct'])}</td>
        <td class="r pos">{pct(t['dev_pct'], signed=True)}</td>
      </tr>
    </tbody>
  </table>

  <div class="chart-box">
    {build_svg_chart()}
  </div>

  <div class="two-col">
    <div class="box">
      <h4>Fabricación Propia HAM vs Subcontratas</h4>
      <table>
        <thead><tr><th>Origen</th><th class="c">Part.</th><th class="r">Coste</th><th class="r">Oferta HAM</th><th class="r">Margen</th></tr></thead>
        <tbody>
          <tr><td><strong>Propio Taller Sant Lluís</strong></td><td class="c">{op['count']}</td><td class="r">{eur(op['cost'])}</td><td class="r"><strong>{eur(op['sell'])}</strong></td><td class="r pos">{pct((op['sell']-op['cost'])/op['sell']*100)}</td></tr>
          <tr><td><strong>Subcontratas / Compras</strong></td><td class="c">{osub['count']}</td><td class="r">{eur(osub['cost'])}</td><td class="r"><strong>{eur(osub['sell'])}</strong></td><td class="r">{pct((osub['sell']-osub['cost'])/osub['sell']*100)}</td></tr>
        </tbody>
      </table>
      <p class="small"><strong>Coherencia P-2026-0066:</strong> Las 15 partidas de fabricación propia ({eur(op['sell'])}) + Tramex 07.02.09 (2.681,60 €) + Albardillas 08.03.03 (4.054,05 €) cuadran <strong>al céntimo</strong> con los <strong>229.244,43 €</strong> ofertados previamente a Grupo Ortiz.</p>
    </div>
    <div class="box">
      <h4>Logística Insular Menorca y Criterios XS1 / C5-M</h4>
      <ul>
        <li><strong>Flete marítimo Barcelona → Menorca:</strong> 0,20 €/kg o volumétrico (m³×250). Impacto directo calculado en <strong>{eur(cc['log'])}</strong> (~5,4% del coste directo) entre fletes marítimos y portes Sant Lluís ↔ Ciutadella (45 km).</li>
        <li><strong>Ambiente marino XS1 (Memoria p. 106):</strong> Exige Qualicoat Seaside en Technal, tornillería A4 en exterior, sustitución obligatoria del minio de plomo (REACH) por epoxi-zinc 2C + poliuretano C4/C5-M (<strong>nunca horno en taller HAM</strong>).</li>
        <li><strong>Sellado antihumedad intumescente:</strong> Imprescindible esmalte PU protector sobre pintura intumescente al agua (13.08) para evitar degradación por humedad salina.</li>
      </ul>
    </div>
  </div>

  <h2>2. Escenarios Comerciales para Decisión de Dirección</h2>
  <table>
    <thead>
      <tr>
        <th>Escenario</th>
        <th class="r">Coste Base</th>
        <th class="r">Oferta Sin IVA</th>
        <th class="r">Total Con IVA</th>
        <th class="r">Margen €</th>
        <th class="r">Margen %</th>
        <th class="r">vs PEM</th>
        <th>Criterio de Aplicación</th>
      </tr>
    </thead>
    <tbody>
      {sc_rows}
    </tbody>
  </table>

  <div class="page-break"></div>
  <h2>3. Escandallo Técnico-Económico Completo (32 Partidas)</h2>
  <p class="small">Tarifas internas HAM Menorca: Oficial montaje 45 €/h · Ayudante montaje 35 €/h · Oficial taller 35-40 €/h · Ingeniería 55 €/h · Flete marítimo BCN→Menorca 0,20 €/kg. En cada celda económica figura arriba el <strong>precio unitario</strong> y debajo el <strong>importe total</strong>.</p>
  <table>
    <thead>
      <tr>
        <th class="c" style="width:6%;">Cód.</th>
        <th style="width:34%;">Partida y Observación Forense</th>
        <th class="c" style="width:8%;">Origen</th>
        <th class="r" style="width:7%;">Med.</th>
        <th class="r" style="width:9%;">PEM U./Imp.</th>
        <th class="r" style="width:9%;">Coste U./Imp.</th>
        <th class="r" style="width:9%;">Venta U./Imp.</th>
        <th class="r" style="width:7%;">Margen €</th>
        <th class="r" style="width:4%;">%</th>
        <th class="r" style="width:4%;">vsPEM</th>
        <th class="c" style="width:5%;">Riesgo</th>
      </tr>
    </thead>
    <tbody>
      {esc_rows}
      <tr class="tot-row">
        <td colspan="4">TOTAL GENERAL (32 PARTIDAS · SIN IVA)</td>
        <td class="r">{eur(t['pem'])}</td>
        <td class="r">{eur(t['cost'])}</td>
        <td class="r">{eur(t['sell'])}</td>
        <td class="r">{eur(t['marg_eur'])}</td>
        <td class="r">{pct(t['marg_pct'])}</td>
        <td class="r pos">{pct(t['dev_pct'], signed=True)}</td>
        <td class="c">—</td>
      </tr>
    </tbody>
  </table>

  <div class="page-break"></div>
  <h2>4. Auditoría Forense del Proyecto (12 Hallazgos Críticos Documentados)</h2>
  <p class="small">Cruce exhaustivo entre <em>CARPINTERIA METALICA.xlsx</em>, <em>ESTRUCTURA METALICA.xlsx</em>, <em>E.4 Descompuestos</em>, <em>E.5 Mediciones</em>, <em>Planos A-MC01..A-MC04 / EE01-PQQ</em>, <em>Memoria</em>, <em>PPT</em> y <em>Anejo II BIM</em>.</p>
  {hall_cards}

  <div class="page-break"></div>
  <h2>5. Plan de Compras / RFQ Vinculantes Obligatorios Antes de Cierre</h2>
  <div class="callout red">
    <strong>Regla de Protección de Margen:</strong> El <strong>61,9% del coste directo total ({eur(osub['cost'])})</strong> corresponde a suministros y subcontratas externas especializadas. Ningún precio del bloque de subcontratas debe firmarse en contrato sin cerrar previamente las <strong>6 RFQ vinculantes</strong> detalladas abajo (borradores listos en <code>solicitudes-rfq-proveedores.md</code>).
  </div>
  <table>
    <thead>
      <tr>
        <th class="c">RFQ</th>
        <th class="c">Urgencia</th>
        <th>Familia / Partidas</th>
        <th>Proveedores Objetivo</th>
        <th class="r">Coste Base Est.</th>
        <th>Especificación Crítica a Validar</th>
      </tr>
    </thead>
    <tbody>
      {rfq_rows}
    </tbody>
  </table>

  <h2>6. Pliego de 10 Aclaraciones Previas (RFI) a Constructora / Dirección Facultativa</h2>
  <div class="box">
    <ol class="small">
      {rfi_lis}
    </ol>
  </div>

  <h2>7. Oportunidades de Ampliación de Alcance (Upsell Metálico Fuera de los Excel)</h2>
  <p class="small">Durante el cruce con los planos <code>A-MC04</code> y <code>E.5 Mediciones</code> se han identificado 5 partidas metálicas adicionales ejecutables directamente desde el taller de HAM en Sant Lluís con alto margen:</p>
  <table>
    <thead>
      <tr>
        <th class="c">Código / Plano</th>
        <th>Concepto Metálico Adicional</th>
        <th class="c">Medición</th>
        <th class="r">PEM Proyecto</th>
        <th class="r">Venta Est. HAM</th>
        <th>Nota Comercial</th>
      </tr>
    </thead>
    <tbody>
      {up_rows}
      <tr class="tot-row">
        <td colspan="3">POTENCIAL DE AMPLIACIÓN ADICIONAL (SIN IVA)</td>
        <td class="r">{eur(tot_up_pem)}</td>
        <td class="r">{eur(tot_up_ham)}</td>
        <td class="small">Proponer como anexo opcional a la constructora adjudicataria.</td>
      </tr>
    </tbody>
  </table>

  <footer>
    <span>HAM Estructuras Metálicas · Dixis Recursos y Soluciones S.L. · Documento Interno Confidencial</span>
    <span>Expediente {DATA['codigo']} · NEJ Ciutadella de Menorca ({DATA['proyecto']['expediente']})</span>
  </footer>
</div>
</body>
</html>"""

    out_html = os.path.join(BASE_DIR, "estudio-licitacion-interno.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html)
    print("HTML interno generado:", out_html)
    return out_html


# =========================================================================
# 3. PRESUPUESTO COMERCIAL PARA CLIENTE / CONSTRUCTORA (SIN DATOS INTERNOS)
# =========================================================================
def create_html_cliente():
    t = AGG["totals"]
    p1 = AGG["pkg_stats"]["CARP"]
    p2 = AGG["pkg_stats"]["ESTR"]

    # Tabla comercial por paquete y bloque (OCULTA costes, márgenes, horas y factores)
    rows_html = ""
    for pkg in DATA["paquetes"]:
        ps = AGG["pkg_stats"][pkg["id"]]
        rows_html += f"""
        <tr class="pkg-row">
          <td colspan="6">{pkg['codigo']} · {pkg['titulo'].upper()}</td>
        </tr>"""
        for blk in pkg["bloques"]:
            b_items = [x for x in AGG["items"] if x["pkg_id"] == pkg["id"] and x["blk_id"] == blk["id"]]
            b_tot = sum(x["sell_imp"] for x in b_items)
            rows_html += f"""
            <tr class="blk-row">
              <td colspan="6">{blk['titulo']}</td>
            </tr>"""
            for it in b_items:
                rows_html += f"""
                <tr>
                  <td class="c"><strong>{it['codigo']}</strong></td>
                  <td>
                    <div class="desc-main">{it['descripcion_comercial']}</div>
                    <div class="desc-zone">Ámbito: {it['ambito']}</div>
                  </td>
                  <td class="c">{it['ud']}</td>
                  <td class="r">{num(it['cantidad'])}</td>
                  <td class="r">{eur(it['venta_unitario'])}</td>
                  <td class="r"><strong>{eur(it['sell_imp'])}</strong></td>
                </tr>"""
            rows_html += f"""
            <tr class="sub-row">
              <td colspan="5" class="r">Subtotal {blk['titulo'].split('·')[0].strip()}</td>
              <td class="r">{eur(b_tot)}</td>
            </tr>"""
        rows_html += f"""
        <tr class="pkg-tot">
          <td colspan="5" class="r">TOTAL {pkg['codigo']} (Base Imponible sin IVA)</td>
          <td class="r">{eur(ps['sell'])}</td>
        </tr>"""

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Oferta Económica {DATA['codigo']} · Juzgados de Ciutadella · HAM Menorca</title>
<style>
  @page {{ size: A4; margin: 12mm 11mm 14mm 11mm; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: "Segoe UI", Arial, sans-serif; color: #0f172a; background: #e2e8f0; font-size: 9pt; line-height: 1.4; }}
  .sheet {{ max-width: 210mm; margin: 14px auto; background: #fff; padding: 14mm 12mm; box-shadow: 0 12px 32px rgba(15,23,42,.15); }}
  @media print {{
    body {{ background: #fff; }}
    .sheet {{ max-width: none; margin: 0; padding: 0; box-shadow: none; }}
    .page-break {{ page-break-before: always; break-before: page; }}
  }}
  .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-top: 6px solid #0f172a; border-bottom: 2px solid #b45309; padding: 12px 0; margin-bottom: 14px; }}
  .logo-wrap {{ display: flex; align-items: center; gap: 12px; }}
  .logo-wrap img {{ height: 42px; filter: brightness(0) saturate(100%); }}
  .company h1 {{ margin: 0; font-size: 13pt; color: #0f172a; }}
  .company p {{ margin: 2px 0 0; font-size: 7.9pt; color: #475569; }}
  .offer-id {{ text-align: right; }}
  .offer-id .tag {{ display: inline-block; background: #0f172a; color: #fff; padding: 3px 9px; font-size: 7.5pt; font-weight: 700; border-radius: 3px; letter-spacing: .5px; }}
  .offer-id .num {{ font-size: 12pt; font-weight: 800; color: #b45309; margin-top: 4px; }}
  .offer-id .dt {{ font-size: 8pt; color: #475569; }}

  .info-box {{ display: grid; grid-template-columns: 1.2fr 1fr; gap: 10px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 5px; padding: 10px 12px; margin-bottom: 14px; font-size: 8.3pt; }}
  .info-box h3 {{ margin: 0 0 5px; font-size: 8.5pt; text-transform: uppercase; color: #b45309; letter-spacing: .4px; }}
  .info-box p {{ margin: 2px 0; }}

  .summary-strip {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 9px; margin-bottom: 14px; }}
  .s-card {{ border: 1px solid #cbd5e1; border-top: 3.5px solid #0f172a; border-radius: 5px; padding: 9px 11px; background: #fff; }}
  .s-card.accent {{ border-top-color: #b45309; background: #fffbeb; }}
  .s-card .k {{ font-size: 7.2pt; font-weight: 700; text-transform: uppercase; color: #64748b; }}
  .s-card .v {{ font-size: 12.5pt; font-weight: 800; color: #0f172a; margin-top: 3px; }}
  .s-card .s {{ font-size: 7.5pt; color: #475569; margin-top: 2px; }}

  h2 {{ font-size: 10.5pt; color: #0f172a; border-left: 4px solid #b45309; padding: 3px 0 3px 8px; margin: 14px 0 8px; background: #f8fafc; page-break-after: avoid; }}
  table {{ width: 100%; border-collapse: collapse; margin: 6px 0 12px; font-size: 7.9pt; }}
  thead {{ display: table-header-group; }}
  tr {{ break-inside: avoid; page-break-inside: avoid; }}
  th {{ background: #0f172a; color: #fff; padding: 6px 6px; text-align: left; font-size: 7.5pt; border: 1px solid #0f172a; }}
  td {{ padding: 5.5px 6px; border: 1px solid #cbd5e1; vertical-align: top; }}
  .r {{ text-align: right; white-space: nowrap; }}
  .c {{ text-align: center; }}
  .desc-main {{ color: #0f172a; line-height: 1.35; }}
  .desc-zone {{ font-size: 7.2pt; color: #64748b; margin-top: 2px; font-style: italic; }}
  .pkg-row td {{ background: #1e3a8a; color: #fff; font-weight: 700; font-size: 8.4pt; padding: 6px 7px; }}
  .blk-row td {{ background: #e2e8f0; color: #0f172a; font-weight: 700; font-size: 8pt; padding: 5px 7px; }}
  .sub-row td {{ background: #f8fafc; font-weight: 700; color: #334155; }}
  .pkg-tot td {{ background: #fef3c7; font-weight: 800; color: #0f172a; border-top: 1.5px solid #0f172a; }}

  .totals-box {{ width: 54%; margin-left: auto; margin-top: 10px; border: 1.5px solid #0f172a; border-radius: 5px; overflow: hidden; break-inside: avoid; }}
  .totals-box table {{ margin: 0; font-size: 8.8pt; }}
  .totals-box td {{ padding: 6px 10px; border: none; border-bottom: 1px solid #cbd5e1; }}
  .totals-box tr:last-child td {{ background: #0f172a; color: #fff; font-size: 10pt; font-weight: 800; border-bottom: none; }}

  .note-menorca {{ background: #eff6ff; border: 1px solid #bfdbfe; border-left: 4px solid #1e3a8a; padding: 8px 10px; border-radius: 4px; margin: 12px 0; font-size: 8.2pt; break-inside: avoid; }}
  .cond-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-top: 10px; break-inside: avoid; }}
  .cond-box {{ border: 1px solid #cbd5e1; border-radius: 5px; padding: 9px 11px; background: #f8fafc; font-size: 8pt; }}
  .cond-box h4 {{ margin: 0 0 5px; font-size: 8.6pt; color: #0f172a; border-bottom: 1px solid #cbd5e1; padding-bottom: 3px; }}
  ul {{ margin: 4px 0 0; padding-left: 16px; }}
  li {{ margin-bottom: 3px; }}

  .sign-box {{ margin-top: 16px; display: grid; grid-template-columns: 1fr 1fr; gap: 20px; break-inside: avoid; font-size: 8pt; }}
  .sign-col {{ border-top: 1px solid #94a3b8; padding-top: 6px; min-height: 46px; }}
  footer {{ margin-top: 14px; border-top: 1px solid #cbd5e1; padding-top: 6px; font-size: 7.4pt; color: #64748b; display: flex; justify-content: space-between; }}
</style>
</head>
<body>
<div class="sheet">

  <div class="header">
    <div class="logo-wrap">
      <img src="logo-ham.svg" alt="HAM Menorca">
      <div class="company">
        <h1>{DATA['emisor']['marca_comercial']}</h1>
        <p><strong>{DATA['emisor']['empresa']}</strong> · CIF: {DATA['emisor']['cif']}</p>
        <p>{DATA['emisor']['domicilio']}, {DATA['emisor']['codigo_postal']} {DATA['emisor']['poblacion']} · {DATA['emisor']['provincia']}</p>
        <p>Tel: {DATA['emisor']['telefono']} · WhatsApp: {DATA['emisor']['whatsapp']} · {DATA['emisor']['email']} · {DATA['emisor']['web']}</p>
      </div>
    </div>
    <div class="offer-id">
      <div class="tag">OFERTA TÉCNICO-ECONÓMICA</div>
      <div class="num">{DATA['codigo']}</div>
      <div class="dt">Fecha: {DATA['fecha']}<br>Validez: {DATA['validez_dias']} días</div>
    </div>
  </div>

  <div class="info-box">
    <div>
      <h3>Datos del Proyecto y Licitación</h3>
      <p><strong>Obra:</strong> {DATA['proyecto']['titulo']}</p>
      <p><strong>Expediente:</strong> {DATA['proyecto']['expediente']}</p>
      <p><strong>Emplazamiento:</strong> {DATA['proyecto']['emplazamiento']}</p>
      <p><strong>Promotor:</strong> {DATA['proyecto']['promotor']}</p>
    </div>
    <div>
      <h3>Alcance del Suministro y Montaje</h3>
      <p><strong>Paquetes:</strong> Paquete 1 (Carpintería Metálica y Cerrajería · 29 partidas) + Paquete 2 (Estructura Metálica e Intumescente · 3 partidas)</p>
      <p><strong>Modalidad:</strong> Suministro, transporte a Menorca, fabricación y montaje completo en obra</p>
      <p><strong>Normativa:</strong> CTE, Código Estructural, UNE-EN 1090-2, UNE-EN 1634-1, Reglamento (UE) 305/2011</p>
    </div>
  </div>

  <div class="summary-strip">
    <div class="s-card">
      <div class="k">Paquete 1 · Carpintería y Cerrajería</div>
      <div class="v">{eur(p1['sell'])}</div>
      <div class="s">29 partidas (Bloques A a F) · Sin IVA</div>
    </div>
    <div class="s-card">
      <div class="k">Paquete 2 · Estructura e Intumescente</div>
      <div class="v">{eur(p2['sell'])}</div>
      <div class="s">5.791,54 kg acero + 70,19 m² REI-90 · Sin IVA</div>
    </div>
    <div class="s-card accent">
      <div class="k">Total Oferta Conjunta (Base Imponible)</div>
      <div class="v">{eur(t['sell'])}</div>
      <div class="s">IVA 21%: {eur(t['iva'])} · <strong>Total: {eur(t['con_iva'])}</strong></div>
    </div>
  </div>

  <h2>Desglose de Partidas Ofertadas (Suministro, Transporte a Menorca y Montaje en Obra)</h2>
  <table>
    <thead>
      <tr>
        <th class="c" style="width:9%;">Código</th>
        <th style="width:52%;">Descripción de Unidad de Obra</th>
        <th class="c" style="width:7%;">Ud</th>
        <th class="r" style="width:9%;">Medición</th>
        <th class="r" style="width:11%;">Precio Unit.</th>
        <th class="r" style="width:12%;">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>

  <div class="totals-box">
    <table>
      <tr><td>Paquete 1 · Carpintería Metálica y Cerrajería (29 partidas)</td><td class="r"><strong>{eur(p1['sell'])}</strong></td></tr>
      <tr><td>Paquete 2 · Estructura Metálica y Protección Intumescente (3 partidas)</td><td class="r"><strong>{eur(p2['sell'])}</strong></td></tr>
      <tr><td><strong>BASE IMPONIBLE TOTAL (SIN IVA)</strong></td><td class="r"><strong>{eur(t['sell'])}</strong></td></tr>
      <tr><td>I.V.A. (21,00%)</td><td class="r">{eur(t['iva'])}</td></tr>
      <tr><td>TOTAL PRESUPUESTO CON IVA</td><td class="r">{eur(t['con_iva'])}</td></tr>
    </table>
  </div>

  <div class="note-menorca">
    <strong>Adecuación al Ambiente Marino de Menorca (Exposición XS1 / C4–C5-M):</strong> Por tratarse de una instalación en Ciutadella de Menorca, se han previsto soluciones técnicas aptas para ambiente marino y alta corrosión, sustituyendo imprimaciones obsoletas (minio de plomo) por sistemas epoxi-zinc y acabados de poliuretano bicomponente en fabricación propia HAM, así como calidad marina Qualicoat Seaside y tornillería inoxidable en elementos exteriores, evitando acabados que puedan oxidarse prematuramente.
  </div>

  <div class="cond-grid">
    <div class="cond-box">
      <h4>Alcance Incluido</h4>
      <ul>
        <li>Fabricación en taller propio en Sant Lluís (Menorca) de estructura metálica, cerrajería, barandillas, puertas de celdas, vallado y cancelas.</li>
        <li>Suministro de elementos industriales homologados (carpintería Technal, mamparas acústicas, puertas cortafuegos EI2, tabique móvil EI-120, puerta seccional, herrajes EN y pintura intumescente).</li>
        <li>Transporte marítimo a Menorca y portes locales hasta la obra en Ciutadella.</li>
        <li>Montaje completo en obra, nivelación, aplomado, regulación y pruebas de funcionamiento.</li>
        <li>Dossier de calidad: certificados de acero, soldadores UNE-EN 1090, Marcados CE, Declaraciones de Prestaciones (DdP) y planos de taller CAD/PDF para integración As-Built.</li>
      </ul>
    </div>
    <div class="cond-box">
      <h4>Exclusiones y Aclaraciones Técnicas</h4>
      <ul>
        <li>Obra civil, excavaciones, cimentaciones/zapatas de vallado, ayudas de albañilería, apertura de rozas y recibidos (salvo en partidas donde se especifica expresamente).</li>
        <li>Acometidas eléctricas, tendido de cableado, cuadros generales, programación de central PCI e integración software con control de accesos.</li>
        <li>Acristalamiento del lucernario VE.7 (medido en subcapítulo C09.04 del proyecto).</li>
        <li>Modelado nativo BIM Revit (HAM entrega planos de taller CAD/PDF y fichas técnicas para el equipo BIM de la constructora).</li>
        <li>Partidas condicionadas a validación técnica previa con DF: unidad m² en 09.02.01, relación definitiva de chapados madera homologados EI2, medida 800×2030 en 09.02.11, ejecución corredera en 26.04.05 (CL.3), vidrio laminar de seguridad (no blindado BR) en 10.06 y medición/masividad definitiva en 13.08 (base provisional 70,19 m²).</li>
      </ul>
    </div>
  </div>

  <div class="cond-box" style="margin-top:10px;">
    <h4>Condiciones Comerciales</h4>
    <ul>
      <li><strong>Validez de la oferta:</strong> {DATA['validez_dias']} días naturales desde la fecha de emisión. Al tratarse de una obra con plazo de 30 meses y Fórmula de Revisión 821, los precios de acero, aluminio y suministros industriales quedarán sujetos a actualización conforme a tarifa vigente a fecha de pedido en firme o traslado proporcional de la fórmula de revisión de precios.</li>
      <li><strong>Forma de pago:</strong> {DATA['forma_pago']}.</li>
      <li><strong>Oferta global conjunta:</strong> Los precios unitarios ofertados corresponden a la adjudicación conjunta de los Paquetes 1 y 2. En caso de contratación parcial por bloques aislados, los precios deberán revisarse.</li>
      <li><strong>Suministros industriales singulares:</strong> Los importes de mamparas acústicas (09.03.03), carpintería Technal (09.02.01), puertas cortafuegos homologadas (Bloque B), tabique móvil EI-120 (09.02.09) y pintura intumescente (13.08) quedan sujetos a confirmación definitiva de fabricante tras aclaración técnica con Dirección Facultativa.</li>
    </ul>
  </div>

  <div class="sign-box">
    <div class="sign-col">
      <strong>Por {DATA['emisor']['empresa']} ({DATA['emisor']['marca_comercial']})</strong><br>
      {DATA['emisor']['representante_legal']} · {DATA['emisor']['cargo']}<br>
      Sant Lluís, Menorca · {DATA['fecha']}
    </div>
    <div class="sign-col">
      <strong>Conforme Cliente / Constructora</strong><br>
      Nombre, cargo, firma y sello<br>
      Fecha de aceptación: ____ / ____ / 2026
    </div>
  </div>

  <footer>
    <span>{DATA['emisor']['marca_comercial']} · {DATA['emisor']['web']} · {DATA['emisor']['email']} · {DATA['emisor']['telefono']}</span>
    <span>Oferta {DATA['codigo']} · NEJ Ciutadella de Menorca</span>
  </footer>
</div>
</body>
</html>"""

    out_html = os.path.join(BASE_DIR, "presupuesto-cliente.html")
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(html)
    print("HTML cliente generado:", out_html)
    return out_html


# =========================================================================
# 4. BORRADORES DE RFQ A PROVEEDORES (6 FAMILIAS CRÍTICAS)
# =========================================================================
def create_rfq_md():
    em = DATA["emisor"]
    content = f"""# Solicitudes de Presupuesto a Proveedores (RFQ) · {DATA['codigo']}
**Obra:** {DATA['proyecto']['titulo']} ({DATA['proyecto']['expediente']}) · Ciutadella de Menorca  
**Solicitante:** {em['marca_comercial']} ({em['empresa']} · CIF {em['cif']}) · Sant Lluís, Menorca  
**Contacto:** {em['representante_legal']} · {em['telefono']} / {em['whatsapp']} · {em['email_tecnico']}

> **Nota común a todas las solicitudes:** Pedir siempre **precio unitario, precio total, IVA desglosado, transporte marítimo hasta Sant Lluís / Ciutadella (Menorca), disponibilidad/plazo de fabricación, documentación CE/DdP/ensayos y validez de oferta**.

---

## RFQ-01 · Mamparas Divisorias Acústicas 100 mm (Partida 09.03.03 · 496,40 m²)
**Proveedores objetivo:** Stylewall (sistema Stylesmart), Dynamobel, Ofita, Spazio.  
**Asunto:** Solicitud de oferta · 496,40 m² mampara divisoria oficina 100 mm · Juzgados Ciutadella (Menorca)

Buenos días,

Estamos estudiando la licitación del **Nuevo Edificio de Juzgados de Ciutadella de Menorca** ({DATA['proyecto']['expediente']}) y solicitamos oferta técnico-económica vinculante para el suministro (y opcionalmente montaje en Menorca) de la siguiente partida:

- **Código 09.03.03 · Mampara divisoria acústica 100 mm:** **496,40 m²** totales:
  - **MA.01:** 18 unidades × 7,30 m × 3,00 m = 394,20 m² (Planta Baja y Planta Primera).
  - **MA.02:** 5 unidades × 7,30 m × 2,80 m = 102,20 m² (Planta Baja en zona de suelo técnico elevado).
- **Especificación:** Sistema **STYLESMART de STYLEWALL o equivalente**, espesor 100 mm, perfilería de aluminio lacado, paneles ciegos de 900 mm de ancho y 19 mm de espesor acabado melamina color blanco, aislamiento acústico interior. Marcado CE y DdP según Reglamento (UE) 305/2011.

Les rogamos nos indiquen en su oferta:
1. Precio unitario (€/m²) e importe total sin IVA (desglosando suministro por un lado y opción de montaje en Ciutadella por otro).
2. Coste de transporte marítimo hasta Ciutadella de Menorca (o puerto de Maó/Ciutadella) y peso/volumen aproximado.
3. Índice de aislamiento acústico certificado (Rw dB) y fichas técnicas / DdP para aprobación de Dirección Facultativa.
4. Plazo de fabricación y validez de la oferta.

Un saludo,  
**{em['representante_legal']}** · {em['marca_comercial']} · {em['telefono']}

---

## RFQ-02 · Lote de 67 Puertas Metálicas Cortafuegos Homologadas (Bloque B)
**Proveedores objetivo:** Andreu Barberá (mod. Turia), Roper, Asturmadi, Padilla.  
**Asunto:** Solicitud de oferta · 67 puertas cortafuegos EI2-30/45/60-C5 (varias con chapado madera homologado) · Menorca

Buenos días,

Solicitamos oferta vinculante para el suministro puesto en Menorca (Ciutadella / Sant Lluís) del siguiente lote de puertas cortafuegos homologadas según **UNE-EN 1634-1, UNE-EN 13501-2 y CTE DB-SI** con Marcado CE y DdP:

| Código | Cant. | Tipo / Hueco libre | Clasificación | Requisito crítico |
|---|---:|---|---|---|
| 09.02.02 (PI.3) | 47 ud | 1 hoja 800×2100 mm | EI2-30-C5 | **Chapado madera 1 cara incluido en certificado EI2** + pintura epoxi |
| 09.02.03 (PI.9) | 6 ud | 1 hoja 800×2100 mm | EI2-30-C5 | Acabado epoxi al horno estándar |
| 09.02.04 (PI.4) | 2 ud | 1 hoja 800×2100 mm | EI2-45-C5 | **Chapado madera 1 cara incluido en certificado EI2** |
| 09.02.05 (PI.5/10) | 8 ud | 1 hoja 800×2100 mm | EI2-60-C5 | Cotizar opción estándar RAL 9002/9010 y suplemento madera 1 cara en 4 ud (PI.5) |
| 09.02.10 (PE.7) | 1 ud | 1 hoja 800×2100 mm | EI2-60-C5 | **Doble sentido apertura mod. Turia** marco C7DS · exterior Menorca |
| 09.02.11 (PE.8) | 2 ud | 1 hoja 800×2030 mm | EI2-60-C5 | **Doble sentido apertura mod. Turia** marco C7DS · exterior CT (indicar precio aparte si fuera 1500×2800 mm) |
| 09.02.18 (PI.13) | 1 ud | 2 hojas 2000×2100 mm | EI2-30-C5 | Cotizar estándar + suplemento chapado madera 1 cara homologado |

Rogamos incluir: precio unitario y total sin IVA, confirmación expresa de certificado EI2 con revestimiento de madera, transporte a Menorca, plazo de entrega y validez.

Un saludo,  
**{em['representante_legal']}** · {em['marca_comercial']}

---

## RFQ-03 · Carpintería Fija Aluminio RPT TECHNAL UNICITY (Partida 09.02.01 · 91,50 m²)
**Proveedores objetivo:** Talleres homologados Technal (Menorca / Mallorca / Barcelona).  
**Asunto:** Solicitud de oferta · 91,50 m² carpintería fija TECHNAL UNICITY Hydro CIRCAL 75R Seaside · Ciutadella

Buenos días,

Solicitamos oferta para la fabricación y suministro en Ciutadella de Menorca de **91,50 m²** de carpintería fija para 3 conjuntos de lucernario en cubierta (`VE.7`, 7 paños fijos por lucernario):

- **Sistema:** TECHNAL UNICITY o equivalente, aleación EN AW-6060 T66, **aluminio Hydro CIRCAL 75R** (≥75% posconsumo con EPD específico trazable), marco 65 mm, RPT poliamida 6.6 25% FV (NF252), capacidad acristalamiento hasta 42 mm (vidrio previsto 6/16/6 = 28 mm, **sin incluir el vidrio** que va en capítulo aparte).
- **Tratamiento:** Lacado RAL con pretratamiento marino **QUALICOAT Seaside** 60–120 micras. Clasificaciones: Aire Clase 4, Agua E1500, Viento C5. Marcado CE y DdP.

Indicar precio €/m², total sin IVA, transporte a Menorca, disponibilidad, documentación EPD/CE y validez de oferta.

---

## RFQ-04 · Tabique Móvil Cortafuegos PORTIS EI-120 (09.02.09) y Puerta Seccional (09.02.12)
**Proveedores objetivo:** Portis, Roper, Angel Mir, Hörmann.  
**Asunto:** Solicitud de oferta urgente · Puerta corredera EI-120 6,55×3,15 m con SAI + Seccional 3,00×2,90 m · Menorca

Buenos días,

Solicitamos oferta vinculante con transporte a Menorca y opción de montaje/puesta en marcha certificada para:

1. **Partida 09.02.09 (PC.6) · 1 ud:** Puerta corredera cortafuegos homologada **EI-120** (UNE-EN 1634-1) tipo **PORTIS** de 1 hoja de **6,39 × 3,15 m** (indicar también para **6,55 × 3,15 m** según plano A-MC01), paneles lana de roca 145 kg/m³, guía superior galvanizada, contrapeso, electroimán 24 VCC, fusible térmico 68 °C, motorización automática, cuadro de control, fotocélula, pulsadores y **SAI** de garantía de cierre.
2. **Partida 09.02.12 (PE.9) · 1 ud:** Puerta seccional automática paso vehículos policiales de **3,00 × 2,90 m**, motorización industrial preparada para integración con control de accesos, fotocélula, cuadro y seguridades UNE-EN 13241. Cotizar versión panel acero 26 mm y opción panel aluminio con cerco aluminio reforzado según plano A-MC01.

---

## RFQ-05 · Lote Completo de Herrajes de Evacuación y Retención (Bloque D · 157 uds)
**Proveedores objetivo:** Tesa Assa Abloy, CISA, Dormakaba, JNF (distribuidor Baleares).  
**Asunto:** Solicitud de oferta por lote · Herrajes antipánico inox, cierrapuertas EN 1154 y retenedores EN 1155 · Menorca

Solicitamos oferta por lote completo puesto en Sant Lluís (Menorca), con certificados CE y DdP:
- **13 ud** Barra antipánico 1 hoja en **acero inoxidable** UNE-EN 1125 (`09.02.13`).
- **6 ud** Conjunto barra antipánico 2 hojas en **acero inoxidable** UNE-EN 1125 aptas para puerta madera/mixta (`09.02.14`).
- **66 ud** Muelle cierrapuertas hidráulico cortafuegos fuerza EN 3/4 hasta 1100 mm UNE-EN 1154 (`09.02.15`).
- **6 ud** Selector de orden de cierre 2 hojas sobre cerco UNE-EN 1158 (`09.02.16`).
- **66 ud** Retenedor electromagnético 400 N 24 VCC con pulsador de desbloqueo y contraplaca UNE-EN 1155 (`09.02.17`).

---

## RFQ-06 · Protección Pasiva Intumescente REI-90 (13.08) y Vidrio Barandillas (10.06)
**Proveedores objetivo:** Aplicadores pasiva homologados Baleares (Promat / Jotun / Hempel) + Cristalería Menorca/Mallorca.

1. **Pintura intumescente certificada (13.08):** Solicitar estudio de masividad (A/V) y oferta €/m² para **70,19 m²** (base proyecto) y escala para **103–134 m²** reales sobre perfiles tubulares **SHS 100×5** (211 ml), **RHS 150×100×6** (37 ml) y laminados **IPE 140/160/180/200**. Cotizar para **R-60** y **REI-90** según UNE-EN 13381-8, incluyendo imprimación epoxi compatible, **capa de sellado PU antihumedad Menorca** y certificado oficial de espesores/aplicación.
2. **Vidrio barandillas (10.06 · 73,27 ml × h=1,10 m ≈ 80,6 m²):** Solicitar precio puesto en Ciutadella para vidrio laminar de seguridad templado **10+10.4 (PVB)** y opción **10+10+2,5** cantos pulidos industriales con certificación UNE-EN 14449 + sistema de perfil/petaca continua de aluminio para anclaje a forjado (1,6 kN/m CTE DB-SE-AE).
"""
    out_md = os.path.join(BASE_DIR, "solicitudes-rfq-proveedores.md")
    with open(out_md, "w", encoding="utf-8") as f:
        f.write(content)
    print("RFQs generadas:", out_md)
    return out_md


# =========================================================================
# 5. README.MD DEL EXPEDIENTE
# =========================================================================
def create_readme():
    t = AGG["totals"]
    p1 = AGG["pkg_stats"]["CARP"]
    p2 = AGG["pkg_stats"]["ESTR"]
    content = f"""# Estudio de Licitación {DATA['codigo']} · Nuevo Edificio de Juzgados de Ciutadella de Menorca

- **Código interno:** `{DATA['codigo']}`
- **Referencia:** `{DATA['referencia']}`
- **Fecha:** {DATA['fecha']}
- **Obra:** {DATA['proyecto']['titulo']} ({DATA['proyecto']['expediente']})
- **Emplazamiento:** {DATA['proyecto']['emplazamiento']}
- **Promotor:** {DATA['proyecto']['promotor']}
- **Proyectista:** {DATA['proyecto']['arquitectos']}
- **Alcance:** Paquete 1 (Carpintería Metálica y Cerrajería · 29 partidas) + Paquete 2 (Estructura Metálica e Intumescente · 3 partidas) · Suministro, flete marítimo a Menorca, fabricación en taller Sant Lluís y montaje completo en Ciutadella.

---

## Resumen Económico Consolidado (Sin IVA)

| Paquete | Partidas | PEM Proyecto | Coste Real Menorca | Oferta Recomendada HAM | Margen Bruto | % Margen | Desv. vs PEM |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Paquete 1 · Carpintería Metálica y Cerrajería** | {p1['count']} | {eur(p1['pem'])} | {eur(p1['cost'])} | **{eur(p1['sell'])}** | {eur(p1['marg_eur'])} | {pct(p1['marg_pct'])} | {pct(p1['dev_pct'], signed=True)} |
| **Paquete 2 · Estructura Metálica + Intumescente** | {p2['count']} | {eur(p2['pem'])} | {eur(p2['cost'])} | **{eur(p2['sell'])}** | {eur(p2['marg_eur'])} | {pct(p2['marg_pct'])} | {pct(p2['dev_pct'], signed=True)} |
| **TOTAL COMBINADO (Sin IVA)** | **{t['count']}** | **{eur(t['pem'])}** | **{eur(t['cost'])}** | **{eur(t['sell'])}** | **{eur(t['marg_eur'])}** | **{pct(t['marg_pct'])}** | **{pct(t['dev_pct'], signed=True)}** |

- **IVA (21%):** {eur(t['iva'])}
- **Total Oferta Recomendada (con IVA):** **{eur(t['con_iva'])}**
- **Coherencia con `P-2026-0066` (Grupo Ortiz):** Las 15 partidas de fabricación propia HAM suman exactamente **222.508,78 €** (que sumando Tramex `07.02.09` 2.681,60 € y Albardillas `08.03.03` 4.054,05 € igualan al céntimo los **229.244,43 €** de `P-2026-0066`).

---

## Entregables del Expediente

- [Estudio_Licitacion_P2026_0072_Juzgados_Ciutadella.xlsx](file:///{BASE_DIR.replace(chr(92), '/')}/Estudio_Licitacion_P2026_0072_Juzgados_Ciutadella.xlsx): Libro Excel con 5 pestañas y fórmulas activas (`Resumen Ejecutivo`, `Oferta Carpinteria (29)`, `Oferta Estructura (3)`, `Escandallo Interno (32)`, `Auditoria Riesgos y RFQ`).
- [estudio-licitacion-interno.pdf](file:///{BASE_DIR.replace(chr(92), '/')}/estudio-licitacion-interno.pdf) / [HTML](file:///{BASE_DIR.replace(chr(92), '/')}/estudio-licitacion-interno.html): Estudio confidencial para dirección HAM (escenarios, escandallo completo, 12 hallazgos forenses, RFI, RFQ y upsell).
- [presupuesto-cliente.pdf](file:///{BASE_DIR.replace(chr(92), '/')}/presupuesto-cliente.pdf) / [HTML](file:///{BASE_DIR.replace(chr(92), '/')}/presupuesto-cliente.html): Oferta económica formal para constructora/cliente (sin costes ni márgenes internos).
- [solicitudes-rfq-proveedores.md](file:///{BASE_DIR.replace(chr(92), '/')}/solicitudes-rfq-proveedores.md): 6 borradores de petición de ofertas vinculantes listos para enviar.
- [datos.json](file:///{BASE_DIR.replace(chr(92), '/')}/datos.json): Base estructurada auditable del estudio.
"""
    out_md = os.path.join(BASE_DIR, "README.md")
    with open(out_md, "w", encoding="utf-8") as f:
        f.write(content)
    print("README generado:", out_md)
    return out_md


# =========================================================================
# 6. RENDERIZADO PDF CON CHROME / EDGE HEADLESS
# =========================================================================
def render_pdf(html_path, pdf_path):
    browser = next((p for p in CHROME_CANDIDATES if os.path.exists(p)), None)
    if not browser:
        raise RuntimeError("No se encontró Chrome ni Edge para renderizar PDF.")
    url = "file:///" + html_path.replace("\\", "/")
    cmd = [
        browser,
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_path}",
        url,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if res.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError(f"Error generando PDF {pdf_path}: {res.stderr}")
    print(f"PDF generado ({os.path.getsize(pdf_path):,} bytes):", pdf_path)


if __name__ == "__main__":
    create_excel()
    h_int = create_html_interno()
    h_cli = create_html_cliente()
    create_rfq_md()
    create_readme()

    render_pdf(h_int, os.path.join(BASE_DIR, "estudio-licitacion-interno.pdf"))
    render_pdf(h_cli, os.path.join(BASE_DIR, "presupuesto-cliente.pdf"))
    print("TODOS LOS DOCUMENTOS P-2026-0072 GENERADOS CON ÉXITO.")
