import os
import json
import subprocess
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(BASE_DIR, "datos.json"), "r", encoding="utf-8") as f:
    DATA = json.load(f)

CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
EXCEL_FILENAME = "Presupuesto_P2026_0072_Celosia_Cancelas_Aluminio_Luis_Recabarren.xlsx"


def eur(val):
    return f"{val:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def num_es(val, dec=2):
    fmt = f"{{:,.{dec}f}}"
    return fmt.format(val).replace(",", "X").replace(".", ",").replace("X", ".")


# -------------------------------------------------------------------------
# 1. GENERACIÓN DE EXCEL CON FÓRMULAS ACTIVAS (3 HOJAS)
# -------------------------------------------------------------------------
def create_excel():
    wb = Workbook()

    NAVY = "0F172A"
    ACCENT = "0284C7"
    SLATE_LIGHT = "F8FAFC"
    SUBHEADER_FILL = "E2E8F0"
    TOTAL_FILL = "E0F2FE"
    GREEN_LIGHT = "DCFCE7"
    GREEN_DARK = "15803D"
    WARN_FILL = "FEF3C7"
    WARN_TEXT = "92400E"

    fill_header = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    fill_sub = PatternFill(start_color=SUBHEADER_FILL, end_color=SUBHEADER_FILL, fill_type="solid")
    fill_alt = PatternFill(start_color=SLATE_LIGHT, end_color=SLATE_LIGHT, fill_type="solid")
    fill_tot = PatternFill(start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid")
    fill_green = PatternFill(start_color=GREEN_LIGHT, end_color=GREEN_LIGHT, fill_type="solid")
    fill_warn = PatternFill(start_color=WARN_FILL, end_color=WARN_FILL, fill_type="solid")

    font_title = Font(name="Segoe UI", size=13, bold=True, color=NAVY)
    font_sub = Font(name="Segoe UI", size=9.5, bold=True, color=ACCENT)
    font_header = Font(name="Segoe UI", size=9.5, bold=True, color="FFFFFF")
    font_sec = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    font_bold = Font(name="Segoe UI", size=9, bold=True, color="000000")
    font_reg = Font(name="Segoe UI", size=8.5, color="1E293B")
    font_tot = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    font_tot_acc = Font(name="Segoe UI", size=10.5, bold=True, color=ACCENT)
    font_green = Font(name="Segoe UI", size=9, bold=True, color=GREEN_DARK)
    font_warn = Font(name="Segoe UI", size=8.5, bold=True, color=WARN_TEXT)

    border_thin = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    border_total = Border(
        top=Side(style="thin", color=NAVY),
        bottom=Side(style="double", color=NAVY),
    )

    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]

    # -------------------------------------------------------------
    # HOJA 1: PRESUPUESTO CLIENTE
    # -------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "Presupuesto Cliente"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "ALUFAC — CARPINTERÍA DE ALUMINIO, CANCELAS Y CERRAMIENTOS · MENORCA"
    ws1["A1"].font = font_title
    ws1["A2"] = f"{e['razon_social'].upper()} · CIF: {e['cif']} · {e['domicilio']}, {e['codigo_postal']} {e['localidad']} (Menorca) · {e['web']}"
    ws1["A2"].font = font_sub

    ws1["A4"] = f"PRESUPUESTO {p['codigo']} — CELOSÍA PERIMETRAL (80 ML), PUERTA CORREDERA MOTORIZADA Y PUERTAS PEATONALES (GRIS ANTRACITA TEXTURIZADO)"
    ws1["A4"].font = font_sec

    meta_rows = [
        ("Cliente:", c["nombre_fiscal"], "Fecha:", p["fecha"]),
        ("Ubicación Obra:", p["lugar_obra"], "Validez:", f"{p['validez_dias']} días naturales"),
        ("Acabado:", "Aluminio CORTIZO · Lacado Gris Antracita Texturizado (RAL 7016 · QUALICOAT SEASIDE)", "Plazo Entrega:", p["plazo_entrega"]),
        ("Montaje Estimado:", p["plazo_montaje"], "Forma de Pago:", p["forma_pago"]),
    ]

    curr_row = 6
    for lbl1, val1, lbl2, val2 in meta_rows:
        ws1[f"A{curr_row}"] = lbl1
        ws1[f"A{curr_row}"].font = font_bold
        ws1[f"A{curr_row}"].fill = fill_sub
        ws1[f"B{curr_row}"] = val1
        ws1[f"B{curr_row}"].font = font_reg
        ws1[f"B{curr_row}"].alignment = Alignment(wrap_text=True, vertical="center")
        ws1.merge_cells(f"B{curr_row}:D{curr_row}")

        ws1[f"E{curr_row}"] = lbl2
        ws1[f"E{curr_row}"].font = font_bold
        ws1[f"E{curr_row}"].fill = fill_sub
        ws1[f"F{curr_row}"] = val2
        ws1[f"F{curr_row}"].font = font_reg
        ws1[f"F{curr_row}"].alignment = Alignment(wrap_text=True, vertical="center")
        ws1.merge_cells(f"F{curr_row}:G{curr_row}")

        for col_idx in range(1, 8):
            ws1.cell(row=curr_row, column=col_idx).border = border_thin
        ws1.row_dimensions[curr_row].height = 20
        curr_row += 1

    curr_row += 1
    headers_ws1 = ["Nº", "Código", "Concepto y Descripción Técnica", "Ud.", "Cantidad", "Precio Unit. (€)", "Importe (€)"]
    for idx, h in enumerate(headers_ws1, 1):
        cell = ws1.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in (1, 2, 4) else ("right" if idx >= 5 else "left"), vertical="center")
        cell.border = border_thin
    ws1.row_dimensions[curr_row].height = 22
    curr_row += 1

    start_partidas = curr_row
    for i, item in enumerate(DATA["partidas_cliente"]):
        ws1.cell(row=curr_row, column=1, value=item["num"]).alignment = Alignment(horizontal="center", vertical="top")
        ws1.cell(row=curr_row, column=2, value=item["codigo_partida"]).alignment = Alignment(horizontal="center", vertical="top")
        ws1.cell(row=curr_row, column=3, value=f"{item['concepto']}\n{item['descripcion']}").alignment = Alignment(wrap_text=True, vertical="top")
        ws1.cell(row=curr_row, column=4, value=item["unidad"]).alignment = Alignment(horizontal="center", vertical="top")
        c_qty = ws1.cell(row=curr_row, column=5, value=item["cantidad"])
        c_qty.number_format = "#,##0.00"
        c_qty.alignment = Alignment(horizontal="right", vertical="top")
        c_pu = ws1.cell(row=curr_row, column=6, value=item["precio_unitario"])
        c_pu.number_format = '#,##0.00 "€"'
        c_pu.alignment = Alignment(horizontal="right", vertical="top")
        c_imp = ws1.cell(row=curr_row, column=7, value=f"=E{curr_row}*F{curr_row}")
        c_imp.number_format = '#,##0.00 "€"'
        c_imp.alignment = Alignment(horizontal="right", vertical="top")

        for col_idx in range(1, 8):
            cell = ws1.cell(row=curr_row, column=col_idx)
            cell.border = border_thin
            cell.font = font_bold if col_idx in (1, 7) else font_reg
            if i % 2 == 1:
                cell.fill = fill_alt
        ws1.row_dimensions[curr_row].height = 78
        curr_row += 1
    end_partidas = curr_row - 1

    curr_row += 1
    # Totales
    tot_rows = [
        ("BASE IMPONIBLE (SIN IVA)", f"=SUM(G{start_partidas}:G{end_partidas})", font_tot, fill_sub),
        ("IVA APLICABLE (21%)", f"=ROUND(G{curr_row}*0.21, 2)", font_reg, None),
        ("TOTAL PRESUPUESTO (IVA INCLUIDO)", f"=G{curr_row}+G{curr_row+1}", font_tot_acc, fill_tot),
    ]
    for idx_t, (lbl, formula, fnt, fl) in enumerate(tot_rows):
        r = curr_row + idx_t
        ws1.merge_cells(f"A{r}:F{r}")
        ws1[f"A{r}"] = lbl
        ws1[f"A{r}"].font = fnt
        ws1[f"A{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws1[f"G{r}"] = formula
        ws1[f"G{r}"].font = fnt
        ws1[f"G{r}"].number_format = '#,##0.00 "€"'
        ws1[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        for col_idx in range(1, 8):
            ws1.cell(row=r, column=col_idx).border = border_total if idx_t == 2 else border_thin
            if fl:
                ws1.cell(row=r, column=col_idx).fill = fl
        ws1.row_dimensions[r].height = 22 if idx_t == 2 else 19

    curr_row += 4
    ws1[f"A{curr_row}"] = "CONDICIONES, INCLUIDOS Y NO INCLUIDOS"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1
    for lbl, lst in [("INCLUIDO:", DATA["condiciones_cliente"]["incluidos"]), ("NO INCLUIDO:", DATA["condiciones_cliente"]["no_incluidos"])]:
        ws1[f"A{curr_row}"] = lbl
        ws1[f"A{curr_row}"].font = font_bold
        curr_row += 1
        for line in lst:
            ws1.merge_cells(f"A{curr_row}:G{curr_row}")
            ws1[f"A{curr_row}"] = f"• {line}"
            ws1[f"A{curr_row}"].font = font_reg
            ws1[f"A{curr_row}"].alignment = Alignment(wrap_text=True)
            ws1.row_dimensions[curr_row].height = 17
            curr_row += 1

    widths_ws1 = [6, 15, 68, 7, 11, 15, 16]
    for idx, w in enumerate(widths_ws1, 1):
        ws1.column_dimensions[get_column_letter(idx)].width = w
    ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
    ws1.page_setup.paperSize = ws1.PAPERSIZE_A4
    ws1.sheet_properties.pageSetUpPr.fitToPage = True
    ws1.page_setup.fitToWidth = 1
    ws1.page_setup.fitToHeight = 0

    # -------------------------------------------------------------
    # HOJA 2: ESCANDALLO INTERNO (MATERIALES + MO + MADERESA)
    # -------------------------------------------------------------
    ws2 = wb.create_sheet("Escandallo Interno")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = f"ESCANDALLO TÉCNICO INTERNO — {p['codigo']} · {c['nombre_fiscal']} (USO INTERNO ALUFAC / DIXIS)"
    ws2["A1"].font = font_title
    ws2["A2"] = f"Base Proveedor Aluminio: {DATA['referencia_proveedor']['proveedor']} · Oferta {DATA['referencia_proveedor']['oferta_num']} ({DATA['referencia_proveedor']['fecha']}) = {eur(DATA['referencia_proveedor']['base_imponible_ofertada'])} + ajustes medidas/postes/3ª hoja"
    ws2["A2"].font = font_sub

    r = 4
    ws2[f"A{r}"] = "1. MATERIALES, HERRAJES INOX, AUTOMATISMOS Y LOGÍSTICA"
    ws2[f"A{r}"].font = font_sec
    r += 1
    hdr_mat = ["Partida", "Concepto de Material / Herraje / Servicio", "Ud.", "Cantidad", "Coste Unit. (€)", "Coste Total (€)"]
    for idx, h in enumerate(hdr_mat, 1):
        cell = ws2.cell(row=r, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in (1, 3) else ("right" if idx >= 4 else "left"), vertical="center")
        cell.border = border_thin
    r += 1
    mat_start = r
    for i, m in enumerate(DATA["escandallo_interno"]["materiales_y_logistica"]):
        ws2.cell(row=r, column=1, value=m["partida"]).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row=r, column=2, value=m["concepto"]).alignment = Alignment(wrap_text=True, vertical="center")
        ws2.cell(row=r, column=3, value=m["unidad"]).alignment = Alignment(horizontal="center", vertical="center")
        c_q = ws2.cell(row=r, column=4, value=m["cantidad"])
        c_q.number_format = "#,##0.00"
        c_cu = ws2.cell(row=r, column=5, value=m["coste_unitario"])
        c_cu.number_format = '#,##0.00 "€"'
        c_ct = ws2.cell(row=r, column=6, value=f"=D{r}*E{r}")
        c_ct.number_format = '#,##0.00 "€"'
        for col_idx in range(1, 7):
            cell = ws2.cell(row=r, column=col_idx)
            cell.border = border_thin
            cell.font = font_bold if col_idx == 6 else font_reg
            if i % 2 == 1:
                cell.fill = fill_alt
        ws2.row_dimensions[r].height = 24
        r += 1
    mat_end = r - 1

    ws2.merge_cells(f"A{r}:E{r}")
    ws2[f"A{r}"] = "SUBTOTAL MATERIALES, HERRAJES, MOTORIZACIÓN Y LOGÍSTICA"
    ws2[f"A{r}"].font = font_tot
    ws2[f"A{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws2[f"F{r}"] = f"=SUM(F{mat_start}:F{mat_end})"
    ws2[f"F{r}"].font = font_tot
    ws2[f"F{r}"].number_format = '#,##0.00 "€"'
    for col_idx in range(1, 7):
        ws2.cell(row=r, column=col_idx).fill = fill_sub
        ws2.cell(row=r, column=col_idx).border = border_total
    row_tot_mat = r

    r += 2
    ws2[f"A{r}"] = "2. MANO DE OBRA (TALLER ALUMINIO 35 €/H · MONTAJE OBRA / AUTOMATISMOS 40 €/H)"
    ws2[f"A{r}"].font = font_sec
    r += 1
    hdr_mo = ["Partida", "Descripción de Trabajos", "Tipo", "Horas", "Tarifa (€/h)", "Coste Total (€)"]
    for idx, h in enumerate(hdr_mo, 1):
        cell = ws2.cell(row=r, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in (1, 3) else ("right" if idx >= 4 else "left"), vertical="center")
        cell.border = border_thin
    r += 1
    mo_start = r
    for i, mo in enumerate(DATA["escandallo_interno"]["mano_obra"]):
        ws2.cell(row=r, column=1, value=mo["partida"]).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row=r, column=2, value=mo["concepto"]).alignment = Alignment(wrap_text=True, vertical="center")
        ws2.cell(row=r, column=3, value=mo["tipo"]).alignment = Alignment(horizontal="center", vertical="center")
        c_h = ws2.cell(row=r, column=4, value=mo["horas"])
        c_h.number_format = "#,##0.00"
        c_t = ws2.cell(row=r, column=5, value=mo["tarifa_hora"])
        c_t.number_format = '#,##0.00 "€"'
        c_ct = ws2.cell(row=r, column=6, value=f"=D{r}*E{r}")
        c_ct.number_format = '#,##0.00 "€"'
        for col_idx in range(1, 7):
            cell = ws2.cell(row=r, column=col_idx)
            cell.border = border_thin
            cell.font = font_bold if col_idx == 6 else font_reg
            if i % 2 == 1:
                cell.fill = fill_alt
        ws2.row_dimensions[r].height = 22
        r += 1
    mo_end = r - 1

    ws2.merge_cells(f"A{r}:C{r}")
    ws2[f"A{r}"] = "SUBTOTAL MANO DE OBRA (HORAS Y COSTE)"
    ws2[f"A{r}"].font = font_tot
    ws2[f"A{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws2[f"D{r}"] = f"=SUM(D{mo_start}:D{mo_end})"
    ws2[f"D{r}"].font = font_tot
    ws2[f"D{r}"].number_format = '#,##0.00 "h"'
    ws2[f"F{r}"] = f"=SUM(F{mo_start}:F{mo_end})"
    ws2[f"F{r}"].font = font_tot
    ws2[f"F{r}"].number_format = '#,##0.00 "€"'
    for col_idx in range(1, 7):
        ws2.cell(row=r, column=col_idx).fill = fill_sub
        ws2.cell(row=r, column=col_idx).border = border_total
    row_tot_mo = r

    r += 2
    ws2.merge_cells(f"A{r}:E{r}")
    ws2[f"A{r}"] = "COSTE DIRECTO TOTAL DEL PROYECTO"
    ws2[f"A{r}"].font = font_tot_acc
    ws2[f"A{r}"].alignment = Alignment(horizontal="right", vertical="center")
    ws2[f"F{r}"] = f"=F{row_tot_mat}+F{row_tot_mo}"
    ws2[f"F{r}"].font = font_tot_acc
    ws2[f"F{r}"].number_format = '#,##0.00 "€"'
    for col_idx in range(1, 7):
        ws2.cell(row=r, column=col_idx).fill = fill_tot
        ws2.cell(row=r, column=col_idx).border = border_total
    ws2.row_dimensions[r].height = 24

    for idx, w in enumerate([10, 74, 10, 11, 14, 16], 1):
        ws2.column_dimensions[get_column_letter(idx)].width = w
    ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0

    # -------------------------------------------------------------
    # HOJA 3: RENTABILIDAD Y ALERTAS MADERESA
    # -------------------------------------------------------------
    ws3 = wb.create_sheet("Rentabilidad y Alertas")
    ws3.views.sheetView[0].showGridLines = True

    ws3["A1"] = f"CUADRO DE RENTABILIDAD POR PARTIDA Y AUDITORÍA OFERTA MADERESA — {p['codigo']}"
    ws3["A1"].font = font_title

    r = 3
    hdr_rent = ["Partida", "Concepto Resumido", "Coste Mat/Log (€)", "Coste MO (€)", "Coste Directo (€)", "Precio Venta (€)", "Beneficio (€)", "Margen s/Venta"]
    for idx, h in enumerate(hdr_rent, 1):
        cell = ws3.cell(row=r, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx == 1 else ("right" if idx >= 3 else "left"), vertical="center")
        cell.border = border_thin
    r += 1
    rent_start = r
    for i, item in enumerate(DATA["partidas_cliente"]):
        num_p = item["num"]
        ws3.cell(row=r, column=1, value=num_p).alignment = Alignment(horizontal="center")
        ws3.cell(row=r, column=2, value=item["concepto"]).alignment = Alignment(wrap_text=True)
        ws3.cell(row=r, column=3, value=f'=SUMIF(\'Escandallo Interno\'!$A${mat_start}:$A${mat_end}, A{r}, \'Escandallo Interno\'!$F${mat_start}:$F${mat_end})').number_format = '#,##0.00 "€"'
        ws3.cell(row=r, column=4, value=f'=SUMIF(\'Escandallo Interno\'!$A${mo_start}:$A${mo_end}, A{r}, \'Escandallo Interno\'!$F${mo_start}:$F${mo_end})').number_format = '#,##0.00 "€"'
        ws3.cell(row=r, column=5, value=f"=C{r}+D{r}").number_format = '#,##0.00 "€"'
        ws3.cell(row=r, column=6, value=f"='Presupuesto Cliente'!G{start_partidas + i}").number_format = '#,##0.00 "€"'
        ws3.cell(row=r, column=7, value=f"=F{r}-E{r}").number_format = '#,##0.00 "€"'
        ws3.cell(row=r, column=8, value=f"=IF(F{r}>0, G{r}/F{r}, 0)").number_format = "0.00%"
        for col_idx in range(1, 9):
            cell = ws3.cell(row=r, column=col_idx)
            cell.border = border_thin
            cell.font = font_green if col_idx in (7, 8) else (font_bold if col_idx in (1, 5, 6) else font_reg)
            if i % 2 == 1:
                cell.fill = fill_alt
        ws3.row_dimensions[r].height = 28
        r += 1
    rent_end = r - 1

    ws3.merge_cells(f"A{r}:B{r}")
    ws3[f"A{r}"] = "TOTAL CONSOLIDADO DEL PROYECTO (SIN IVA)"
    ws3[f"A{r}"].font = font_tot
    ws3[f"A{r}"].alignment = Alignment(horizontal="right", vertical="center")
    for col_idx, col_let in [(3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G")]:
        c_sum = ws3.cell(row=r, column=col_idx, value=f"=SUM({col_let}{rent_start}:{col_let}{rent_end})")
        c_sum.number_format = '#,##0.00 "€"'
        c_sum.font = font_tot_acc if col_idx in (6, 7) else font_tot
    ws3.cell(row=r, column=8, value=f"=G{r}/F{r}").number_format = "0.00%"
    ws3.cell(row=r, column=8).font = font_green
    for col_idx in range(1, 9):
        ws3.cell(row=r, column=col_idx).fill = fill_green if col_idx in (7, 8) else fill_tot
        ws3.cell(row=r, column=col_idx).border = border_total
    ws3.row_dimensions[r].height = 24

    r += 2
    ws3[f"A{r}"] = "ALERTAS CRÍTICAS Y DISCREPANCIAS DETECTADAS EN OFERTA MADERESA (2.026/OFM/4.548 · 03/12/2026)"
    ws3[f"A{r}"].font = font_sec
    r += 1
    for alert in DATA["escandallo_interno"]["alertas_tecnicas_y_riesgos"]:
        ws3.merge_cells(f"A{r}:H{r}")
        ws3[f"A{r}"] = f"⚠ {alert}"
        ws3[f"A{r}"].font = font_warn
        ws3[f"A{r}"].fill = fill_warn
        ws3[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="center")
        for col_idx in range(1, 9):
            ws3.cell(row=r, column=col_idx).border = border_thin
        ws3.row_dimensions[r].height = 38
        r += 1

    for idx, w in enumerate([10, 44, 15, 13, 15, 15, 14, 14], 1):
        ws3.column_dimensions[get_column_letter(idx)].width = w
    ws3.page_setup.orientation = ws3.ORIENTATION_LANDSCAPE
    ws3.sheet_properties.pageSetUpPr.fitToPage = True
    ws3.page_setup.fitToWidth = 1
    ws3.page_setup.fitToHeight = 0

    xlsx_path = os.path.join(BASE_DIR, EXCEL_FILENAME)
    wb.save(xlsx_path)
    print(f"[OK] Excel guardado: {xlsx_path}")
    return xlsx_path


# -------------------------------------------------------------------------
# 2. ESQUEMA SVG DE LAS 4 PARTIDAS PARA DOCUMENTO CLIENTE
# -------------------------------------------------------------------------
def esquema_svg():
    # Build clean architectural elevation diagram of the 4 items (not strictly 1:1 with 70ml, schematic)
    def slats_v(x, y, w, h, step=8):
        out = []
        cx = x + step
        while cx < x + w - 2:
            out.append(f'<line x1="{cx}" y1="{y}" x2="{cx}" y2="{y+h}" stroke="#475569" stroke-width="0.65"/>')
            cx += step
        return "\n".join(out)

    # Diagonal louver lines for celosia
    cel_lines = []
    for k in range(10):
        ly = 74 + k * 5.2
        cel_lines.append(f'<line x1="20" y1="{ly:.1f}" x2="178" y2="{ly:.1f}" stroke="#64748b" stroke-width="0.8"/>')
    # Posts every 1.2m (4 posts shown schematically)
    cel_posts = []
    for px in [20, 72, 125, 178]:
        cel_posts.append(f'<rect x="{px-2.5}" y="68" width="5" height="72" fill="#2f363d"/>')

    return f"""
    <svg viewBox="0 0 680 156" width="100%" height="104" xmlns="http://www.w3.org/2000/svg" style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:4px;">
      <!-- P1: CELOSIA -->
      <text x="99" y="14" font-family="Segoe UI, Arial" font-size="7.2" font-weight="700" fill="#0f172a" text-anchor="middle">P01 · CELOSÍA LAMAS DIAGONALES (80 ML)</text>
      <rect x="20" y="70" width="158" height="55" fill="#383e42" stroke="#2f363d" stroke-width="1.2"/>
      {''.join(cel_lines)}
      {''.join(cel_posts)}
      <!-- Muro base embutido -->
      <rect x="12" y="125" width="174" height="16" fill="#cbd5e1" stroke="#64748b" stroke-width="0.8"/>
      <text x="99" y="136" font-family="Segoe UI, Arial" font-size="6" fill="#334155" text-anchor="middle">Postes 40×40 embutidos en obra c/ 1,20 ml</text>
      <text x="99" y="64" font-family="Segoe UI, Arial" font-size="6.3" font-weight="700" fill="#0369a1" text-anchor="middle">h = 1,00 m · paso 1,20 m</text>

      <line x1="196" y1="10" x2="196" y2="146" stroke="#cbd5e1" stroke-width="0.9" stroke-dasharray="3,2"/>

      <!-- P2: CORREDERA 3.80 x 2.00 -->
      <text x="304" y="14" font-family="Segoe UI, Arial" font-size="7.2" font-weight="700" fill="#0f172a" text-anchor="middle">P02 · CORREDERA MOTORIZADA (3,80 × 2,00 m)</text>
      <rect x="212" y="28" width="184" height="106" fill="#2f363d" stroke="#1e293b" stroke-width="2.5"/>
      <rect x="217" y="33" width="174" height="96" fill="#383e42" stroke="#475569" stroke-width="0.8"/>
      {slats_v(217, 33, 174, 96, 8.5)}
      <!-- Arrow sliding -->
      <line x1="275" y1="81" x2="333" y2="81" stroke="#38bdf8" stroke-width="1.4"/>
      <polygon points="333,77 341,81 333,85" fill="#38bdf8"/>
      <!-- Motor box -->
      <rect x="398" y="114" width="16" height="20" rx="2" fill="#0284c7" stroke="#0f172a" stroke-width="0.8"/>
      <text x="406" y="127" font-family="Segoe UI, Arial" font-size="5.5" font-weight="700" fill="#fff" text-anchor="middle">M</text>
      <line x1="208" y1="135" x2="416" y2="135" stroke="#475569" stroke-width="1.5"/>
      <text x="304" y="146" font-family="Segoe UI, Arial" font-size="6.1" fill="#475569" text-anchor="middle">Carril inox 316 · Motor 24V + 2 mandos</text>

      <line x1="426" y1="10" x2="426" y2="146" stroke="#cbd5e1" stroke-width="0.9" stroke-dasharray="3,2"/>

      <!-- P3: PEATONAL DOBLE 2.00 x 2.00 -->
      <text x="492" y="14" font-family="Segoe UI, Arial" font-size="7.2" font-weight="700" fill="#0f172a" text-anchor="middle">P03 · PEATONAL DOBLE (2,00 × 2,00 m)</text>
      <rect x="442" y="28" width="100" height="106" fill="#2f363d"/>
      <rect x="446" y="32" width="45" height="98" fill="#383e42" stroke="#64748b" stroke-width="0.8"/>
      {slats_v(446, 32, 45, 98, 7.5)}
      <rect x="493" y="32" width="45" height="98" fill="#383e42" stroke="#64748b" stroke-width="0.8"/>
      {slats_v(493, 32, 45, 98, 7.5)}
      <!-- Handle + electric strike dot -->
      <rect x="495" y="75" width="3" height="14" fill="#cbd5e1" rx="1"/>
      <circle cx="492" cy="82" r="2.2" fill="#38bdf8"/>
      <text x="492" y="146" font-family="Segoe UI, Arial" font-size="6.1" fill="#475569" text-anchor="middle">2 hojas (~1,00 m) · Pestillo eléctrico</text>

      <line x1="558" y1="10" x2="558" y2="146" stroke="#cbd5e1" stroke-width="0.9" stroke-dasharray="3,2"/>

      <!-- P4: PEATONAL SIMPLE 1.20 x 2.00 -->
      <text x="618" y="14" font-family="Segoe UI, Arial" font-size="7.2" font-weight="700" fill="#0f172a" text-anchor="middle">P04 · PEATONAL SIMPLE</text>
      <text x="618" y="22.5" font-family="Segoe UI, Arial" font-size="6.3" font-weight="700" fill="#0369a1" text-anchor="middle">(1,20 × 2,00 m)</text>
      <rect x="588" y="28" width="60" height="106" fill="#2f363d"/>
      <rect x="593" y="32" width="50" height="98" fill="#383e42" stroke="#64748b" stroke-width="0.8"/>
      {slats_v(593, 32, 50, 98, 8.3)}
      <rect x="596" y="75" width="3" height="14" fill="#cbd5e1" rx="1"/>
      <circle cx="592" cy="82" r="2.2" fill="#38bdf8"/>
      <text x="618" y="146" font-family="Segoe UI, Arial" font-size="6.1" fill="#475569" text-anchor="middle">1 hoja · Pestillo eléctrico</text>
    </svg>
    """


# -------------------------------------------------------------------------
# 3. HTML CLIENTE (A4 LIMPIO CON FOTO DE MODELO Y ESQUEMA)
# -------------------------------------------------------------------------
def create_cliente_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    tot = DATA["totales_economicos"]

    rows_html = ""
    for item in DATA["partidas_cliente"]:
        rows_html += f"""
        <tr>
          <td class="center bold">{item['num']}</td>
          <td class="center code">{item['codigo_partida']}</td>
          <td>
            <strong>{item['concepto']}</strong>
            <span class="desc">{item['descripcion']}</span>
          </td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num_es(item['cantidad'], 2 if item['unidad']=='ml' else 0)}</td>
          <td class="right">{eur(item['precio_unitario'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
        </tr>
        """

    inc_html = "".join(f"<li>{x}</li>" for x in DATA["condiciones_cliente"]["incluidos"])
    no_inc_html = "".join(f"<li>{x}</li>" for x in DATA["condiciones_cliente"]["no_incluidos"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>ALUFAC · Presupuesto {p['codigo']} — Celosía y Cancelas de Aluminio · {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 5mm 8.5mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.15pt; line-height: 1.19; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #0284c7; padding-bottom: 3.5px; margin-bottom: 4px; }}
    .brand-group {{ display: flex; flex-direction: column; align-items: flex-start; gap: 1px; }}
    .logo {{ height: 29px; width: auto; display: block; }}
    .subbrand {{ font-size: 6.7pt; color: #0369a1; font-weight: 700; letter-spacing: 0.02em; }}
    .company-info {{ text-align: right; font-size: 6.6pt; color: #475569; line-height: 1.16; }}
    .company-info strong {{ color: #0f172a; }}
    h1 {{ font-size: 8.5pt; color: #0f172a; margin: 0 0 3.5px 0; font-weight: 800; text-transform: uppercase; }}
    .banner {{ background: #f0f9ff; border-left: 3.5px solid #0284c7; padding: 3px 6.5px; font-size: 6.7pt; margin-bottom: 4px; color: #0c4a6e; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 6.8pt; }}
    table.meta td {{ padding: 2px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 14%; color: #334155; }}
    .visual-row {{ display: grid; grid-template-columns: 1.72fr 0.78fr; gap: 6px; margin-bottom: 4px; align-items: stretch; }}
    .photo-box {{ border: 1px solid #cbd5e1; border-radius: 4px; background: #f8fafc; padding: 3px; display: flex; flex-direction: column; justify-content: space-between; }}
    .photo-box img {{ width: 100%; height: 86px; object-fit: cover; object-position: 50% 56%; border-radius: 2.5px; display: block; }}
    .photo-cap {{ font-size: 5.9pt; color: #475569; text-align: center; margin-top: 2px; font-weight: 600; }}
    table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; }}
    table.items th {{ background: #0f172a; color: #fff; padding: 2.8px 4.5px; font-size: 6.8pt; text-align: left; }}
    table.items td {{ padding: 2.8px 4.5px; border-bottom: 1px solid #cbd5e1; vertical-align: top; font-size: 6.75pt; }}
    table.items tbody tr:nth-child(even) td {{ background: #f8fafc; }}
    .desc {{ font-size: 6.15pt; color: #475569; margin-top: 1px; line-height: 1.15; display: block; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .code {{ font-family: monospace; font-size: 6.35pt; color: #0369a1; font-weight: 700; white-space: nowrap; }}
    .totals-wrap {{ display: flex; justify-content: flex-end; margin-bottom: 4px; }}
    table.totals {{ width: 45%; border-collapse: collapse; font-size: 7.3pt; }}
    table.totals td {{ padding: 2.6px 6px; border: 1px solid #cbd5e1; }}
    table.totals tr.base td {{ background: #f1f5f9; font-weight: 700; }}
    table.totals tr.grand td {{ background: #0f172a; color: #fff; font-weight: 800; font-size: 8.2pt; }}
    .conds {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4px 6.5px; font-size: 6.25pt; line-height: 1.15; margin-bottom: 4px; }}
    .conds h3 {{ margin: 0 0 1.5px 0; font-size: 6.8pt; color: #0369a1; text-transform: uppercase; letter-spacing: 0.04em; }}
    .conds-grid {{ display: grid; grid-template-columns: 1.08fr 0.92fr; gap: 8px; }}
    .conds ul {{ margin: 1px 0 0 12px; padding: 0; }}
    .conds li {{ margin-bottom: 1.2px; }}
    .sign-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }}
    .sig-box {{ border: 1px dashed #94a3b8; border-radius: 4px; padding: 3.5px 7px; min-height: 32px; font-size: 6.2pt; color: #475569; background: #fafbfc; }}
    .footer-note {{ margin-top: 3px; font-size: 6pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2px; }}
  </style>
</head>
<body>
  <div class="header">
    <div class="brand-group">
      <img src="logo-alufac.svg" class="logo" alt="ALUFAC">
      <div class="subbrand">{e['submarca']}</div>
    </div>
    <div class="company-info">
      <strong>{e['razon_social']}</strong> · CIF {e['cif']}<br>
      {e['domicilio']}, {e['codigo_postal']} {e['localidad']} ({e['provincia']})<br>
      Tel / WhatsApp: <strong>{e['movil']}</strong> · Fijo: {e['telefono']}<br>
      <strong>{e['email']}</strong> · {e['web']}
    </div>
  </div>

  <h1>PRESUPUESTO {p['codigo']} — CELOSÍA DE LAMAS DIAGONALES (80 ML), PUERTA CORREDERA MOTORIZADA Y PUERTAS PEATONALES</h1>
  <div class="banner">
    <strong>CALIDAD EXTERIOR MENORCA (AMBIENTE MARINO C4/C5):</strong> Fabricación integral en perfilería de aluminio <strong>CORTIZO</strong> acabado lacado <strong>Gris Antracita Texturizado (RAL 7016 · QUALICOAT SEASIDE)</strong>, tornillería inoxidable A4 y rodadura de la puerta corredera en <strong>Acero Inoxidable AISI 316</strong>. Sujeto a medición definitiva en obra.
  </div>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente</td>
      <td><strong>{c['nombre_fiscal']}</strong></td>
      <td class="lbl">Presupuesto</td>
      <td><strong>{p['codigo']}</strong></td>
    </tr>
    <tr>
      <td class="lbl">Ubicación Obra</td>
      <td>{p['lugar_obra']}</td>
      <td class="lbl">Fecha / Validez</td>
      <td>{p['fecha']} · {p['validez_dias']} días</td>
    </tr>
    <tr>
      <td class="lbl">Plazo Entrega</td>
      <td>{p['plazo_entrega']}</td>
      <td class="lbl">Montaje Obra</td>
      <td>{p['plazo_montaje']}</td>
    </tr>
    <tr>
      <td class="lbl">Forma de Pago</td>
      <td colspan="3">{p['forma_pago']}</td>
    </tr>
  </table>

  <div class="visual-row">
    <div>{esquema_svg()}</div>
    <div class="photo-box">
      <img src="foto-modelo-puertas-referencia.jpg" alt="Modelo de referencia cancelas">
      <div class="photo-cap">Referencia estética puertas (marco + lamas verticales machihembradas · Gris Antracita Texturizado)</div>
    </div>
  </div>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:4%">Nº</th>
        <th class="center" style="width:11.5%">Código</th>
        <th style="width:57.5%">Concepto y Descripción Técnica</th>
        <th class="center" style="width:4%">Ud.</th>
        <th class="right" style="width:5.5%">Cant.</th>
        <th class="right" style="width:8.5%">P. Unit.</th>
        <th class="right" style="width:9%">Importe</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>

  <div class="totals-wrap">
    <table class="totals">
      <tr class="base">
        <td>BASE IMPONIBLE</td>
        <td class="right">{eur(tot['base_imponible'])}</td>
      </tr>
      <tr>
        <td>I.V.A. ({tot['iva_porcentaje']}%)</td>
        <td class="right">{eur(tot['iva_importe'])}</td>
      </tr>
      <tr class="grand">
        <td>TOTAL PRESUPUESTO (IVA INCLUIDO)</td>
        <td class="right">{eur(tot['total_presupuesto'])}</td>
      </tr>
    </table>
  </div>

  <div class="conds">
    <div class="conds-grid">
      <div>
        <h3>Alcance Incluido</h3>
        <ul>{inc_html}</ul>
      </div>
      <div>
        <h3>No Incluido / A Cargo del Cliente</h3>
        <ul>{no_inc_html}</ul>
      </div>
    </div>
  </div>

  <div class="sign-grid">
    <div class="sig-box">
      <strong>Por ALUFAC / Dixis Recursos y Soluciones S.L.:</strong><br>
      {e['contacto']} · Dept. Técnico y Comercial
    </div>
    <div class="sig-box">
      <strong>Conforme Cliente ({c['nombre_fiscal']}):</strong><br>
      Firma, DNI/NIF y fecha de aceptación:
    </div>
  </div>

  <div class="footer-note">
    Presupuesto {p['codigo']} · {c['nombre_fiscal']} · {e['razon_social']} (CIF {e['cif']}) · Validez {p['validez_dias']} días desde {p['fecha']}
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-cliente.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Cliente guardado: {html_path}")
    return html_path


# -------------------------------------------------------------------------
# 4. HTML TÉCNICO INTERNO (ESCANDALLO + AUDITORÍA MADERESA + MARGEN)
# -------------------------------------------------------------------------
def create_interno_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    ref = DATA["referencia_proveedor"]
    esc = DATA["escandallo_interno"]
    tot_e = esc["totales_escandallo"]

    mat_rows = ""
    for m in esc["materiales_y_logistica"]:
        mat_rows += f"""
        <tr>
          <td class="center bold">P{m['partida']}</td>
          <td>{m['concepto']}</td>
          <td class="center">{m['unidad']}</td>
          <td class="right">{num_es(m['cantidad'])}</td>
          <td class="right">{eur(m['coste_unitario'])}</td>
          <td class="right bold">{eur(m['coste_total'])}</td>
        </tr>"""

    mo_rows = ""
    for mo in esc["mano_obra"]:
        mo_rows += f"""
        <tr>
          <td class="center bold">P{mo['partida']}</td>
          <td>{mo['concepto']}</td>
          <td class="center">{mo['tipo']}</td>
          <td class="right">{num_es(mo['horas'])} h</td>
          <td class="right">{eur(mo['tarifa_hora'])}/h</td>
          <td class="right bold">{eur(mo['coste_total'])}</td>
        </tr>"""

    rent_rows = ""
    for item in DATA["partidas_cliente"]:
        rent_rows += f"""
        <tr>
          <td class="center bold">{item['num']}</td>
          <td><strong>{item['concepto']}</strong></td>
          <td class="right">{num_es(item['cantidad'], 2 if item['unidad']=='ml' else 0)} {item['unidad']}</td>
          <td class="right">{eur(item['coste_total'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
          <td class="right green">{eur(item['margen_euros'])}</td>
          <td class="right green">{num_es(item['margen_pct'])}%</td>
        </tr>"""

    alerts_html = "".join(f"<li>{a}</li>" for a in esc["alertas_tecnicas_y_riesgos"])
    prov_html = "".join(f"<li>{pr}</li>" for pr in esc["proveedores_a_confirmar"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Estudio Técnico Interno {p['codigo']} — {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 7mm 9mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7pt; line-height: 1.2; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2.5px solid #991b1b; padding-bottom: 4px; margin-bottom: 5px; }}
    .title {{ font-size: 10pt; font-weight: 800; color: #991b1b; }}
    .badge {{ background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; padding: 2px 7px; border-radius: 3px; font-weight: 700; font-size: 6.8pt; }}
    .meta {{ background: #f8fafc; border: 1px solid #cbd5e1; padding: 4px 7px; margin-bottom: 5px; font-size: 6.8pt; border-radius: 3px; }}
    h2 {{ font-size: 7.4pt; color: #0f172a; border-left: 3px solid #0284c7; padding-left: 5px; margin: 5.5px 0 2.5px 0; text-transform: uppercase; }}
    table {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 6.55pt; }}
    th {{ background: #0f172a; color: #fff; padding: 2.4px 4px; text-align: left; }}
    td {{ padding: 2.2px 4px; border-bottom: 1px solid #cbd5e1; vertical-align: top; }}
    tr.subrow td {{ background: #e2e8f0; border-top: 1px solid #94a3b8; font-weight: 700; }}
    tr.totrow td {{ background: #e0f2fe; border-top: 1.5px solid #0284c7; font-weight: 800; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .green {{ color: #15803d; font-weight: 700; }}
    .risks {{ background: #fffbeb; border: 1px solid #fde68a; border-left: 3.5px solid #d97706; padding: 6px 8px; font-size: 7pt; line-height: 1.3; border-radius: 3px; margin-top: 6px; page-break-before: always; break-inside: avoid; }}
    .risks ul {{ margin: 3px 0 0 14px; padding: 0; }}
    .risks li {{ margin-bottom: 3.5px; }}
    .prov {{ background: #f0f9ff; border: 1px solid #bae6fd; border-left: 3.5px solid #0284c7; padding: 6px 8px; font-size: 7pt; line-height: 1.3; border-radius: 3px; margin-top: 6px; break-inside: avoid; }}
    .prov ul {{ margin: 3px 0 0 14px; padding: 0; }}
    .prov li {{ margin-bottom: 3px; }}
  </style>
</head>
<body>
  <div class="header">
    <div>
      <div class="title">ESTUDIO TÉCNICO INTERNO, AUDITORÍA PROVEEDOR Y ESCANDALLO — {p['codigo']}</div>
      <div style="font-size:6.8pt;color:#475569;">Cliente: {c['nombre_fiscal']} · Fecha: {p['fecha']} · Base aluminio: Maderesa {ref['oferta_num']} ({ref['fecha']} · {eur(ref['base_imponible_ofertada'])})</div>
    </div>
    <div class="badge">USO INTERNO ALUFAC / DIXIS — NO ENVIAR AL CLIENTE</div>
  </div>

  <div class="meta">
    <strong>Conciliación Maderesa (Rev. 5 · Puertas h=2,00 m · +10% comercial · 80 ml celosía · Gris Antracita Texturizado RAL 7016):</strong> Base oferta 2.026/OFM/4.548 (69,85 ml) = <strong>{eur(ref['base_imponible_ofertada'])}</strong> ·
    <strong>Aluminio actualizado (80 ml + puertas):</strong> <strong>15.158,30 €</strong> (ampliación 80 ml/68 postes + ajuste puertas + <span style="color:#b45309;font-weight:700;">+35%</span> material puertas) ·
    <strong>Celosía venta:</strong> 258,50 €/ml (+10% s/235 €) · <strong>MO:</strong> Taller 35 €/h ({num_es(tot_e['horas_taller'],0)} h) · Montaje 40 €/h ({num_es(tot_e['horas_montaje'],0)} h) = {num_es(tot_e['horas_totales'],0)} h.
  </div>

  <h2>1. Materiales, Herrajes Inox, Motorización, Pestillos Eléctricos y Logística</h2>
  <table>
    <thead>
      <tr>
        <th class="center" style="width:5.5%">Part.</th>
        <th>Concepto</th>
        <th class="center" style="width:6%">Ud.</th>
        <th class="right" style="width:7%">Cant.</th>
        <th class="right" style="width:11%">Coste Ud.</th>
        <th class="right" style="width:11.5%">Total (€)</th>
      </tr>
    </thead>
    <tbody>
      {mat_rows}
      <tr class="subrow">
        <td colspan="5" class="right">SUBTOTAL MATERIALES, HERRAJES, AUTOMATISMOS Y LOGÍSTICA:</td>
        <td class="right">{eur(tot_e['coste_materiales_logistica'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>2. Mano de Obra de Taller, Montaje en Obra y Puesta en Marcha Automatismos</h2>
  <table>
    <thead>
      <tr>
        <th class="center" style="width:5.5%">Part.</th>
        <th>Descripción de Trabajos</th>
        <th class="center" style="width:9%">Tipo</th>
        <th class="right" style="width:8%">Horas</th>
        <th class="right" style="width:10%">Tarifa</th>
        <th class="right" style="width:11.5%">Total (€)</th>
      </tr>
    </thead>
    <tbody>
      {mo_rows}
      <tr class="subrow">
        <td colspan="3" class="right">SUBTOTAL MANO DE OBRA ({num_es(tot_e['horas_taller'],0)} h Taller + {num_es(tot_e['horas_montaje'],0)} h Montaje):</td>
        <td class="right">{num_es(tot_e['horas_totales'],0)} h</td>
        <td></td>
        <td class="right">{eur(tot_e['coste_mo_total'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>3. Rentabilidad y Margen Comercial por Partida (Base Imponible sin IVA)</h2>
  <table>
    <thead>
      <tr>
        <th class="center" style="width:4.5%">Nº</th>
        <th>Partida Comercial</th>
        <th class="right" style="width:9%">Medición</th>
        <th class="right" style="width:11.5%">Coste Directo</th>
        <th class="right" style="width:11.5%">Precio Venta</th>
        <th class="right" style="width:11%">Beneficio</th>
        <th class="right" style="width:8.5%">Margen</th>
      </tr>
    </thead>
    <tbody>
      {rent_rows}
      <tr class="totrow">
        <td colspan="3" class="right">TOTAL PROYECTO (SIN IVA · +21% IVA = {eur(DATA['totales_economicos']['total_presupuesto'])}):</td>
        <td class="right">{eur(tot_e['coste_directo_total'])}</td>
        <td class="right">{eur(tot_e['precio_venta_total'])}</td>
        <td class="right green">{eur(tot_e['margen_bruto_euros'])}</td>
        <td class="right green">{num_es(tot_e['margen_bruto_porcentaje'])}%</td>
      </tr>
    </tbody>
  </table>

  <div class="risks">
    <strong>ALERTAS CRÍTICAS, AUDITORÍA OFERTA MADERESA Y RIESGOS TÉCNICOS (REVISAR ANTES DE PEDIDO):</strong>
    <ul>{alerts_html}</ul>
  </div>

  <div class="prov">
    <strong>PROVEEDORES Y VALIDACIONES PENDIENTES ANTES DE FABRICACIÓN:</strong>
    <ul>{prov_html}</ul>
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-interno-tecnico.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Interno guardado: {html_path}")
    return html_path


def render_pdf(html_path, pdf_name):
    pdf_path = os.path.join(BASE_DIR, pdf_name)
    file_url = "file:///" + html_path.replace("\\", "/")
    cmd = [
        CHROME_PATH,
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--print-to-pdf-no-header",
        f"--print-to-pdf={pdf_path}",
        file_url,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError(f"Error generando PDF {pdf_name}: {res.stderr}")
    print(f"[OK] PDF generado: {pdf_path} ({os.path.getsize(pdf_path)} bytes)")
    return pdf_path


if __name__ == "__main__":
    create_excel()
    h_cli = create_cliente_html()
    h_int = create_interno_html()
    render_pdf(h_cli, "presupuesto-cliente.pdf")
    render_pdf(h_int, "presupuesto-interno-tecnico.pdf")
    print("[FIN] Todos los documentos de P-2026-0072 generados correctamente.")
