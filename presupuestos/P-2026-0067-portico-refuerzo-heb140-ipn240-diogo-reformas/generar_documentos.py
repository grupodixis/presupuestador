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
EXCEL_FILENAME = "Presupuesto_P2026_0067_Portico_Refuerzo_HEB140_IPN240_Diogo_Reformas.xlsx"


def eur(val):
    return f"{val:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def num_es(val, dec=2):
    fmt = f"{{:,.{dec}f}}"
    return fmt.format(val).replace(",", "X").replace(".", ",").replace("X", ".")


# -------------------------------------------------------------------------
# GENERACIÓN DE EXCEL CON FÓRMULAS ACTIVAS
# -------------------------------------------------------------------------
def create_excel():
    wb = Workbook()

    NAVY = "0F172A"
    GOLD = "B45309"
    SLATE_LIGHT = "F8FAFC"
    SUBHEADER_FILL = "E2E8F0"
    TOTAL_FILL = "FEF3C7"
    GREEN_LIGHT = "DCFCE7"
    GREEN_DARK = "15803D"

    fill_header = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    fill_sub = PatternFill(start_color=SUBHEADER_FILL, end_color=SUBHEADER_FILL, fill_type="solid")
    fill_alt = PatternFill(start_color=SLATE_LIGHT, end_color=SLATE_LIGHT, fill_type="solid")
    fill_tot = PatternFill(start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid")
    fill_green = PatternFill(start_color=GREEN_LIGHT, end_color=GREEN_LIGHT, fill_type="solid")

    font_title = Font(name="Segoe UI", size=13, bold=True, color=NAVY)
    font_sub = Font(name="Segoe UI", size=9.5, bold=True, color=GOLD)
    font_header = Font(name="Segoe UI", size=9.5, bold=True, color="FFFFFF")
    font_sec = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    font_bold = Font(name="Segoe UI", size=9, bold=True, color="000000")
    font_reg = Font(name="Segoe UI", size=8.5, color="1E293B")
    font_tot = Font(name="Segoe UI", size=10, bold=True, color=NAVY)
    font_tot_gold = Font(name="Segoe UI", size=10.5, bold=True, color=GOLD)
    font_green = Font(name="Segoe UI", size=9, bold=True, color=GREEN_DARK)

    border_thin = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )
    border_total = Border(
        top=Side(style="thin", color=NAVY),
        bottom=Side(style="double", color=NAVY)
    )

    p = DATA["proyecto"]
    c = DATA["cliente"]

    # -------------------------------------------------------------
    # HOJA 1: PRESUPUESTO CLIENTE
    # -------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "Presupuesto Cliente"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "HAM ESTRUCTURAS METÁLICAS MENORCA"
    ws1["A1"].font = font_title
    ws1["A2"] = "DIXIS RECURSOS Y SOLUCIONES S.L. · CIF: B57825432 · Av. Circunval·lació 11, Sant Lluís (Menorca)"
    ws1["A2"].font = font_sub

    ws1["A4"] = f"PRESUPUESTO: {p['codigo']} — {p['referencia']}"
    ws1["A4"].font = font_sec

    meta_rows = [
        ("Cliente Fiscal:", f"{c['nombre_fiscal']} ({c['nombre_comercial']}) · NIE: {c['nif']}", "Fecha:", p["fecha"]),
        ("Domicilio:", f"{c['domicilio']}, {c['codigo_postal']} (Menorca)", "Validez:", f"{p['validez_dias']} días naturales"),
        ("Alcance Técnico:", "Pórtico refuerzo obra: 2×HEB 140 (2,5 m) + 2×IPN 240 (5,0 m) + placas", "Plazo Entrega:", p["plazo_entrega"]),
        ("Tratamiento:", "Limpieza St 3 + Imprimación epoxi 2C taller (sin horno, norma HAM)", "Forma de Pago:", p["forma_pago"])
    ]

    curr_row = 6
    for lbl1, val1, lbl2, val2 in meta_rows:
        ws1[f"A{curr_row}"] = lbl1
        ws1[f"A{curr_row}"].font = font_bold
        ws1[f"A{curr_row}"].fill = fill_sub
        ws1[f"B{curr_row}"] = val1
        ws1[f"B{curr_row}"].font = font_reg
        ws1.merge_cells(f"B{curr_row}:D{curr_row}")

        ws1[f"E{curr_row}"] = lbl2
        ws1[f"E{curr_row}"].font = font_bold
        ws1[f"E{curr_row}"].fill = fill_sub
        ws1[f"F{curr_row}"] = val2
        ws1[f"F{curr_row}"].font = font_reg
        ws1.merge_cells(f"F{curr_row}:G{curr_row}")

        for col_idx in range(1, 8):
            ws1.cell(row=curr_row, column=col_idx).border = border_thin
        curr_row += 1

    curr_row += 1

    headers_ws1 = ["Nº", "Código", "Concepto y Descripción Técnica", "Ud.", "Cantidad", "Precio Unit. (€)", "Importe (€)"]
    for idx, h in enumerate(headers_ws1, 1):
        cell = ws1.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 2, 4] else "left" if idx == 3 else "right", vertical="center")
    ws1.row_dimensions[curr_row].height = 22

    curr_row += 1
    start_items_row = curr_row
    row_by_code = {}

    for item in DATA["partidas_cliente"]:
        r = curr_row
        row_by_code[item["codigo_partida"]] = r
        ws1[f"A{r}"] = item["num"]
        ws1[f"A{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws1[f"A{r}"].font = font_bold

        ws1[f"B{r}"] = item["codigo_partida"]
        ws1[f"B{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws1[f"B{r}"].font = font_sub

        ws1[f"C{r}"] = f"{item['concepto']}\n{item['descripcion']}"
        ws1[f"C{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws1[f"C{r}"].font = font_reg

        ws1[f"D{r}"] = item["unidad"]
        ws1[f"D{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws1[f"D{r}"].font = font_reg

        ws1[f"E{r}"] = item["cantidad"]
        ws1[f"E{r}"].alignment = Alignment(horizontal="right", vertical="top")
        ws1[f"E{r}"].number_format = "#,##0.00"
        ws1[f"E{r}"].font = font_reg

        ws1[f"F{r}"] = item["precio_unitario"]
        ws1[f"F{r}"].alignment = Alignment(horizontal="right", vertical="top")
        ws1[f"F{r}"].number_format = "#,##0.00 €"
        ws1[f"F{r}"].font = font_reg

        ws1[f"G{r}"] = f"=ROUND(E{r}*F{r}, 2)"
        ws1[f"G{r}"].alignment = Alignment(horizontal="right", vertical="top")
        ws1[f"G{r}"].number_format = "#,##0.00 €"
        ws1[f"G{r}"].font = font_bold

        for col_idx in range(1, 8):
            cell = ws1.cell(row=r, column=col_idx)
            cell.border = border_thin
            if r % 2 == 0:
                cell.fill = fill_alt

        ws1.row_dimensions[r].height = 82 if item["num"] in ["01", "02", "04"] else 46
        curr_row += 1

    end_items_row = curr_row - 1

    # Totales Llave en Mano
    curr_row += 1
    r_sub = curr_row
    ws1[f"E{r_sub}"] = "BASE IMPONIBLE (LLAVE EN MANO):"
    ws1[f"E{r_sub}"].font = font_tot
    ws1[f"E{r_sub}"].alignment = Alignment(horizontal="right")
    ws1.merge_cells(f"E{r_sub}:F{r_sub}")
    ws1[f"G{r_sub}"] = f"=SUM(G{start_items_row}:G{end_items_row})"
    ws1[f"G{r_sub}"].font = font_tot
    ws1[f"G{r_sub}"].number_format = "#,##0.00 €"
    ws1[f"G{r_sub}"].border = border_thin

    curr_row += 1
    r_iva = curr_row
    ws1[f"E{r_iva}"] = "I.V.A. (21%):"
    ws1[f"E{r_iva}"].font = font_bold
    ws1[f"E{r_iva}"].alignment = Alignment(horizontal="right")
    ws1.merge_cells(f"E{r_iva}:F{r_iva}")
    ws1[f"G{r_iva}"] = f"=ROUND(G{r_sub}*0.21, 2)"
    ws1[f"G{r_iva}"].font = font_bold
    ws1[f"G{r_iva}"].number_format = "#,##0.00 €"
    ws1[f"G{r_iva}"].border = border_thin

    curr_row += 1
    r_tot = curr_row
    ws1[f"E{r_tot}"] = "TOTAL PRESUPUESTO (I.V.A. INC.):"
    ws1[f"E{r_tot}"].font = font_tot_gold
    ws1[f"E{r_tot}"].alignment = Alignment(horizontal="right")
    ws1.merge_cells(f"E{r_tot}:F{r_tot}")
    ws1[f"G{r_tot}"] = f"=G{r_sub}+G{r_iva}"
    ws1[f"G{r_tot}"].font = font_tot_gold
    ws1[f"G{r_tot}"].fill = fill_tot
    ws1[f"G{r_tot}"].number_format = "#,##0.00 €"
    ws1[f"G{r_tot}"].border = border_total

    # Tabla resumen de modalidades de contratación con fórmulas vivas
    curr_row += 2
    ws1[f"A{curr_row}"] = "RESUMEN DE MODALIDADES DE CONTRATACIÓN (A ELECCIÓN DE DIOGO REFORMAS):"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1

    opt_headers = ["Modalidad", "Partidas Incluidas", "Base Imponible (€)", "I.V.A. 21% (€)", "Total IVA Inc. (€)"]
    ws1.merge_cells(f"A{curr_row}:C{curr_row}")
    ws1[f"A{curr_row}"] = opt_headers[0]
    ws1[f"D{curr_row}"] = opt_headers[1]
    ws1[f"E{curr_row}"] = opt_headers[2]
    ws1[f"F{curr_row}"] = opt_headers[3]
    ws1[f"G{curr_row}"] = opt_headers[4]
    for col_idx in range(1, 8):
        cell = ws1.cell(row=curr_row, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if col_idx == 4 else "right" if col_idx >= 5 else "left")
    curr_row += 1

    r01 = row_by_code["PORT-HEB140"]
    r02 = row_by_code["PORT-2IPN240"]
    r03 = row_by_code["PORT-TRANS"]
    r04 = row_by_code["PORT-MONT"]

    opt_formulas = [
        ("Opción A — Solo fabricación en taller (recogida en Sant Lluís)", "01 + 02", f"=G{r01}+G{r02}", False),
        ("Opción B — Fabricación + Transporte a pie de obra en Menorca", "01 + 02 + 03", f"=G{r01}+G{r02}+G{r03}", False),
        ("Opción C — Completo llave en mano (Fabricación + Transporte + Montaje/Unión)", "01 + 02 + 03 + 04", f"=G{r01}+G{r02}+G{r03}+G{r04}", True)
    ]

    r_opt_b = None
    for idx_opt, (lbl, incl, f_base, is_hl) in enumerate(opt_formulas):
        r = curr_row
        if idx_opt == 1:
            r_opt_b = r
        ws1.merge_cells(f"A{r}:C{r}")
        ws1[f"A{r}"] = lbl
        ws1[f"A{r}"].font = font_bold if is_hl else font_reg
        ws1[f"D{r}"] = incl
        ws1[f"D{r}"].alignment = Alignment(horizontal="center")
        ws1[f"D{r}"].font = font_reg
        ws1[f"E{r}"] = f_base
        ws1[f"E{r}"].number_format = "#,##0.00 €"
        ws1[f"E{r}"].alignment = Alignment(horizontal="right")
        ws1[f"E{r}"].font = font_bold if is_hl else font_reg
        ws1[f"F{r}"] = f"=ROUND(E{r}*0.21, 2)"
        ws1[f"F{r}"].number_format = "#,##0.00 €"
        ws1[f"F{r}"].alignment = Alignment(horizontal="right")
        ws1[f"F{r}"].font = font_reg
        ws1[f"G{r}"] = f"=E{r}+F{r}"
        ws1[f"G{r}"].number_format = "#,##0.00 €"
        ws1[f"G{r}"].alignment = Alignment(horizontal="right")
        ws1[f"G{r}"].font = font_tot_gold if is_hl else font_bold

        for col_idx in range(1, 8):
            cell = ws1.cell(row=r, column=col_idx)
            cell.border = border_thin
            if is_hl:
                cell.fill = fill_tot
            elif r % 2 == 0:
                cell.fill = fill_alt
        curr_row += 1

    # Condiciones
    curr_row += 2
    ws1[f"A{curr_row}"] = "CONDICIONES TÉCNICAS, EXCLUSIONES Y OBSERVACIONES:"
    ws1[f"A{curr_row}"].font = font_bold
    curr_row += 1
    cond_texts = [
        "1. Acero estructural laminado en caliente S275JR según UNE-EN 10025-2. Fabricación según UNE-EN 1090-2 (EXC2).",
        "2. Tratamiento HAM (sin horno): Limpieza mecánica St 3 + imprimación epoxi fosfatante bicomponente en taller (+ retoque rico en zinc in situ si se suelda).",
        "3. Placas base a suelo 250×250×15 mm con 4 garras corrugadas Ø16 mm para amurar (o taladradas Ø18 mm para anclaje químico, a confirmar antes de fabricación).",
        "4. Placas superiores 260×220×15 mm taladradas para atornillado M16 cal. 8.8 con arandelas en cuña DIN 434, y preparadas también para soldadura en obra.",
        "5. Exclusiones: Cálculo estructural / proyecto visado, apuntalamientos/apeos provisionales, demoliciones, zapatas/dados de hormigón, amurado de albañilería, retacado superior con mortero sin retracción y medios de grúa externa o acarreo en altura.",
        "6. Condiciones comerciales: Validez 30 días naturales · Forma de pago 100% a la aceptación del presupuesto · Plazo estimado: 5-7 días laborables."
    ]
    for txt in cond_texts:
        ws1[f"A{curr_row}"] = txt
        ws1[f"A{curr_row}"].font = font_reg
        curr_row += 1

    col_widths_ws1 = {1: 6, 2: 15, 3: 58, 4: 13, 5: 15, 6: 16, 7: 17}
    for c_idx, w in col_widths_ws1.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 2: ESCANDALLO INTERNO Y COSTES
    # -------------------------------------------------------------
    ws2 = wb.create_sheet(title="Escandallo Interno")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = "ESTUDIO TÉCNICO INTERNO Y ESCANDALLO DE COSTES"
    ws2["A1"].font = font_title
    ws2["A2"] = f"PROYECTO: {p['codigo']} · {p['referencia']} · {c['nombre_fiscal']} (USO INTERNO)"
    ws2["A2"].font = font_sub

    ws2["A4"] = "1. COSTES DIRECTOS DE MATERIALES, TORNILLERÍA, ACABADO Y LOGÍSTICA"
    ws2["A4"].font = font_sec

    headers_mat = ["Concepto Material / Suministro / Logística", "Ud.", "Cantidad", "Coste Unit. (€)", "Coste Total (€)"]
    for idx, h in enumerate(headers_mat, 1):
        cell = ws2.cell(row=5, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx == 2 else "right" if idx >= 3 else "left")

    curr_row = 6
    start_mat_row = curr_row
    for m in DATA["escandallo_interno"]["resumen_materiales"]:
        r = curr_row
        ws2[f"A{r}"] = m["concepto"]
        ws2[f"A{r}"].font = font_reg
        ws2[f"B{r}"] = m["unidad"]
        ws2[f"B{r}"].alignment = Alignment(horizontal="center")
        ws2[f"B{r}"].font = font_reg
        ws2[f"C{r}"] = m["cantidad"]
        ws2[f"C{r}"].alignment = Alignment(horizontal="right")
        ws2[f"C{r}"].number_format = "#,##0.00"
        ws2[f"C{r}"].font = font_reg
        ws2[f"D{r}"] = m["coste_unitario"]
        ws2[f"D{r}"].alignment = Alignment(horizontal="right")
        ws2[f"D{r}"].number_format = "#,##0.00 €"
        ws2[f"D{r}"].font = font_reg
        ws2[f"E{r}"] = f"=ROUND(C{r}*D{r}, 2)"
        ws2[f"E{r}"].alignment = Alignment(horizontal="right")
        ws2[f"E{r}"].number_format = "#,##0.00 €"
        ws2[f"E{r}"].font = font_bold

        for c_idx in range(1, 6):
            ws2.cell(row=r, column=c_idx).border = border_thin
            if r % 2 == 0:
                ws2.cell(row=r, column=c_idx).fill = fill_alt
        curr_row += 1

    end_mat_row = curr_row - 1
    r_tot_mat = curr_row
    ws2[f"D{r_tot_mat}"] = "SUBTOTAL MATERIALES Y LOGÍSTICA:"
    ws2[f"D{r_tot_mat}"].font = font_bold
    ws2[f"D{r_tot_mat}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_tot_mat}"] = f"=SUM(E{start_mat_row}:E{end_mat_row})"
    ws2[f"E{r_tot_mat}"].font = font_bold
    ws2[f"E{r_tot_mat}"].number_format = "#,##0.00 €"
    ws2[f"E{r_tot_mat}"].border = border_thin
    ws2[f"E{r_tot_mat}"].fill = fill_sub

    # Sección 2: Mano de Obra
    curr_row += 2
    ws2[f"A{curr_row}"] = "2. MANO DE OBRA DIRECTA (TALLER + MONTAJE EN OBRA · TARIFA 30,00 €/h)"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    headers_mo = ["Operación / Categoría", "Ud.", "Horas", "Tarifa (€/h)", "Coste Total (€)"]
    for idx, h in enumerate(headers_mo, 1):
        cell = ws2.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx == 2 else "right" if idx >= 3 else "left")

    curr_row += 1
    start_mo_row = curr_row
    for mo in DATA["escandallo_interno"]["resumen_mano_obra"]:
        r = curr_row
        ws2[f"A{r}"] = mo["concepto"]
        ws2[f"A{r}"].font = font_reg
        ws2[f"B{r}"] = "h"
        ws2[f"B{r}"].alignment = Alignment(horizontal="center")
        ws2[f"B{r}"].font = font_reg
        ws2[f"C{r}"] = mo["horas"]
        ws2[f"C{r}"].alignment = Alignment(horizontal="right")
        ws2[f"C{r}"].number_format = "#,##0.00"
        ws2[f"C{r}"].font = font_reg
        ws2[f"D{r}"] = mo["tarifa_hora"]
        ws2[f"D{r}"].alignment = Alignment(horizontal="right")
        ws2[f"D{r}"].number_format = "#,##0.00 €"
        ws2[f"D{r}"].font = font_reg
        ws2[f"E{r}"] = f"=ROUND(C{r}*D{r}, 2)"
        ws2[f"E{r}"].alignment = Alignment(horizontal="right")
        ws2[f"E{r}"].number_format = "#,##0.00 €"
        ws2[f"E{r}"].font = font_bold

        for c_idx in range(1, 6):
            ws2.cell(row=r, column=c_idx).border = border_thin
            if r % 2 == 0:
                ws2.cell(row=r, column=c_idx).fill = fill_alt
        curr_row += 1

    end_mo_row = curr_row - 1
    r_tot_mo = curr_row
    ws2[f"C{r_tot_mo}"] = f"=SUM(C{start_mo_row}:C{end_mo_row})"
    ws2[f"C{r_tot_mo}"].font = font_bold
    ws2[f"C{r_tot_mo}"].alignment = Alignment(horizontal="right")
    ws2[f"C{r_tot_mo}"].number_format = "#,##0.00"
    ws2[f"D{r_tot_mo}"] = "SUBTOTAL MANO DE OBRA:"
    ws2[f"D{r_tot_mo}"].font = font_bold
    ws2[f"D{r_tot_mo}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_tot_mo}"] = f"=SUM(E{start_mo_row}:E{end_mo_row})"
    ws2[f"E{r_tot_mo}"].font = font_bold
    ws2[f"E{r_tot_mo}"].number_format = "#,##0.00 €"
    ws2[f"E{r_tot_mo}"].border = border_thin
    ws2[f"E{r_tot_mo}"].fill = fill_sub

    # Sección 3: Rentabilidad (Llave en mano + Sin montaje)
    curr_row += 2
    ws2[f"A{curr_row}"] = "3. RENTABILIDAD Y MÁRGENES COMERCIALES"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    r_c_dir = curr_row
    ws2[f"D{r_c_dir}"] = "COSTE DIRECTO TOTAL (CON MONTAJE):"
    ws2[f"D{r_c_dir}"].font = font_bold
    ws2[f"D{r_c_dir}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_c_dir}"] = f"=E{r_tot_mat}+E{r_tot_mo}"
    ws2[f"E{r_c_dir}"].font = font_bold
    ws2[f"E{r_c_dir}"].number_format = "#,##0.00 €"
    ws2[f"E{r_c_dir}"].border = border_thin
    curr_row += 1

    r_p_vta = curr_row
    ws2[f"D{r_p_vta}"] = "PRECIO VENTA BASE (OPCIÓN C LLAVE EN MANO):"
    ws2[f"D{r_p_vta}"].font = font_bold
    ws2[f"D{r_p_vta}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_p_vta}"] = f"='Presupuesto Cliente'!G{r_sub}"
    ws2[f"E{r_p_vta}"].font = font_bold
    ws2[f"E{r_p_vta}"].number_format = "#,##0.00 €"
    ws2[f"E{r_p_vta}"].border = border_thin
    curr_row += 1

    r_b_bru = curr_row
    ws2[f"D{r_b_bru}"] = "BENEFICIO BRUTO LLAVE EN MANO (€):"
    ws2[f"D{r_b_bru}"].font = font_tot_gold
    ws2[f"D{r_b_bru}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_b_bru}"] = f"=E{r_p_vta}-E{r_c_dir}"
    ws2[f"E{r_b_bru}"].font = font_tot_gold
    ws2[f"E{r_b_bru}"].fill = fill_tot
    ws2[f"E{r_b_bru}"].number_format = "#,##0.00 €"
    ws2[f"E{r_b_bru}"].border = border_thin
    curr_row += 1

    r_m_pct = curr_row
    ws2[f"D{r_m_pct}"] = "MARGEN BRUTO S/ VENTA LLAVE EN MANO (%):"
    ws2[f"D{r_m_pct}"].font = font_green
    ws2[f"D{r_m_pct}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_m_pct}"] = f"=E{r_b_bru}/E{r_p_vta}"
    ws2[f"E{r_m_pct}"].font = font_green
    ws2[f"E{r_m_pct}"].fill = fill_green
    ws2[f"E{r_m_pct}"].number_format = "0.00%"
    ws2[f"E{r_m_pct}"].border = border_total
    curr_row += 2

    # Rentabilidad Opción B (Sin montaje)
    r_c_sin = curr_row
    ws2[f"D{r_c_sin}"] = "COSTE DIRECTO SIN MONTAJE (OPCIÓN B):"
    ws2[f"D{r_c_sin}"].font = font_bold
    ws2[f"D{r_c_sin}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_c_sin}"] = f"=E{r_c_dir}-E{end_mat_row}-E{end_mo_row}"
    ws2[f"E{r_c_sin}"].font = font_bold
    ws2[f"E{r_c_sin}"].number_format = "#,##0.00 €"
    ws2[f"E{r_c_sin}"].border = border_thin
    curr_row += 1

    r_v_sin = curr_row
    ws2[f"D{r_v_sin}"] = "PRECIO VENTA BASE SIN MONTAJE (OPCIÓN B):"
    ws2[f"D{r_v_sin}"].font = font_bold
    ws2[f"D{r_v_sin}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_v_sin}"] = f"='Presupuesto Cliente'!E{r_opt_b}"
    ws2[f"E{r_v_sin}"].font = font_bold
    ws2[f"E{r_v_sin}"].number_format = "#,##0.00 €"
    ws2[f"E{r_v_sin}"].border = border_thin
    curr_row += 1

    r_m_sin = curr_row
    ws2[f"D{r_m_sin}"] = "MARGEN BRUTO S/ VENTA SIN MONTAJE (%):"
    ws2[f"D{r_m_sin}"].font = font_green
    ws2[f"D{r_m_sin}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_m_sin}"] = f"=(E{r_v_sin}-E{r_c_sin})/E{r_v_sin}"
    ws2[f"E{r_m_sin}"].font = font_green
    ws2[f"E{r_m_sin}"].fill = fill_green
    ws2[f"E{r_m_sin}"].number_format = "0.00%"
    ws2[f"E{r_m_sin}"].border = border_total

    col_widths_ws2 = {1: 58, 2: 8, 3: 12, 4: 34, 5: 18}
    for c_idx, w in col_widths_ws2.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    excel_path = os.path.join(BASE_DIR, EXCEL_FILENAME)
    wb.save(excel_path)
    print(f"[OK] Excel guardado: {excel_path}")
    return excel_path


# -------------------------------------------------------------------------
# ESQUEMA SVG TÉCNICO DEL PÓRTICO
# -------------------------------------------------------------------------
def portico_svg():
    return """
    <svg viewBox="0 0 680 185" width="100%" height="94" xmlns="http://www.w3.org/2000/svg" style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:4px;">
      <!-- Cota superior 5,00 m -->
      <line x1="90" y1="22" x2="590" y2="22" stroke="#b45309" stroke-width="1.2"/>
      <line x1="90" y1="16" x2="90" y2="28" stroke="#b45309" stroke-width="1.2"/>
      <line x1="590" y1="16" x2="590" y2="28" stroke="#b45309" stroke-width="1.2"/>
      <text x="340" y="17" font-family="Segoe UI, Arial" font-size="10.5" font-weight="700" fill="#b45309" text-anchor="middle">L = 5,00 m · Dintel Doble 2×IPN 240 (362 kg) · Tornillería pasante M16 c/50 cm</text>

      <!-- Viga doble 2xIPN 240 -->
      <rect x="90" y="34" width="500" height="28" fill="#334155" stroke="#0f172a" stroke-width="1.5"/>
      <line x1="90" y1="39" x2="590" y2="39" stroke="#94a3b8" stroke-width="1"/>
      <line x1="90" y1="57" x2="590" y2="57" stroke="#94a3b8" stroke-width="1"/>
      <!-- Tornillos pasantes M16 cada 50 cm (10 uds) -->
      <g fill="#f59e0b" stroke="#0f172a" stroke-width="0.6">
        <circle cx="115" cy="48" r="2.7"/><circle cx="165" cy="48" r="2.7"/><circle cx="215" cy="48" r="2.7"/>
        <circle cx="265" cy="48" r="2.7"/><circle cx="315" cy="48" r="2.7"/><circle cx="365" cy="48" r="2.7"/>
        <circle cx="415" cy="48" r="2.7"/><circle cx="465" cy="48" r="2.7"/><circle cx="515" cy="48" r="2.7"/>
        <circle cx="565" cy="48" r="2.7"/>
      </g>

      <!-- Placas superiores cabeza pilar 260x220x15 -->
      <rect x="98" y="62" width="44" height="6" fill="#b45309" stroke="#0f172a" stroke-width="1"/>
      <rect x="538" y="62" width="44" height="6" fill="#b45309" stroke="#0f172a" stroke-width="1"/>

      <!-- Pilares HEB 140 (h = 2,50 m) -->
      <rect x="110" y="68" width="20" height="84" fill="#475569" stroke="#0f172a" stroke-width="1.5"/>
      <line x1="120" y1="68" x2="120" y2="152" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="3,2"/>
      <rect x="550" y="68" width="20" height="84" fill="#475569" stroke="#0f172a" stroke-width="1.5"/>
      <line x1="560" y1="68" x2="560" y2="152" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="3,2"/>

      <!-- Placas base a suelo 250x250x15 + garras -->
      <rect x="96" y="152" width="48" height="7" fill="#b45309" stroke="#0f172a" stroke-width="1"/>
      <path d="M103,159 L103,173 L99,173 M137,159 L137,173 L141,173" fill="none" stroke="#0f172a" stroke-width="1.8"/>
      <rect x="536" y="152" width="48" height="7" fill="#b45309" stroke="#0f172a" stroke-width="1"/>
      <path d="M543,159 L543,173 L539,173 M577,159 L577,173 L581,173" fill="none" stroke="#0f172a" stroke-width="1.8"/>

      <!-- Cota altura 2,50 m -->
      <line x1="60" y1="68" x2="60" y2="152" stroke="#0f172a" stroke-width="1.2"/>
      <line x1="54" y1="68" x2="66" y2="68" stroke="#0f172a" stroke-width="1.2"/>
      <line x1="54" y1="152" x2="66" y2="152" stroke="#0f172a" stroke-width="1.2"/>
      <text x="48" y="114" font-family="Segoe UI, Arial" font-size="10" font-weight="700" fill="#0f172a" text-anchor="middle" transform="rotate(-90 48,114)">h = 2,50 m</text>

      <!-- Etiquetas centrales -->
      <text x="340" y="96" font-family="Segoe UI, Arial" font-size="9.5" font-weight="700" fill="#1e293b" text-anchor="middle">2 Pilares HEB 140 · h = 2,50 m (~170 kg)</text>
      <text x="340" y="112" font-family="Segoe UI, Arial" font-size="8.8" fill="#475569" text-anchor="middle">Placas cabeza 260×220×15 mm (atornillado M16 c/ cuña DIN 434 o soldadura in situ)</text>
      <text x="340" y="128" font-family="Segoe UI, Arial" font-size="8.8" fill="#475569" text-anchor="middle">Placas base a suelo 250×250×15 mm con 4 garras corrugadas Ø16 mm para amurar</text>
      <text x="340" y="144" font-family="Segoe UI, Arial" font-size="8.5" font-weight="600" fill="#15803d" text-anchor="middle">Acero S275JR · Peso total aprox. ~567 kg · Imprimación epoxi 2C taller (sin horno)</text>

      <!-- Línea de suelo -->
      <line x1="75" y1="159" x2="605" y2="159" stroke="#64748b" stroke-width="1.2" stroke-dasharray="6,3"/>
    </svg>
    """


# -------------------------------------------------------------------------
# GENERACIÓN DE HTML CLIENTE
# -------------------------------------------------------------------------
def create_cliente_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    t = DATA["totales_economicos"]

    items_html = ""
    for item in DATA["partidas_cliente"]:
        items_html += f"""
        <tr>
          <td class="center bold">{item['num']}</td>
          <td class="center code">{item['codigo_partida']}</td>
          <td>
            <strong>{item['concepto']}</strong>
            <span class="desc">{item['descripcion']}</span>
          </td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num_es(item['cantidad'])}</td>
          <td class="right">{eur(item['precio_unitario'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
        </tr>
        """

    opts_html = ""
    for idx, op in enumerate(DATA["modalidades_contratacion"]):
        cls = ' class="opt-hl"' if idx == 2 else ""
        opts_html += f"""
        <tr{cls}>
          <td><strong>{op['opcion']}</strong></td>
          <td class="center">{op['incluye']}</td>
          <td class="right">{eur(op['base_imponible'])}</td>
          <td class="right">{eur(op['iva'])}</td>
          <td class="right bold">{eur(op['total_iva_inc'])}</td>
        </tr>
        """

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Presupuesto {p['codigo']} — Pórtico de Refuerzo HEB 140 / 2x IPN 240 · {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 6.5mm 9.5mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.7pt; line-height: 1.22; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #0f172a; padding-bottom: 4px; margin-bottom: 5px; }}
    .brand-group {{ display: flex; align-items: center; gap: 9px; }}
    .logo {{ width: 35px; height: 35px; filter: brightness(0) saturate(100%); }}
    .subbrand {{ font-size: 7pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11.5pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 7pt; color: #475569; line-height: 1.2; }}
    h1 {{ font-size: 9.4pt; color: #0f172a; margin: 0 0 4px 0; font-weight: 800; text-transform: uppercase; }}
    .banner-def {{ background: #f0fdf4; border-left: 3.5px solid #16a34a; padding: 3.5px 7px; font-size: 7.3pt; margin-bottom: 5px; color: #166534; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 7.2pt; }}
    table.meta td {{ padding: 2px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 15%; color: #334155; }}
    .diagram-wrap {{ margin-bottom: 5px; }}
    table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; }}
    table.items th {{ background: #0f172a; color: #fff; padding: 3.5px 5px; font-size: 7.4pt; text-align: left; }}
    table.items td {{ padding: 3px 5px; border-bottom: 1px solid #cbd5e1; vertical-align: top; font-size: 7.2pt; }}
    .desc {{ font-size: 6.7pt; color: #475569; margin-top: 1.5px; line-height: 1.18; display: block; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .code {{ font-family: monospace; font-size: 6.9pt; color: #b45309; font-weight: 600; white-space: nowrap; }}
    .summary-row {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; margin-bottom: 5px; }}
    .opts-box {{ flex: 1.65; }}
    .opts-box h3 {{ margin: 0 0 2.5px 0; font-size: 7.3pt; color: #0f172a; text-transform: uppercase; }}
    table.opts {{ width: 100%; border-collapse: collapse; font-size: 6.8pt; }}
    table.opts th {{ background: #334155; color: #fff; padding: 2.5px 4px; text-align: left; }}
    table.opts td {{ padding: 2.3px 4px; border: 1px solid #cbd5e1; }}
    table.opts tr.opt-hl td {{ background: #fef3c7; }}
    table.totals {{ width: 31%; border-collapse: collapse; margin-top: 12px; }}
    table.totals td {{ padding: 3px 6px; border: 1px solid #cbd5e1; font-size: 7.5pt; white-space: nowrap; }}
    table.totals .grand {{ background: #fef3c7; font-weight: 800; font-size: 8.6pt; color: #0f172a; }}
    .conds {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4.5px 7px; font-size: 6.7pt; line-height: 1.2; }}
    .conds h3 {{ margin: 0 0 2.5px 0; font-size: 7.2pt; color: #0f172a; text-transform: uppercase; letter-spacing: 0.04em; }}
    .conds-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }}
    .conds ul {{ margin: 1.5px 0 0 13px; padding: 0; }}
    .conds li {{ margin-bottom: 1px; }}
    .footer-note {{ margin-top: 4px; font-size: 6.5pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2.5px; }}
  </style>
</head>
<body>
  <div class="header">
    <div class="brand-group">
      <img src="logo-ham.svg" class="logo" alt="HAM">
      <div>
        <div class="subbrand">{e['razon_social']} · CIF {e['cif']}</div>
        <div class="brand">{e['marca_comercial']}</div>
      </div>
    </div>
    <div class="company-info">
      {e['domicilio']}<br>
      {e['codigo_postal']} {e['localidad']} ({e['provincia']})<br>
      Tel: {e['telefono']} · Móvil/WhatsApp: {e['movil']}<br>
      {e['email']} · {e['web']}
    </div>
  </div>

  <h1>PRESUPUESTO {p['codigo']} — PÓRTICO METÁLICO DE REFUERZO DE OBRA (2×HEB 140 + 2×IPN 240)</h1>
  <div class="banner-def">
    <strong>ALCANCE:</strong> Fabricación a medida, tratamiento anticorrosivo en taller, transporte a obra y montaje/unión opcional in situ de pórtico estructural de refuerzo compuesto por 2 pilares HEB 140 (h = 2,50 m · ~170 kg) con placas base para amurar y placas superiores de apoyo, y dintel doble 2×IPN 240 (L = 5,00 m · 362 kg) con tornillería pasante M16.
  </div>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente Fiscal</td>
      <td><strong>{c['nombre_fiscal']}</strong> ({c['nombre_comercial']}) · NIE: <strong>{c['nif']}</strong></td>
      <td class="lbl">Presupuesto Nº</td>
      <td><strong>{p['codigo']}</strong></td>
    </tr>
    <tr>
      <td class="lbl">Domicilio</td>
      <td>{c['domicilio']}, {c['codigo_postal']} (Menorca)</td>
      <td class="lbl">Referencia</td>
      <td><strong>{p['referencia']}</strong></td>
    </tr>
    <tr>
      <td class="lbl">Plazo Estimado</td>
      <td>{p['plazo_entrega']}</td>
      <td class="lbl">Fecha Emisión</td>
      <td>{p['fecha']}</td>
    </tr>
    <tr>
      <td class="lbl">Forma de Pago</td>
      <td>{p['forma_pago']}</td>
      <td class="lbl">Validez Oferta</td>
      <td>{p['validez_dias']} días naturales</td>
    </tr>
  </table>

  <div class="diagram-wrap">
    {portico_svg()}
  </div>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:4%">Nº</th>
        <th class="center" style="width:12%">Cód.</th>
        <th style="width:54%">Concepto y Descripción Técnica</th>
        <th class="center" style="width:5%">Ud.</th>
        <th class="right" style="width:6%">Cant.</th>
        <th class="right" style="width:9.5%">Precio (€)</th>
        <th class="right" style="width:9.5%">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {items_html}
    </tbody>
  </table>

  <div class="summary-row">
    <div class="opts-box">
      <h3>Modalidades de Contratación (a elección del cliente)</h3>
      <table class="opts">
        <thead>
          <tr>
            <th>Modalidad</th>
            <th class="center">Partidas</th>
            <th class="right">Base (€)</th>
            <th class="right">IVA 21%</th>
            <th class="right">Total (€)</th>
          </tr>
        </thead>
        <tbody>
          {opts_html}
        </tbody>
      </table>
    </div>
    <table class="totals">
      <tr>
        <td class="bold right">BASE IMPONIBLE:</td>
        <td class="right bold">{eur(t['base_imponible'])}</td>
      </tr>
      <tr>
        <td class="right">I.V.A. ({t['iva_porcentaje']}%):</td>
        <td class="right">{eur(t['iva_importe'])}</td>
      </tr>
      <tr class="grand">
        <td class="bold right">TOTAL LLAVE EN MANO:</td>
        <td class="bold right">{eur(t['total_presupuesto'])}</td>
      </tr>
    </table>
  </div>

  <div class="conds">
    <h3>Especificaciones Técnicas, Incluidos y Exclusiones</h3>
    <div class="conds-grid">
      <div>
        <strong>Incluye:</strong>
        <ul>
          <li>Acero estructural laminado en caliente S275JR según UNE-EN 10025-2 (fabricación EXC2).</li>
          <li>Placas base 250×250×15 mm con garras Ø16 para amurar (o taladros Ø18 para taco químico, a definir en confirmación) y placas superiores 260×220×15 mm.</li>
          <li>Tornillería estructural M16 cal. 8.8 completa (cosido cada 50 cm + arandelas en cuña DIN 434 para alas inclinadas IPN).</li>
          <li>Limpieza mecánica St 3 + imprimación epoxi fosfatante 2C en taller (sin horno, estándar HAM).</li>
        </ul>
      </div>
      <div>
        <strong>No incluye (Exclusiones):</strong>
        <ul>
          <li>Cálculo estructural, proyecto de ingeniería o dirección facultativa (dimensionado según datos de obra).</li>
          <li>Apuntalamientos/apeos provisionales, demoliciones, excavación de zapatas/dados, amurado de albañilería ni retacado superior con mortero sin retracción.</li>
          <li>Grúa externa, plataforma elevadora o acarreos especiales en plantas altas sin acceso despejado.</li>
          <li>Pintura de acabado exterior C4/C5-M (si el pórtico quedara visto a la intemperie en Menorca, solicitar suplemento poliuretano 2C).</li>
        </ul>
      </div>
    </div>
  </div>

  <div class="footer-note">
    Documento emitido por Dixis Recursos y Soluciones S.L. · HAM Estructuras Metálicas Menorca · CIF B57825432 · Inscrita en el R.M. de Menorca · Tel: {e['telefono']} · {e['web']}
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-cliente.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Cliente guardado: {html_path}")
    return html_path


# -------------------------------------------------------------------------
# GENERACIÓN DE HTML TÉCNICO INTERNO
# -------------------------------------------------------------------------
def create_interno_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    t = DATA["totales_economicos"]
    esc = DATA["escandallo_interno"]
    tot = esc["totales_escandallo"]

    mat_rows_html = ""
    for m in esc["resumen_materiales"]:
        mat_rows_html += f"""
        <tr>
          <td>{m['concepto']}</td>
          <td class="center">{m['unidad']}</td>
          <td class="right">{num_es(m['cantidad'])}</td>
          <td class="right">{eur(m['coste_unitario'])}</td>
          <td class="right bold">{eur(m['coste_total'])}</td>
        </tr>
        """

    mo_rows_html = ""
    for mo in esc["resumen_mano_obra"]:
        mo_rows_html += f"""
        <tr>
          <td>{mo['concepto']}</td>
          <td class="center">h</td>
          <td class="right">{num_es(mo['horas'])}</td>
          <td class="right">{eur(mo['tarifa_hora'])}</td>
          <td class="right bold">{eur(mo['coste_total'])}</td>
        </tr>
        """

    elems_html = ""
    for el in DATA["elementos"]:
        elems_html += f"""
        <tr>
          <td class="center bold">{el['id']}</td>
          <td>{el['descripcion']}</td>
          <td class="center bold">{el['tipo_perfil']}</td>
          <td class="right">{num_es(el['total_ml'])} ml</td>
          <td class="right">{num_es(el['peso_total_kg'])} kg</td>
          <td class="right">{num_es(el['superficie_m2'])} m²</td>
          <td>{el['detalle_mecanizado']}</td>
          <td class="right bold">{eur(el['precio_venta'])}</td>
        </tr>
        """

    risks_html = "".join(f"<li>{r}</li>" for r in esc["supuestos_y_riesgos"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Estudio Técnico Interno {p['codigo']} — Pórtico HEB 140 / 2×IPN 240 ({c['nombre_fiscal']})</title>
  <style>
    @page {{ size: A4 portrait; margin: 7mm 10mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.6pt; line-height: 1.22; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #b45309; padding-bottom: 5px; margin-bottom: 5px; }}
    .brand-group {{ display: flex; align-items: center; gap: 9px; }}
    .logo {{ width: 34px; height: 34px; filter: brightness(0) saturate(100%); }}
    .subbrand {{ font-size: 7pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11.5pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 7pt; color: #475569; line-height: 1.2; }}
    h1 {{ font-size: 9.2pt; color: #b45309; margin: 0 0 4px 0; font-weight: 800; text-transform: uppercase; }}
    .badge-internal {{ background: #fef3c7; border: 1px solid #f59e0b; color: #92400e; font-size: 6.9pt; font-weight: 700; padding: 1.5px 6px; border-radius: 3px; display: inline-block; margin-bottom: 4px; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 7.2pt; }}
    table.meta td {{ padding: 2.5px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 15%; color: #334155; }}
    h2 {{ font-size: 8pt; color: #0f172a; margin: 5px 0 2.5px 0; text-transform: uppercase; border-bottom: 1px solid #cbd5e1; padding-bottom: 1.5px; }}
    table.data {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 6.9pt; }}
    table.data th {{ background: #0f172a; color: #fff; padding: 3px 4px; text-align: left; }}
    table.data td {{ padding: 2.3px 4px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .tot-row {{ background: #f1f5f9; font-weight: 700; }}
    .rent-box {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 6px; margin: 4px 0 6px 0; }}
    .rent-card {{ border: 1px solid #cbd5e1; border-radius: 4px; padding: 4.5px; text-align: center; background: #f8fafc; }}
    .rent-card.highlight {{ background: #fef3c7; border-color: #f59e0b; }}
    .rent-card.green {{ background: #f0fdf4; border-color: #16a34a; }}
    .rent-title {{ font-size: 6.4pt; text-transform: uppercase; color: #64748b; font-weight: 700; margin-bottom: 1.5px; }}
    .rent-val {{ font-size: 10pt; font-weight: 800; color: #0f172a; }}
    .rent-sub {{ font-size: 6.4pt; color: #475569; margin-top: 1px; }}
    .rent-val.green {{ color: #15803d; }}
    .rent-val.gold {{ color: #b45309; }}
    .risks {{ background: #fff7ed; border: 1px solid #fdba74; border-radius: 4px; padding: 5px 8px; font-size: 6.7pt; line-height: 1.22; }}
    .risks ul {{ margin: 2px 0 0 14px; padding: 0; }}
    .risks li {{ margin-bottom: 1.2px; }}
    .footer-note {{ margin-top: 4px; font-size: 6.4pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2.5px; }}
  </style>
</head>
<body>
  <div class="header">
    <div class="brand-group">
      <img src="logo-ham.svg" class="logo" alt="HAM">
      <div>
        <div class="subbrand">{e['razon_social']} · CIF {e['cif']}</div>
        <div class="brand">{e['marca_comercial']}</div>
      </div>
    </div>
    <div class="company-info">
      OFICINA TÉCNICA Y TALLER DE FABRICACIÓN<br>
      Sant Lluís · Menorca<br>
      Documento Confidencial de Uso Interno
    </div>
  </div>

  <span class="badge-internal">USO INTERNO / NO ENTREGAR AL CLIENTE · ESCANDALLO, MEDICIONES Y RIESGOS</span>
  <h1>ESTUDIO TÉCNICO INTERNO: {p['codigo']} — PÓRTICO DE REFUERZO (DIOGO REFORMAS)</h1>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente</td>
      <td><strong>{c['nombre_fiscal']}</strong> ({c['nombre_comercial']}) · NIE: {c['nif']} · {c['domicilio']}, {c['codigo_postal']}</td>
      <td class="lbl">Expediente</td>
      <td><strong>{p['codigo']}</strong> ({p['referencia']})</td>
    </tr>
    <tr>
      <td class="lbl">Peso Teórico</td>
      <td>530,5 kg perfiles (ref. cliente 532 kg) + 36,2 kg placas/cartelas = <strong>566,7 kg</strong></td>
      <td class="lbl">Ratio Venta</td>
      <td>4,62 €/kg fab. · 4,94 €/kg puesto obra · 6,32 €/kg llave en mano</td>
    </tr>
  </table>

  <h2>1. Medición Física y Despiece Estructural</h2>
  <table class="data">
    <thead>
      <tr>
        <th class="center">ID</th>
        <th>Elemento</th>
        <th class="center">Perfil</th>
        <th class="right">Total ml</th>
        <th class="right">Peso Neto</th>
        <th class="right">Sup. Pintura</th>
        <th>Mecanizados / Uniones</th>
        <th class="right">PVP Fab. (€)</th>
      </tr>
    </thead>
    <tbody>
      {elems_html}
      <tr class="tot-row">
        <td colspan="3" class="bold right">TOTALES FÍSICOS DEL PÓRTICO:</td>
        <td class="right bold">15,00 ml</td>
        <td class="right bold">566,70 kg</td>
        <td class="right bold">13,37 m²</td>
        <td>44 taladros Ø18 + 18 conj. M16 + 8 garras Ø16</td>
        <td class="right bold">{eur(2620.00)}</td>
      </tr>
    </tbody>
  </table>

  <h2>2. Costes Directos de Materiales, Tornillería, Acabado y Logística</h2>
  <table class="data">
    <thead>
      <tr>
        <th style="width:58%">Concepto Material / Suministro / Logística</th>
        <th class="center" style="width:7%">Ud.</th>
        <th class="right" style="width:11%">Cantidad</th>
        <th class="right" style="width:11%">Coste Ud.</th>
        <th class="right" style="width:13%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mat_rows_html}
      <tr class="tot-row">
        <td colspan="4" class="bold right">SUBTOTAL MATERIALES, CONSUMIBLES Y LOGÍSTICA:</td>
        <td class="right bold">{eur(tot['coste_materiales_y_logistica'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>3. Mano de Obra Directa (Taller 12,0 h + Montaje Obra 14,0 h = 26,0 h a 30,00 €/h)</h2>
  <table class="data">
    <thead>
      <tr>
        <th style="width:58%">Operación</th>
        <th class="center" style="width:7%">Ud.</th>
        <th class="right" style="width:11%">Horas</th>
        <th class="right" style="width:11%">Tarifa €/h</th>
        <th class="right" style="width:13%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mo_rows_html}
      <tr class="tot-row">
        <td colspan="2" class="bold right">TOTAL HORAS Y COSTE MO:</td>
        <td class="right bold">{num_es(tot['horas_totales'])} h</td>
        <td class="right bold">30,00 €/h</td>
        <td class="right bold">{eur(tot['coste_mano_obra_total'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>4. Rentabilidad y Comparativa de Escenarios</h2>
  <div class="rent-box">
    <div class="rent-card">
      <div class="rent-title">Coste Directo Total</div>
      <div class="rent-val">{eur(tot['coste_directo_total'])}</div>
      <div class="rent-sub">Sin montaje (Opc. B): {eur(tot['coste_directo_sin_montaje'])}</div>
    </div>
    <div class="rent-card">
      <div class="rent-title">Venta Base (Sin IVA)</div>
      <div class="rent-val">{eur(tot['precio_venta'])}</div>
      <div class="rent-sub">Sin montaje (Opc. B): {eur(tot['precio_venta_sin_montaje'])}</div>
    </div>
    <div class="rent-card highlight">
      <div class="rent-title">Beneficio Bruto</div>
      <div class="rent-val gold">+{eur(tot['margen_bruto_euros'])}</div>
      <div class="rent-sub">Opc. B: +{eur(tot['margen_bruto_sin_montaje_euros'])}</div>
    </div>
    <div class="rent-card green">
      <div class="rent-title">Margen s/ Venta</div>
      <div class="rent-val green">{tot['margen_bruto_porcentaje']:.2f} %</div>
      <div class="rent-sub">Opc. B: {tot['margen_bruto_sin_montaje_pct']:.2f} %</div>
    </div>
  </div>

  <div class="risks">
    <strong>5. Hipótesis Técnicas, Puntos de Confirmación con Diogo Reformas y Control de Riesgos:</strong>
    <ul>
      {risks_html}
    </ul>
  </div>

  <div class="footer-note">
    Estudio Técnico Confidencial · HAM Estructuras Metálicas Menorca · Generado automáticamente el {p['fecha']}
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-interno-tecnico.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Interno guardado: {html_path}")
    return html_path


# -------------------------------------------------------------------------
# GENERACIÓN DE PDF VIA CHROME HEADLESS
# -------------------------------------------------------------------------
def convert_html_to_pdf(html_path, pdf_path):
    cmd = [
        CHROME_PATH,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_path}",
        html_path
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode == 0:
        print(f"[OK] PDF generado: {pdf_path}")
    else:
        print(f"[ERROR] Error al generar PDF: {res.stderr}")


# -------------------------------------------------------------------------
# GENERACIÓN DE README.MD
# -------------------------------------------------------------------------
def create_readme():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    t = DATA["totales_economicos"]
    tot = DATA["escandallo_interno"]["totales_escandallo"]

    rows_cli = ""
    for item in DATA["partidas_cliente"]:
        rows_cli += f"| {item['num']} | `{item['codigo_partida']}` | {item['concepto']} | {num_es(item['cantidad'])} | {item['unidad']} | {eur(item['precio_unitario'])} | {eur(item['importe'])} |\n"

    rows_opt = ""
    for op in DATA["modalidades_contratacion"]:
        rows_opt += f"| {op['opcion']} | {op['incluye']} | {eur(op['base_imponible'])} | {eur(op['iva'])} | **{eur(op['total_iva_inc'])}** |\n"

    md = f"""# Presupuesto {p['codigo']} — {p['titulo']}

## Datos Generales
- **Código de Proyecto:** {p['codigo']}
- **Referencia:** {p['referencia']}
- **Cliente:** {c['nombre_fiscal']} ({c['nombre_comercial']}) · NIE: {c['nif']}
- **Domicilio:** {c['domicilio']}, {c['codigo_postal']} (Menorca)
- **Destino Obra:** {c['destino_obra']}
- **Fecha:** {p['fecha']}
- **Validez:** {p['validez_dias']} días naturales
- **Plazo de Entrega:** {p['plazo_entrega']}
- **Forma de Pago:** {p['forma_pago']}

---

## Alcance Técnico
Pórtico estructural de refuerzo de obra en acero laminado en caliente **S275JR** (UNE-EN 10025-2):
1. **2 Pilares HEB 140 (h = 2,50 ml · 5,00 ml totales · 168,5 kg teóricos / ~170 kg):** Con 2 placas base inferiores 250×250×15 mm provistas de 4 garras corrugadas Ø16 mm (L = 350 mm) para amurar (o taladros Ø18 mm para taco químico, a elección de obra) y 2 placas superiores de cabeza de pilar 260×220×15 mm con rigidizadores, preparadas para atornillado M16 o soldadura in situ.
2. **Dintel Doble 2×IPN 240 (L = 5,00 ml · 10,00 ml totales · 362,0 kg):** Taladrado pasante Ø18 mm cada 50 cm en alma (20 perforaciones) con 10 conjuntos de varilla/tornillo pasante M16×200 mm cal. 8.8 + 8 conjuntos estructurales M16×55 mm cal. 8.8 con arandelas en cuña DIN 434 para unión a cabeza de pilares (o preparado para soldadura in situ).
3. **Peso total acero estructural:** ~566,7 kg (530,5 kg perfiles + 36,2 kg placas y cartelas).
4. **Tratamiento superficial (Norma estricta HAM):** Limpieza mecánica St 3 + imprimación antioxidante epoxi fosfatante bicomponente en taller (**sin horno**). Retoque rico en zinc en uniones soldadas in situ.
5. **Transporte:** 1 viaje de ida en camión a pie de obra en Menorca con el pórtico despiezado.

---

## Resumen Económico para el Cliente

| Nº | Código | Concepto | Cant. | Ud. | Precio (€) | Importe (€) |
|:--:|:--:|---|:--:|:--:|---:|---:|
{rows_cli}| | | **SUBTOTAL NETO (Base Imponible — Llave en Mano):** | | | | **{eur(t['base_imponible'])}** |
| | | **I.V.A. (21%):** | | | | **{eur(t['iva_importe'])}** |
| | | **TOTAL PRESUPUESTO (I.V.A. Inc.):** | | | | **{eur(t['total_presupuesto'])}** |

### Modalidades de Contratación
| Modalidad | Partidas | Base Imponible | IVA 21% | Total IVA Inc. |
|---|:--:|---:|---:|---:|
{rows_opt}
---

## Escandallo Interno y Rentabilidad
- **Coste Directo Materiales, Tornillería y Logística:** {eur(tot['coste_materiales_y_logistica'])}
- **Coste Mano de Obra Taller (12,0 h a 30,00 €/h):** {eur(tot['coste_mano_obra_taller'])}
- **Coste Mano de Obra Montaje Obra (14,0 h a 30,00 €/h):** {eur(tot['coste_mano_obra_obra'])}
- **Coste Directo Total (Llave en mano):** **{eur(tot['coste_directo_total'])}** *(Sin montaje Opción B: {eur(tot['coste_directo_sin_montaje'])})*
- **Precio Venta Base (Llave en mano):** **{eur(tot['precio_venta'])}** *(Opción B: {eur(tot['precio_venta_sin_montaje'])})*
- **Beneficio Bruto:** **+{eur(tot['margen_bruto_euros'])}** *(Opción B: +{eur(tot['margen_bruto_sin_montaje_euros'])})*
- **Margen s/ Venta:** **{tot['margen_bruto_porcentaje']:.2f}%** *(Opción B: {tot['margen_bruto_sin_montaje_pct']:.2f}%)*

---

## Archivos del Expediente
- [{EXCEL_FILENAME}](file:///{os.path.join(BASE_DIR, EXCEL_FILENAME).replace('\\', '/')})
- [presupuesto-cliente.html](file:///{os.path.join(BASE_DIR, 'presupuesto-cliente.html').replace('\\', '/')})
- [presupuesto-cliente.pdf](file:///{os.path.join(BASE_DIR, 'presupuesto-cliente.pdf').replace('\\', '/')})
- [presupuesto-interno-tecnico.html](file:///{os.path.join(BASE_DIR, 'presupuesto-interno-tecnico.html').replace('\\', '/')})
- [presupuesto-interno-tecnico.pdf](file:///{os.path.join(BASE_DIR, 'presupuesto-interno-tecnico.pdf').replace('\\', '/')})
- [datos.json](file:///{os.path.join(BASE_DIR, 'datos.json').replace('\\', '/')})
- [respuesta-email-cliente.md](file:///{os.path.join(BASE_DIR, 'respuesta-email-cliente.md').replace('\\', '/')})
"""

    md_path = os.path.join(BASE_DIR, "README.md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md)
    print(f"[OK] README.md guardado: {md_path}")
    return md_path


# -------------------------------------------------------------------------
# GENERACIÓN DE RESPUESTA PARA EMAIL / WHATSAPP
# -------------------------------------------------------------------------
def create_email_draft():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    t = DATA["totales_economicos"]
    e = DATA["emisor"]

    email_md = f"""# Propuesta de Envío para el Cliente (Email / WhatsApp)

**Para:** {c['nombre_fiscal']} ({c['nombre_comercial']} · NIE: {c['nif']})  
**Asunto:** Presupuesto {p['codigo']} — Pórtico de Refuerzo de Obra (2×HEB 140 + 2×IPN 240) · HAM Estructuras Metálicas  
**Adjunto:** `presupuesto-cliente.pdf`

---

## Versión Email

Hola **{c['nombre_fiscal']}** ({c['nombre_comercial']}),

Adjuntamos el presupuesto **{p['codigo']}** correspondiente a la fabricación en nuestro taller de Sant Lluís del **pórtico metálico de refuerzo de obra** compuesto por:

- **2 pilares HEB 140** de 2,50 ml de altura (~170 kg), con **placas base a suelo 250×250×15 mm** con garras corrugadas Ø16 mm para amurar (o taladradas para anclaje químico, según prefiráis en obra) y **placas superiores 260×220×15 mm** preparadas para atornillado o soldadura a las vigas.
- **Dintel doble de 2 vigas IPN 240** de 5,00 ml de largo (362 kg), taladradas cada 50 cm con **tornillería pasante M16 calidad 8.8** y tornillería de unión con arandelas en cuña DIN 434.
- **Tratamiento superficial en taller:** Limpieza mecánica e imprimación antioxidante epoxi bicomponente (sin horno).

### Opciones Económicas (Base Imponible / Total IVA incluido):
- **Opción A — Solo fabricación en taller (recogida en Sant Lluís):** 2.620,00 € + IVA (**3.170,20 €**)
- **Opción B — Fabricación + Transporte de ida a pie de obra en Menorca:** 2.800,00 € + IVA (**3.388,00 €**)
- **Opción C — Completo (Fabricación + Transporte + Montaje y unión atornillada/soldada en obra):** **{eur(t['base_imponible'])} + IVA ({eur(t['total_presupuesto'])})**

### Antes de lanzar a corte os agradeceremos confirmar:
1. Si las placas base de suelo las preferís con **garras soldadas para amurar en hormigón** o **taladradas para taco químico**.
2. Si la altura de **2,50 m** de los pilares es medida **total incluidas las placas** (2×15 mm = 30 mm) o longitud neta de perfil HEB 140.
3. Si deseáis **solo suministro** (Opción A/B) o **con montaje/soldadura en obra** por nuestro equipo (Opción C).

**Plazo estimado:** 5 - 7 días laborables desde confirmación · **Validez:** 30 días · **Pago:** 100% a la aceptación del presupuesto.

Quedamos a vuestra disposición para cualquier ajuste.

Un saludo,

**{e['contacto']}**  
HAM Estructuras Metálicas Menorca · Dixis Recursos y Soluciones S.L.  
Tel: {e['telefono']} · WhatsApp: {e['movil']}  
{e['email']} · {e['web']}

---

## Versión Corta WhatsApp

Hola Diogo, te paso el presupuesto **{p['codigo']}** del pórtico de refuerzo (2 pilares HEB 140 de 2,5 m con placas base para amurar y placas superiores + dintel doble 2×IPN 240 de 5 m con tornillería pasante M16, todo imprimado en epoxi):

- **Fabricación en taller (recogida en Sant Lluís):** 2.620 € + IVA
- **Fabricación + porte a pie de obra:** 2.800 € + IVA
- **Completo con montaje y atornillado/soldado en obra:** 3.580 € + IVA

Te adjunto el PDF con el detalle completo. Cuando nos confirmes si preferís placas base con garras o taladradas y si los 2,50 m incluyen el grosor de las placas, lo lanzamos en 5-7 días laborables. ¡Un saludo!
"""

    email_path = os.path.join(BASE_DIR, "respuesta-email-cliente.md")
    with open(email_path, "w", encoding="utf-8") as f:
        f.write(email_md)
    print(f"[OK] Email/WhatsApp draft guardado: {email_path}")
    return email_path


if __name__ == "__main__":
    create_excel()
    html_cli = create_cliente_html()
    convert_html_to_pdf(html_cli, os.path.join(BASE_DIR, "presupuesto-cliente.pdf"))

    html_int = create_interno_html()
    convert_html_to_pdf(html_int, os.path.join(BASE_DIR, "presupuesto-interno-tecnico.pdf"))

    create_readme()
    create_email_draft()
    print("--- Proceso de generación finalizado con éxito ---")
