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
EXCEL_FILENAME = "Presupuesto_P2026_0069_Perfiles_UPN_Son_Vitamina_HSP_Alice.xlsx"


def eur(val):
    return f"{val:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def num(val, dec=2):
    return f"{val:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


# -------------------------------------------------------------------------
# 1. GENERACIÓN DE EXCEL CON FÓRMULAS ACTIVAS
# -------------------------------------------------------------------------
def create_excel():
    wb = Workbook()

    NAVY = "0F172A"
    GOLD = "B45309"
    SLATE_LIGHT = "F8FAFC"
    SUBHEADER_FILL = "E2E8F0"
    TOTAL_FILL = "FEF3C7"
    GREEN_DARK = "15803D"
    GREEN_LIGHT = "F0FDF4"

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

    ws1["A1"] = "HAM ESTRUCTURAS METÁLICAS MENORCA"
    ws1["A1"].font = font_title
    ws1["A2"] = f"{e['razon_social'].upper()} · CIF: {e['cif']} · {e['domicilio']}, {e['codigo_postal']} {e['localidad']} (Menorca)"
    ws1["A2"].font = font_sub

    ws1["A4"] = f"PRESUPUESTO: {p['codigo']} — {p['referencia']}"
    ws1["A4"].font = font_sec

    meta_rows = [
        ("Cliente Fiscal:", f"{c['nombre_fiscal']} (SIRET: {c['siret']})", "Fecha:", p["fecha"]),
        ("Domicilio Fiscal:", f"{c['domicilio']}, {c['codigo_postal']} {c['poblacion']} ({c['pais']})", "Validez:", f"{p['validez_dias']} días naturales"),
        ("Arquitecto / Att.:", f"{c['arquitecto_contacto']} · {c['email']}", "Plazo Entrega:", p["plazo_entrega"]),
        ("Dirección de Obra:", c["destino_obra"], "Forma de Pago:", p["forma_pago"]),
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
        cell.alignment = Alignment(
            horizontal="center" if idx in [1, 2, 4] else "left" if idx == 3 else "right",
            vertical="center",
        )
    ws1.row_dimensions[curr_row].height = 22
    curr_row += 1
    start_items_row = curr_row

    for item in DATA["partidas_cliente"]:
        r = curr_row
        ws1[f"A{r}"] = item["num"]
        ws1[f"A{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws1[f"A{r}"].font = font_bold

        ws1[f"B{r}"] = item["codigo_partida"]
        ws1[f"B{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws1[f"B{r}"].font = font_reg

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

        ws1.row_dimensions[r].height = 46
        curr_row += 1

    end_mat_items_row = start_items_row + 5
    trans_row = start_items_row + 6
    end_items_row = curr_row - 1

    # Desglose subtotales (Material + Transporte)
    curr_row += 1
    r_sub_mat = curr_row
    ws1[f"E{r_sub_mat}"] = "SUBTOTAL MATERIAL (12 PERFILES UPN):"
    ws1.merge_cells(f"E{r_sub_mat}:F{r_sub_mat}")
    ws1[f"E{r_sub_mat}"].font = font_bold
    ws1[f"E{r_sub_mat}"].alignment = Alignment(horizontal="right")
    ws1[f"G{r_sub_mat}"] = f"=SUM(G{start_items_row}:G{end_mat_items_row})"
    ws1[f"G{r_sub_mat}"].font = font_bold
    ws1[f"G{r_sub_mat}"].number_format = "#,##0.00 €"
    ws1[f"G{r_sub_mat}"].border = border_thin

    curr_row += 1
    r_sub_trans = curr_row
    ws1[f"E{r_sub_trans}"] = "TRANSPORTE A OBRA (SON VITAMINA):"
    ws1.merge_cells(f"E{r_sub_trans}:F{r_sub_trans}")
    ws1[f"E{r_sub_trans}"].font = font_bold
    ws1[f"E{r_sub_trans}"].alignment = Alignment(horizontal="right")
    ws1[f"G{r_sub_trans}"] = f"=G{trans_row}"
    ws1[f"G{r_sub_trans}"].font = font_bold
    ws1[f"G{r_sub_trans}"].number_format = "#,##0.00 €"
    ws1[f"G{r_sub_trans}"].border = border_thin

    curr_row += 1
    r_sub = curr_row
    ws1[f"E{r_sub}"] = "BASE IMPONIBLE TOTAL:"
    ws1.merge_cells(f"E{r_sub}:F{r_sub}")
    ws1[f"E{r_sub}"].font = font_tot
    ws1[f"E{r_sub}"].alignment = Alignment(horizontal="right")
    ws1[f"G{r_sub}"] = f"=SUM(G{start_items_row}:G{end_items_row})"
    ws1[f"G{r_sub}"].font = font_tot
    ws1[f"G{r_sub}"].number_format = "#,##0.00 €"
    ws1[f"G{r_sub}"].border = border_thin
    ws1[f"G{r_sub}"].fill = fill_sub

    curr_row += 1
    r_iva = curr_row
    ws1[f"E{r_iva}"] = "I.V.A. (21%):"
    ws1.merge_cells(f"E{r_iva}:F{r_iva}")
    ws1[f"E{r_iva}"].font = font_bold
    ws1[f"E{r_iva}"].alignment = Alignment(horizontal="right")
    ws1[f"G{r_iva}"] = f"=ROUND(G{r_sub}*0.21, 2)"
    ws1[f"G{r_iva}"].font = font_bold
    ws1[f"G{r_iva}"].number_format = "#,##0.00 €"
    ws1[f"G{r_iva}"].border = border_thin

    curr_row += 1
    r_tot = curr_row
    ws1[f"E{r_tot}"] = "TOTAL PRESUPUESTO (IVA INC.):"
    ws1.merge_cells(f"E{r_tot}:F{r_tot}")
    ws1[f"E{r_tot}"].font = font_tot_gold
    ws1[f"E{r_tot}"].alignment = Alignment(horizontal="right")
    ws1[f"G{r_tot}"] = f"=G{r_sub}+G{r_iva}"
    ws1[f"G{r_tot}"].font = font_tot_gold
    ws1[f"G{r_tot}"].fill = fill_tot
    ws1[f"G{r_tot}"].number_format = "#,##0.00 €"
    ws1[f"G{r_tot}"].border = border_total

    # Tabla de modalidades y suplemento opcional
    curr_row += 2
    ws1[f"A{curr_row}"] = "MODALIDADES DE CONTRATACIÓN Y SUPLEMENTO OPCIONAL (AMBIENTE COSTERO MENORCA)"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1

    mod_headers = ["Modalidad", "Alcance Incluido", "Base Imponible (€)", "I.V.A. 21% (€)", "Total IVA Inc. (€)"]
    ws1.merge_cells(f"A{curr_row}:C{curr_row}")
    ws1[f"A{curr_row}"] = mod_headers[0]
    ws1[f"D{curr_row}"] = mod_headers[1]
    ws1[f"E{curr_row}"] = mod_headers[2]
    ws1[f"F{curr_row}"] = mod_headers[3]
    ws1[f"G{curr_row}"] = mod_headers[4]
    for col_idx in range(1, 8):
        cell = ws1.cell(row=curr_row, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="right" if col_idx >= 5 else "left", vertical="center")
    curr_row += 1

    opc_imp = DATA["suplementos_opcionales"][0]["base_imponible"]
    mod_formulas = [
        (DATA["modalidades_contratacion"][0]["opcion"], DATA["modalidades_contratacion"][0]["incluye"], f"=G{r_sub_mat}"),
        (DATA["modalidades_contratacion"][1]["opcion"], DATA["modalidades_contratacion"][1]["incluye"], f"=G{r_sub}"),
        (DATA["modalidades_contratacion"][2]["opcion"], DATA["modalidades_contratacion"][2]["incluye"], f"=G{r_sub}+{opc_imp:.2f}"),
    ]
    for idx_m, (op_txt, inc_txt, base_formula) in enumerate(mod_formulas):
        r = curr_row
        ws1.merge_cells(f"A{r}:C{r}")
        ws1[f"A{r}"] = op_txt
        ws1[f"A{r}"].font = font_bold if idx_m == 1 else font_reg
        ws1[f"D{r}"] = inc_txt
        ws1[f"D{r}"].font = font_reg
        ws1[f"E{r}"] = base_formula
        ws1[f"E{r}"].number_format = "#,##0.00 €"
        ws1[f"E{r}"].font = font_bold if idx_m == 1 else font_reg
        ws1[f"F{r}"] = f"=ROUND(E{r}*0.21, 2)"
        ws1[f"F{r}"].number_format = "#,##0.00 €"
        ws1[f"F{r}"].font = font_reg
        ws1[f"G{r}"] = f"=E{r}+F{r}"
        ws1[f"G{r}"].number_format = "#,##0.00 €"
        ws1[f"G{r}"].font = font_bold
        for col_idx in range(1, 8):
            c_cell = ws1.cell(row=r, column=col_idx)
            c_cell.border = border_thin
            if idx_m == 1:
                c_cell.fill = fill_tot
            elif idx_m == 2:
                c_cell.fill = fill_green
        curr_row += 1

    # Condiciones
    curr_row += 1
    ws1[f"A{curr_row}"] = "CONDICIONES TÉCNICAS Y COMERCIALES:"
    ws1[f"A{curr_row}"].font = font_bold
    curr_row += 1
    cond_texts = [
        "1. Material: Acero estructural laminado en caliente S275JR (UNE-EN 10025-2), perfiles UPN normalizados según UNE-EN 10365 / DIN 1026-1.",
        "2. Corte y trazabilidad: Corte recto a medida (±2 mm), desbarbado de cantos, identificación rotulada por pórtico (P-04 a P-25) y flejado.",
        "3. Acabado base en bruto (negro). Suplemento opcional recomendado en Menorca: limpieza St 3 + imprimación epoxi fosfatante 2C en taller (+240,00 € + IVA; sin horno, norma HAM).",
        "4. Transporte: 1 viaje de ida en camión a pie de obra en C. de la Muntanya, 159, Son Vitamina, Alaior. No incluye camión pluma/grúa especial ni acarreo interior.",
        "5. Exclusiones: Taladrado, varillas de cosido, presillas soldadas, montaje en obra, apuntalamientos y trabajos de albañilería (cotizables bajo plano si se requieren).",
        "6. Fiscalidad: Al entregarse la mercancía en territorio español (Menorca), aplica el 21% de I.V.A. español. Rogamos facilitar Nº TVA intracomunitario FR o NIF para factura.",
        f"7. Validez: {p['validez_dias']} días naturales · Plazo: {p['plazo_entrega']} · Pago: {p['forma_pago']}."
    ]
    for c_txt in cond_texts:
        ws1[f"A{curr_row}"] = c_txt
        ws1[f"A{curr_row}"].font = font_reg
        curr_row += 1

    col_widths_ws1 = {1: 6, 2: 14, 3: 52, 4: 26, 5: 14, 6: 16, 7: 17}
    for c_idx, w in col_widths_ws1.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 2: DESGLOSE PERFILES POR PÓRTICO
    # -------------------------------------------------------------
    ws_p = wb.create_sheet(title="Desglose Perfiles")
    ws_p.views.sheetView[0].showGridLines = True

    ws_p["A1"] = "DESGLOSE DIMENSIONAL Y PONDERAL DE PERFILES UPN — OBRA SON VITAMINA (ALAIOR)"
    ws_p["A1"].font = font_title
    ws_p["A2"] = f"{p['codigo']} · Cliente: {c['nombre_fiscal']} · Ref. Arquitecto: {c['arquitecto_contacto']}"
    ws_p["A2"].font = font_sub

    headers_p = [
        "Pórtico", "Luz Libre (m)", "Perfil", "Unidades", "Long. Unit. (m)",
        "Total ml", "Peso (kg/m)", "Peso Unit. (kg)", "Peso Total (kg)",
        "Sup. (m²/m)", "Sup. Total (m²)", "PVP Unit. (€)", "Importe (€)"
    ]
    for idx, h in enumerate(headers_p, 1):
        cell = ws_p.cell(row=4, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_p.row_dimensions[4].height = 24

    r_p = 5
    start_p = r_p
    for el in DATA["elementos"]:
        ws_p[f"A{r_p}"] = el["portico"]
        ws_p[f"A{r_p}"].alignment = Alignment(horizontal="center")
        ws_p[f"A{r_p}"].font = font_bold

        ws_p[f"B{r_p}"] = el["luz_libre_m"]
        ws_p[f"B{r_p}"].number_format = "0.00"

        ws_p[f"C{r_p}"] = el["tipo_perfil"]
        ws_p[f"C{r_p}"].alignment = Alignment(horizontal="center")
        ws_p[f"C{r_p}"].font = font_bold

        ws_p[f"D{r_p}"] = el["unidades"]
        ws_p[f"D{r_p}"].alignment = Alignment(horizontal="center")
        ws_p[f"D{r_p}"].number_format = "#,##0"

        ws_p[f"E{r_p}"] = el["longitud_unitaria_m"]
        ws_p[f"E{r_p}"].number_format = "0.00"

        ws_p[f"F{r_p}"] = f"=ROUND(D{r_p}*E{r_p}, 2)"
        ws_p[f"F{r_p}"].number_format = "0.00"

        ws_p[f"G{r_p}"] = el["peso_kg_m"]
        ws_p[f"G{r_p}"].number_format = "0.00"

        ws_p[f"H{r_p}"] = f"=ROUND(E{r_p}*G{r_p}, 2)"
        ws_p[f"H{r_p}"].number_format = "0.00"

        ws_p[f"I{r_p}"] = f"=ROUND(F{r_p}*G{r_p}, 2)"
        ws_p[f"I{r_p}"].number_format = "#,##0.00"
        ws_p[f"I{r_p}"].font = font_bold

        ws_p[f"J{r_p}"] = el["superficie_m2_m"]
        ws_p[f"J{r_p}"].number_format = "0.000"

        ws_p[f"K{r_p}"] = f"=ROUND(F{r_p}*J{r_p}, 2)"
        ws_p[f"K{r_p}"].number_format = "0.00"

        ws_p[f"L{r_p}"] = el["precio_unitario"]
        ws_p[f"L{r_p}"].number_format = "#,##0.00 €"

        ws_p[f"M{r_p}"] = f"=ROUND(D{r_p}*L{r_p}, 2)"
        ws_p[f"M{r_p}"].number_format = "#,##0.00 €"
        ws_p[f"M{r_p}"].font = font_bold

        for col_idx in range(1, 14):
            cell = ws_p.cell(row=r_p, column=col_idx)
            cell.border = border_thin
            if col_idx not in [1, 3, 9, 13]:
                cell.font = font_reg
            if r_p % 2 == 0:
                cell.fill = fill_alt
        r_p += 1

    end_p = r_p - 1
    ws_p[f"A{r_p}"] = "TOTAL"
    ws_p[f"A{r_p}"].alignment = Alignment(horizontal="center")
    ws_p[f"D{r_p}"] = f"=SUM(D{start_p}:D{end_p})"
    ws_p[f"D{r_p}"].alignment = Alignment(horizontal="center")
    ws_p[f"D{r_p}"].number_format = "#,##0"
    ws_p[f"F{r_p}"] = f"=SUM(F{start_p}:F{end_p})"
    ws_p[f"F{r_p}"].number_format = "0.00"
    ws_p[f"I{r_p}"] = f"=SUM(I{start_p}:I{end_p})"
    ws_p[f"I{r_p}"].number_format = "#,##0.00"
    ws_p[f"K{r_p}"] = f"=SUM(K{start_p}:K{end_p})"
    ws_p[f"K{r_p}"].number_format = "0.00"
    ws_p[f"M{r_p}"] = f"=SUM(M{start_p}:M{end_p})"
    ws_p[f"M{r_p}"].number_format = "#,##0.00 €"
    for col_idx in range(1, 14):
        cell = ws_p.cell(row=r_p, column=col_idx)
        cell.font = font_tot
        cell.fill = fill_tot
        cell.border = border_total

    col_widths_p = {1: 10, 2: 12, 3: 11, 4: 10, 5: 13, 6: 11, 7: 11, 8: 13, 9: 14, 10: 11, 11: 13, 12: 13, 13: 14}
    for c_idx, w in col_widths_p.items():
        ws_p.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 3: ESCANDALLO INTERNO Y COSTES
    # -------------------------------------------------------------
    ws2 = wb.create_sheet(title="Escandallo Interno")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = "ESTUDIO TÉCNICO INTERNO Y ESCANDALLO DE COSTES (USO CONFIDENCIAL)"
    ws2["A1"].font = font_title
    ws2["A2"] = f"PROYECTO: {p['codigo']} · {p['referencia']} · {c['nombre_fiscal']} (Obra Son Vitamina, Alaior)"
    ws2["A2"].font = font_sub

    ws2["A4"] = "1. COSTES DIRECTOS DE MATERIALES, MERMAS Y LOGÍSTICA (BASE)"
    ws2["A4"].font = font_sec

    headers_mat = ["Concepto Material / Logística", "Ud.", "Cantidad", "Coste Unit. (€)", "Coste Total (€)"]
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
    ws2[f"A{curr_row}"] = "2. MANO DE OBRA DIRECTA EN TALLER (TARIFA HAM 30,00 €/h)"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    headers_mo = ["Operación de Taller", "Ud.", "Horas", "Tarifa (€/h)", "Coste Total (€)"]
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
    ws2[f"C{r_tot_mo}"].number_format = "#,##0.00"
    ws2[f"D{r_tot_mo}"] = "SUBTOTAL MANO DE OBRA:"
    ws2[f"D{r_tot_mo}"].font = font_bold
    ws2[f"D{r_tot_mo}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_tot_mo}"] = f"=SUM(E{start_mo_row}:E{end_mo_row})"
    ws2[f"E{r_tot_mo}"].font = font_bold
    ws2[f"E{r_tot_mo}"].number_format = "#,##0.00 €"
    ws2[f"E{r_tot_mo}"].border = border_thin
    ws2[f"E{r_tot_mo}"].fill = fill_sub

    # Sección 3: Rentabilidad Base
    curr_row += 2
    ws2[f"A{curr_row}"] = "3. RENTABILIDAD Y MARGEN COMERCIAL (OPCIÓN B BASE: MATERIAL + TRANSPORTE)"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    r_c_dir = curr_row
    ws2[f"D{r_c_dir}"] = "COSTE DIRECTO TOTAL:"
    ws2[f"D{r_c_dir}"].font = font_bold
    ws2[f"D{r_c_dir}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_c_dir}"] = f"=E{r_tot_mat}+E{r_tot_mo}"
    ws2[f"E{r_c_dir}"].font = font_bold
    ws2[f"E{r_c_dir}"].number_format = "#,##0.00 €"
    ws2[f"E{r_c_dir}"].border = border_thin
    curr_row += 1

    r_p_vta = curr_row
    ws2[f"D{r_p_vta}"] = "PRECIO VENTA BASE (Sin IVA):"
    ws2[f"D{r_p_vta}"].font = font_bold
    ws2[f"D{r_p_vta}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_p_vta}"] = f"='Presupuesto Cliente'!G{r_sub}"
    ws2[f"E{r_p_vta}"].font = font_bold
    ws2[f"E{r_p_vta}"].number_format = "#,##0.00 €"
    ws2[f"E{r_p_vta}"].border = border_thin
    curr_row += 1

    r_b_bru = curr_row
    ws2[f"D{r_b_bru}"] = "BENEFICIO BRUTO (€):"
    ws2[f"D{r_b_bru}"].font = font_tot_gold
    ws2[f"D{r_b_bru}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_b_bru}"] = f"=E{r_p_vta}-E{r_c_dir}"
    ws2[f"E{r_b_bru}"].font = font_tot_gold
    ws2[f"E{r_b_bru}"].fill = fill_tot
    ws2[f"E{r_b_bru}"].number_format = "#,##0.00 €"
    ws2[f"E{r_b_bru}"].border = border_thin
    curr_row += 1

    r_m_pct = curr_row
    ws2[f"D{r_m_pct}"] = "MARGEN BRUTO S/ VENTA (%):"
    ws2[f"D{r_m_pct}"].font = font_green
    ws2[f"D{r_m_pct}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_m_pct}"] = f"=E{r_b_bru}/E{r_p_vta}"
    ws2[f"E{r_m_pct}"].font = font_green
    ws2[f"E{r_m_pct}"].fill = fill_tot
    ws2[f"E{r_m_pct}"].number_format = "0.00%"
    ws2[f"E{r_m_pct}"].border = border_total

    # Sección 4: Escandallo Suplemento Opcional Imprimación
    curr_row += 2
    ws2[f"A{curr_row}"] = "4. ESCANDALLO SUPLEMENTO OPCIONAL — IMPRIMACIÓN EPOXI 2C (SIN HORNO, NORMA HAM)"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    opt_rows = [
        ("Imprimación antioxidante epoxi fosfatante 2C + disolvente (16,60 m²)", "m²", 16.60, 4.00),
        ("MO Taller — Limpieza mecánica St 3, desengrasado y aplicación a pistola", "h", 2.50, 30.00),
    ]
    start_opt = curr_row
    for desc_o, ud_o, cant_o, cu_o in opt_rows:
        ws2[f"A{curr_row}"] = desc_o
        ws2[f"A{curr_row}"].font = font_reg
        ws2[f"B{curr_row}"] = ud_o
        ws2[f"B{curr_row}"].alignment = Alignment(horizontal="center")
        ws2[f"B{curr_row}"].font = font_reg
        ws2[f"C{curr_row}"] = cant_o
        ws2[f"C{curr_row}"].number_format = "#,##0.00"
        ws2[f"C{curr_row}"].font = font_reg
        ws2[f"D{curr_row}"] = cu_o
        ws2[f"D{curr_row}"].number_format = "#,##0.00 €"
        ws2[f"D{curr_row}"].font = font_reg
        ws2[f"E{curr_row}"] = f"=ROUND(C{curr_row}*D{curr_row}, 2)"
        ws2[f"E{curr_row}"].number_format = "#,##0.00 €"
        ws2[f"E{curr_row}"].font = font_bold
        for c_idx in range(1, 6):
            ws2.cell(row=curr_row, column=c_idx).border = border_thin
        curr_row += 1
    end_opt = curr_row - 1

    r_opt_c = curr_row
    ws2[f"D{r_opt_c}"] = "COSTE DIRECTO SUPLEMENTO:"
    ws2[f"D{r_opt_c}"].font = font_bold
    ws2[f"D{r_opt_c}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_opt_c}"] = f"=SUM(E{start_opt}:E{end_opt})"
    ws2[f"E{r_opt_c}"].font = font_bold
    ws2[f"E{r_opt_c}"].number_format = "#,##0.00 €"
    ws2[f"E{r_opt_c}"].border = border_thin
    curr_row += 1

    r_opt_p = curr_row
    ws2[f"D{r_opt_p}"] = "PVP SUPLEMENTO (Sin IVA):"
    ws2[f"D{r_opt_p}"].font = font_bold
    ws2[f"D{r_opt_p}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_opt_p}"] = opc_imp
    ws2[f"E{r_opt_p}"].font = font_bold
    ws2[f"E{r_opt_p}"].number_format = "#,##0.00 €"
    ws2[f"E{r_opt_p}"].border = border_thin
    curr_row += 1

    r_opt_m = curr_row
    ws2[f"D{r_opt_m}"] = "MARGEN OPCIÓN C ACUMULADO (%):"
    ws2[f"D{r_opt_m}"].font = font_green
    ws2[f"D{r_opt_m}"].alignment = Alignment(horizontal="right")
    ws2[f"E{r_opt_m}"] = f"=((E{r_p_vta}+E{r_opt_p})-(E{r_c_dir}+E{r_opt_c}))/(E{r_p_vta}+E{r_opt_p})"
    ws2[f"E{r_opt_m}"].font = font_green
    ws2[f"E{r_opt_m}"].fill = fill_green
    ws2[f"E{r_opt_m}"].number_format = "0.00%"
    ws2[f"E{r_opt_m}"].border = border_total

    col_widths_ws2 = {1: 58, 2: 8, 3: 12, 4: 30, 5: 18}
    for c_idx, w in col_widths_ws2.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    excel_path = os.path.join(BASE_DIR, EXCEL_FILENAME)
    wb.save(excel_path)
    print(f"[OK] Excel guardado: {excel_path}")
    return excel_path


# -------------------------------------------------------------------------
# 2. GENERACIÓN DE HTML CLIENTE (A4 LIMPIO, SIN MÁRGENES NI COSTES INTERNOS)
# -------------------------------------------------------------------------
def create_cliente_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    t = DATA["totales_economicos"]
    opt = DATA["suplementos_opcionales"][0]

    items_html = ""
    for item in DATA["partidas_cliente"]:
        row_cls = ' class="trans-row"' if item["codigo_partida"].startswith("TRANS") else ""
        # Descripción compacta en cliente para presentación ejecutiva en 1 página A4
        short_desc = item["descripcion"].replace(
            "Suministro y corte a medida en acero estructural laminado en caliente S275JR (UNE-EN 10025-2) de perfil ",
            "Acero S275JR · Corte recto a medida de "
        ).replace(
            ". Incluye desbarbado de cantos de corte e identificación rotulada para ",
            " · Desbarbado e identificación "
        )
        items_html += f"""
        <tr{row_cls}>
          <td class="center bold">{item['num']}</td>
          <td class="center code">{item['codigo_partida']}</td>
          <td>
            <strong>{item['concepto']}</strong>
            <span class="desc">{short_desc}</span>
          </td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num(item['cantidad'])}</td>
          <td class="right">{eur(item['precio_unitario'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
        </tr>
        """

    mods_html = ""
    for idx_m, m in enumerate(DATA["modalidades_contratacion"]):
        cls = ' class="mod-base"' if idx_m == 1 else (' class="mod-rec"' if idx_m == 2 else "")
        mods_html += f"""
        <tr{cls}>
          <td><strong>{m['opcion']}</strong></td>
          <td>{m['incluye']}</td>
          <td class="right bold">{eur(m['base_imponible'])}</td>
          <td class="right">{eur(m['iva'])}</td>
          <td class="right bold">{eur(m['total_iva_inc'])}</td>
        </tr>
        """

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Presupuesto {p['codigo']} — Perfiles UPN Obra Son Vitamina · {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 6.5mm 10mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.8pt; line-height: 1.22; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #0f172a; padding-bottom: 4px; margin-bottom: 5px; }}
    .brand-group {{ display: flex; align-items: center; gap: 10px; }}
    .logo {{ width: 34px; height: 34px; }}
    .subbrand {{ font-size: 7pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11.8pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 7pt; color: #475569; line-height: 1.22; }}
    h1 {{ font-size: 9.2pt; color: #0f172a; margin: 0 0 4px 0; font-weight: 800; text-transform: uppercase; }}
    .banner-def {{ background: #f0fdf4; border-left: 3.5px solid #16a34a; padding: 3.5px 8px; font-size: 7.3pt; margin-bottom: 5px; color: #166534; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 7.4pt; }}
    table.meta td {{ padding: 2.2px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 16%; color: #334155; }}
    table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; }}
    table.items th {{ background: #0f172a; color: #fff; padding: 3.4px 5px; font-size: 7.4pt; text-align: left; }}
    table.items td {{ padding: 2.6px 5px; border-bottom: 1px solid #cbd5e1; vertical-align: top; font-size: 7.3pt; }}
    table.items tr.trans-row td {{ background: #f8fafc; }}
    .desc {{ font-size: 6.9pt; color: #475569; margin-top: 1px; line-height: 1.2; display: block; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; }}
    .bold {{ font-weight: 700; }}
    .code {{ font-family: monospace; font-size: 7.1pt; color: #b45309; font-weight: 600; white-space: nowrap; }}
    .bottom-grid {{ display: grid; grid-template-columns: 1.22fr 0.78fr; gap: 8px; align-items: start; margin-bottom: 6px; break-inside: avoid; page-break-inside: avoid; }}
    .opt-box {{ background: #fffbeb; border: 1px solid #f59e0b; border-left: 3.5px solid #b45309; border-radius: 3px; padding: 5px 7px; font-size: 7.2pt; line-height: 1.25; }}
    .opt-box h4 {{ margin: 0 0 2px 0; font-size: 7.5pt; color: #92400e; text-transform: uppercase; }}
    table.totals {{ width: 100%; border-collapse: collapse; }}
    table.totals td {{ padding: 2.8px 6px; border: 1px solid #cbd5e1; font-size: 7.7pt; }}
    table.totals .sub-sep {{ background: #f8fafc; }}
    table.totals .base-row {{ background: #e2e8f0; font-weight: 700; }}
    table.totals .grand {{ background: #fef3c7; font-weight: 800; font-size: 8.8pt; color: #0f172a; }}
    h2 {{ font-size: 7.9pt; color: #0f172a; margin: 5px 0 3px 0; text-transform: uppercase; letter-spacing: 0.03em; }}
    table.mods {{ width: 100%; border-collapse: collapse; margin-bottom: 6px; font-size: 7.2pt; break-inside: avoid; page-break-inside: avoid; }}
    table.mods th {{ background: #334155; color: #fff; padding: 3px 5px; text-align: left; }}
    table.mods td {{ padding: 3px 5px; border: 1px solid #cbd5e1; }}
    table.mods tr.mod-base td {{ background: #fef3c7; }}
    table.mods tr.mod-rec td {{ background: #f0fdf4; }}
    .conds {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 5px 8px; font-size: 7.1pt; break-inside: avoid; page-break-inside: avoid; }}
    .conds h3 {{ margin: 0 0 3px 0; font-size: 7.5pt; color: #0f172a; text-transform: uppercase; letter-spacing: 0.04em; }}
    .conds-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 9px; }}
    .conds ul {{ margin: 2px 0 0 14px; padding: 0; }}
    .conds li {{ margin-bottom: 1.5px; }}
    .footer-note {{ margin-top: 5px; font-size: 6.9pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 3px; }}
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

  <h1>PRESUPUESTO {p['codigo']} — SUMINISTRO DE 12 PERFILES UPN CORTADOS A MEDIDA Y TRANSPORTE A OBRA</h1>
  <div class="banner-def">
    <strong>ALCANCE:</strong> Suministro de 12 perfiles laminados en caliente UPN (UPN 80, UPN 120 y UPN 140 · 36,88 ml · 524,92 kg netos de acero S275JR), cortados a medida, desbarbados e identificados por pórtico (P-04, P-12, P-20, P-21, P-23 y P-25), y transporte de ida en camión a pie de obra en Son Vitamina (Alaior).
  </div>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente Fiscal</td>
      <td><strong>{c['nombre_fiscal']}</strong> · SIRET: {c['siret']}</td>
      <td class="lbl">Presupuesto Nº</td>
      <td><strong>{p['codigo']}</strong></td>
    </tr>
    <tr>
      <td class="lbl">Domicilio Fiscal</td>
      <td>{c['domicilio']}, {c['codigo_postal']} {c['poblacion']} ({c['pais']})</td>
      <td class="lbl">Fecha Emisión</td>
      <td>{p['fecha']}</td>
    </tr>
    <tr>
      <td class="lbl">Dirección Facultativa</td>
      <td><strong>{c['arquitecto_contacto']}</strong> · {c['email']}</td>
      <td class="lbl">Validez Oferta</td>
      <td>{p['validez_dias']} días naturales</td>
    </tr>
    <tr>
      <td class="lbl">Dirección de Obra</td>
      <td><strong>{c['destino_obra']}</strong></td>
      <td class="lbl">Plazo Entrega</td>
      <td>{p['plazo_entrega']}</td>
    </tr>
  </table>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:4%">Nº</th>
        <th class="center" style="width:13%">Código</th>
        <th style="width:52%">Concepto y Descripción Técnica</th>
        <th class="center" style="width:5%">Ud.</th>
        <th class="right" style="width:6%">Cant.</th>
        <th class="right" style="width:10%">Precio (€)</th>
        <th class="right" style="width:10%">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {items_html}
    </tbody>
  </table>

  <div class="bottom-grid">
    <div class="opt-box">
      <h4>Suplemento Opcional Recomendado — Ambiente Marino Menorca</h4>
      <strong>{opt['concepto']}: +{eur(opt['base_imponible'])} + IVA ({eur(opt['total_iva_inc'])} IVA inc.)</strong><br>
      {opt['descripcion']} Al tratarse de una obra en Son Vitamina (zona costera de Menorca), recomendamos proteger los perfiles frente a la oxidación prematura antes de su puesta en obra.
    </div>
    <table class="totals">
      <tr class="sub-sep">
        <td class="right">Subtotal Material (12 perfiles UPN):</td>
        <td class="right bold">{eur(t['subtotal_material'])}</td>
      </tr>
      <tr class="sub-sep">
        <td class="right">Transporte a obra (Son Vitamina):</td>
        <td class="right bold">{eur(t['subtotal_transporte'])}</td>
      </tr>
      <tr class="base-row">
        <td class="right">BASE IMPONIBLE:</td>
        <td class="right">{eur(t['base_imponible'])}</td>
      </tr>
      <tr>
        <td class="right">I.V.A. ({t['iva_porcentaje']}%):</td>
        <td class="right">{eur(t['iva_importe'])}</td>
      </tr>
      <tr class="grand">
        <td class="right">TOTAL PRESUPUESTO:</td>
        <td class="right">{eur(t['total_presupuesto'])}</td>
      </tr>
    </table>
  </div>

  <h2>Resumen de Modalidades de Contratación</h2>
  <table class="mods">
    <thead>
      <tr>
        <th style="width:43%">Modalidad</th>
        <th style="width:27%">Alcance Incluido</th>
        <th class="right" style="width:10%">Base (€)</th>
        <th class="right" style="width:10%">IVA 21% (€)</th>
        <th class="right" style="width:10%">Total (€)</th>
      </tr>
    </thead>
    <tbody>
      {mods_html}
    </tbody>
  </table>

  <div class="conds">
    <h3>Condiciones Técnicas, Comerciales y Exclusiones</h3>
    <div class="conds-grid">
      <div>
        <strong>Especificaciones e Incluidos:</strong>
        <ul>
          <li>Acero laminado en caliente S275JR (UNE-EN 10025-2), perfiles UPN según DIN 1026-1 / UNE-EN 10365.</li>
          <li>Corte recto a medida en sierra (±2 mm), desbarbado de cantos, identificación rotulada por pórtico y flejado.</li>
          <li>Transporte de ida en camión a pie de obra en C. de la Muntanya, 159, Son Vitamina (descarga a pie de camión en zona accesible).</li>
          <li>Acabado base en bruto (negro). Disponible opcionalmente con imprimación antioxidante epoxi 2C en taller (sin horno, norma HAM).</li>
        </ul>
      </div>
      <div>
        <strong>Condiciones Comerciales y No Incluidos:</strong>
        <ul>
          <li><strong>Forma de pago:</strong> {p['forma_pago']}.</li>
          <li><strong>Fiscalidad:</strong> Entrega en Menorca (España) sujeta al 21% de I.V.A. español (rogamos facilitar Nº TVA FR o NIF para facturación).</li>
          <li><strong>No incluye:</strong> Taladrado de perfiles, varillas de cosido, presillas soldadas, chapas de apoyo, descarga con camión pluma/grúa especial, acarreo interior ni montaje en obra (cotizables bajo plano si se precisan).</li>
        </ul>
      </div>
    </div>
  </div>

  <div class="footer-note">
    Documento emitido por {e['razon_social']} · {e['marca_comercial']} · CIF {e['cif']} · {e['domicilio']}, {e['codigo_postal']} {e['localidad']}
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-cliente.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Cliente guardado: {html_path}")
    return html_path


# -------------------------------------------------------------------------
# 3. GENERACIÓN DE HTML TÉCNICO INTERNO (ESCANDALLO, BARRAS, RIESGOS)
# -------------------------------------------------------------------------
def create_interno_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    t = DATA["totales_economicos"]
    esc = DATA["escandallo_interno"]
    tot_e = esc["totales_escandallo"]

    elems_html = ""
    for el in DATA["elementos"]:
        elems_html += f"""
        <tr>
          <td class="center bold">{el['portico']}</td>
          <td class="right">{num(el['luz_libre_m'])} m</td>
          <td class="center bold">{el['tipo_perfil']}</td>
          <td class="center">{el['unidades']}</td>
          <td class="right">{num(el['longitud_unitaria_m'])} m</td>
          <td class="right">{num(el['total_ml'])} ml</td>
          <td class="right">{num(el['peso_kg_m'])} kg/m</td>
          <td class="right bold">{num(el['peso_total_kg'])} kg</td>
          <td class="right">{num(el['superficie_total_m2'])} m²</td>
          <td class="right">{eur(el['precio_unitario'])}</td>
          <td class="right bold">{eur(el['importe'])}</td>
        </tr>
        """

    mat_rows_html = ""
    for m in esc["resumen_materiales"]:
        mat_rows_html += f"""
        <tr>
          <td>{m['concepto']}</td>
          <td class="center">{m['unidad']}</td>
          <td class="right">{num(m['cantidad'])}</td>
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
          <td class="right">{num(mo['horas'])}</td>
          <td class="right">{eur(mo['tarifa_hora'])}</td>
          <td class="right bold">{eur(mo['coste_total'])}</td>
        </tr>
        """

    barras_html = "".join(f"<li>{b}</li>" for b in esc["optimizacion_barras"])
    riesgos_html = "".join(f"<li>{r}</li>" for r in esc["supuestos_y_riesgos"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Estudio Técnico Interno {p['codigo']} — Perfiles UPN Obra Son Vitamina ({c['nombre_fiscal']})</title>
  <style>
    @page {{ size: A4 portrait; margin: 7.5mm 10mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.6pt; line-height: 1.22; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #b45309; padding-bottom: 5px; margin-bottom: 5px; }}
    .brand-group {{ display: flex; align-items: center; gap: 10px; }}
    .logo {{ width: 34px; height: 34px; }}
    .subbrand {{ font-size: 7pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11.5pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 7pt; color: #475569; line-height: 1.22; }}
    .badge-internal {{ background: #fef3c7; border: 1px solid #f59e0b; color: #92400e; font-size: 7pt; font-weight: 700; padding: 2px 6px; border-radius: 3px; display: inline-block; margin-bottom: 4px; }}
    h1 {{ font-size: 9.2pt; color: #b45309; margin: 0 0 4px 0; font-weight: 800; text-transform: uppercase; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 7.3pt; }}
    table.meta td {{ padding: 2.5px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 15%; color: #334155; }}
    h2 {{ font-size: 8pt; color: #0f172a; margin: 5px 0 3px 0; text-transform: uppercase; border-bottom: 1px solid #cbd5e1; padding-bottom: 1.5px; }}
    table.data {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; font-size: 7.2pt; }}
    table.data th {{ background: #0f172a; color: #fff; padding: 3px 4px; text-align: left; }}
    table.data td {{ padding: 2.6px 4px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; }}
    .bold {{ font-weight: 700; }}
    .tot-row {{ background: #f1f5f9; font-weight: 700; }}
    .rent-box {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 6px; margin: 4px 0 6px 0; break-inside: avoid; }}
    .rent-card {{ border: 1px solid #cbd5e1; border-radius: 4px; padding: 5px; text-align: center; background: #f8fafc; }}
    .rent-card.highlight {{ background: #fef3c7; border-color: #f59e0b; }}
    .rent-card.green {{ background: #f0fdf4; border-color: #16a34a; }}
    .rent-title {{ font-size: 6.6pt; text-transform: uppercase; color: #64748b; font-weight: 700; margin-bottom: 2px; }}
    .rent-val {{ font-size: 10pt; font-weight: 800; color: #0f172a; }}
    .rent-val.green {{ color: #15803d; }}
    .rent-val.gold {{ color: #b45309; }}
    .rent-sub {{ font-size: 6.5pt; color: #475569; margin-top: 1px; }}
    .notes-box {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4px 7px; font-size: 6.9pt; margin-bottom: 5px; break-inside: avoid; }}
    .notes-box ul {{ margin: 2px 0 0 13px; padding: 0; }}
    .notes-box li {{ margin-bottom: 1.5px; }}
    .footer-note {{ margin-top: 4px; font-size: 6.8pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 3px; }}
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

  <span class="badge-internal">USO INTERNO / NO ENTREGAR AL CLIENTE · ESCANDALLO Y ESTUDIO TÉCNICO</span>
  <h1>ESTUDIO TÉCNICO Y ESCANDALLO: {p['codigo']} — 12 PERFILES UPN OBRA SON VITAMINA (SARL HSP ALICE)</h1>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente Fiscal</td>
      <td><strong>{c['nombre_fiscal']}</strong> · SIRET: {c['siret']} (París, Francia)</td>
      <td class="lbl">Proyecto</td>
      <td><strong>{p['codigo']}</strong> ({p['referencia']})</td>
    </tr>
    <tr>
      <td class="lbl">Arquitecto / Obra</td>
      <td>{c['arquitecto_contacto']} · {c['destino_obra']}</td>
      <td class="lbl">Fecha</td>
      <td>{p['fecha']}</td>
    </tr>
  </table>

  <h2>1. Medición Física, Pesos (DIN 1026-1) y PVP por Pórtico</h2>
  <table class="data">
    <thead>
      <tr>
        <th class="center">Pórtico</th>
        <th class="right">Luz libre</th>
        <th class="center">Perfil</th>
        <th class="center">Uds</th>
        <th class="right">Long. Ud.</th>
        <th class="right">Total ml</th>
        <th class="right">Peso/m</th>
        <th class="right">Peso Neto</th>
        <th class="right">Sup. Pint.</th>
        <th class="right">PVP Ud.</th>
        <th class="right">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {elems_html}
      <tr class="tot-row">
        <td colspan="3" class="right">TOTAL MATERIAL (12 PERFILES UPN):</td>
        <td class="center">12</td>
        <td class="right">—</td>
        <td class="right">{num(tot_e['longitud_neta_ml'])} ml</td>
        <td class="right">3,24 €/kg</td>
        <td class="right">{num(tot_e['peso_neto_kg'])} kg</td>
        <td class="right">{num(tot_e['superficie_m2'])} m²</td>
        <td class="right">—</td>
        <td class="right">{eur(t['subtotal_material'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>2. Costes Directos de Materiales, Mermas y Logística (Opción B Base)</h2>
  <table class="data">
    <thead>
      <tr>
        <th style="width:58%">Concepto Material / Logística</th>
        <th class="center" style="width:7%">Ud.</th>
        <th class="right" style="width:11%">Cantidad</th>
        <th class="right" style="width:12%">Coste Unit.</th>
        <th class="right" style="width:12%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mat_rows_html}
      <tr class="tot-row">
        <td colspan="4" class="right">SUBTOTAL MATERIALES, MERMAS Y LOGÍSTICA:</td>
        <td class="right">{eur(tot_e['coste_materiales_y_logistica'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>3. Mano de Obra Directa en Taller ({num(tot_e['horas_totales'])} h a 30,00 €/h)</h2>
  <table class="data">
    <thead>
      <tr>
        <th style="width:58%">Operación de Taller</th>
        <th class="center" style="width:7%">Ud.</th>
        <th class="right" style="width:11%">Horas</th>
        <th class="right" style="width:12%">Tarifa (€/h)</th>
        <th class="right" style="width:12%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mo_rows_html}
      <tr class="tot-row">
        <td colspan="2" class="right">SUBTOTAL MANO DE OBRA DIRECTA:</td>
        <td class="right">{num(tot_e['horas_totales'])} h</td>
        <td class="right">30,00 €</td>
        <td class="right">{eur(tot_e['coste_mano_obra'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>4. Resumen de Rentabilidad y Escenario con Imprimación Opcional</h2>
  <div class="rent-box">
    <div class="rent-card">
      <div class="rent-title">Coste Directo Base</div>
      <div class="rent-val">{eur(tot_e['coste_directo_total'])}</div>
      <div class="rent-sub">Mat.+Corte: 1.052,24 € · Porte: 110,00 €</div>
    </div>
    <div class="rent-card">
      <div class="rent-title">Venta Base (Sin IVA)</div>
      <div class="rent-val">{eur(tot_e['precio_venta_total'])}</div>
      <div class="rent-sub">Mat.: 1.700,00 € · Porte: 180,00 €</div>
    </div>
    <div class="rent-card highlight">
      <div class="rent-title">Beneficio Bruto Base</div>
      <div class="rent-val gold">+{eur(tot_e['margen_bruto_euros'])}</div>
      <div class="rent-sub">Opción C (+Imprim.): +{eur(tot_e['margen_bruto_opcion_c_euros'])}</div>
    </div>
    <div class="rent-card green">
      <div class="rent-title">Margen s/ Venta Base</div>
      <div class="rent-val green">{num(tot_e['margen_bruto_porcentaje'])} %</div>
      <div class="rent-sub">Opción C (+Imprim.): {num(tot_e['margen_bruto_opcion_c_pct'])} %</div>
    </div>
  </div>

  <h2>5. Optimización de Barras Comerciales (6 m / 12 m)</h2>
  <div class="notes-box">
    <ul>{barras_html}</ul>
  </div>

  <h2>6. Supuestos Técnicos, Fiscalidad y Riesgos de Control</h2>
  <div class="notes-box">
    <ul>{riesgos_html}</ul>
  </div>

  <div class="footer-note">
    Estudio Técnico Confidencial · {e['marca_comercial']} ({e['razon_social']}) · No entregar al cliente
  </div>
</body>
</html>"""

    html_path = os.path.join(BASE_DIR, "presupuesto-interno-tecnico.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] HTML Interno guardado: {html_path}")
    return html_path


# -------------------------------------------------------------------------
# 4. CONVERSIÓN HTML → PDF CON CHROME HEADLESS
# -------------------------------------------------------------------------
def convert_html_to_pdf(html_path, pdf_path):
    cmd = [
        CHROME_PATH,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_path}",
        html_path,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode == 0 and os.path.exists(pdf_path):
        print(f"[OK] PDF generado: {pdf_path}")
    else:
        print(f"[ERROR] Error al generar PDF {pdf_path}: {res.stderr}")


# -------------------------------------------------------------------------
# 5. README.MD DEL EXPEDIENTE
# -------------------------------------------------------------------------
def create_readme():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    t = DATA["totales_economicos"]
    tot_e = DATA["escandallo_interno"]["totales_escandallo"]

    rows_md = ""
    for item in DATA["partidas_cliente"]:
        rows_md += f"| {item['num']} | {item['codigo_partida']} | {item['concepto']} | {num(item['cantidad'])} | {item['unidad']} | {eur(item['precio_unitario'])} | {eur(item['importe'])} |\n"

    md = f"""# Presupuesto {p['codigo']} — {p['titulo']}

## Datos Generales
- **Código de Proyecto:** {p['codigo']}
- **Referencia:** {p['referencia']}
- **Cliente Fiscal:** {c['nombre_fiscal']} (SIRET: {c['siret']})
- **Domicilio Fiscal:** {c['domicilio']}, {c['codigo_postal']} {c['poblacion']} ({c['pais']})
- **Dirección Facultativa / Contacto:** {c['arquitecto_contacto']} · {c['email']} · {c['telefonos']}
- **Dirección de Obra (Entrega):** {c['destino_obra']}
- **Fecha:** {p['fecha']}
- **Validez:** {p['validez_dias']} días naturales
- **Plazo de Entrega:** {p['plazo_entrega']}

---

## Alcance Técnico Solicitado
Suministro de **12 perfiles metálicos laminados en caliente UPN** (acero estructural S275JR según UNE-EN 10025-2 / DIN 1026-1), cortados a medida en taller, desbarbados, identificados por pórtico y transportados a pie de obra en Son Vitamina (Alaior):
- **P-21:** 2 UPN 80 de 1.830 mm (3,66 ml · 31,62 kg)
- **P-12:** 2 UPN 120 de 2.420 mm (4,84 ml · 64,86 kg)
- **P-04:** 2 UPN 120 de 4.930 mm (9,86 ml · 132,12 kg)
- **P-23:** 2 UPN 140 de 2.200 mm (4,40 ml · 70,40 kg)
- **P-25:** 2 UPN 140 de 3.520 mm (7,04 ml · 112,64 kg)
- **P-20:** 2 UPN 140 de 3.540 mm (7,08 ml · 113,28 kg)

- **Longitud neta total:** {num(tot_e['longitud_neta_ml'])} ml
- **Peso neto total:** {num(tot_e['peso_neto_kg'])} kg
- **Superficie total de tratamiento (si se opta por imprimación):** {num(tot_e['superficie_m2'])} m²

---

## Resumen Económico para el Cliente (Opción B — Base Solicitada)

| Nº | Código | Concepto | Cant. | Ud. | Precio (€) | Importe (€) |
|:--:|:--:|---|:--:|:--:|---:|---:|
{rows_md}| | | **Subtotal Material (12 perfiles UPN):** | | | | **{eur(t['subtotal_material'])}** |
| | | **Transporte a Obra (Son Vitamina, Alaior):** | | | | **{eur(t['subtotal_transporte'])}** |
| | | **BASE IMPONIBLE TOTAL:** | | | | **{eur(t['base_imponible'])}** |
| | | **I.V.A. (21%):** | | | | **{eur(t['iva_importe'])}** |
| | | **TOTAL PRESUPUESTO (I.V.A. Inc.):** | | | | **{eur(t['total_presupuesto'])}** |

### Modalidades Alternativas
- **Opción A (Solo material, recogida en taller Sant Lluís):** 1.700,00 € + IVA = **2.057,00 €**
- **Opción B (Base: Material + Transporte a Son Vitamina):** 1.880,00 € + IVA = **2.274,80 €**
- **Opción C (Recomendada Menorca: Material + Imprimación Epoxi 2C sin horno + Transporte):** 2.120,00 € + IVA = **2.565,20 €** (Suplemento imprimación: +240,00 € + IVA)

---

## Escandallo Interno y Rentabilidad (Uso Confidencial)
- **Coste Directo Materiales, Mermas y Logística:** {eur(tot_e['coste_materiales_y_logistica'])}
- **Coste Mano de Obra Taller ({num(tot_e['horas_totales'])} h a 30,00 €/h):** {eur(tot_e['coste_mano_obra'])}
- **Coste Directo Total Base:** **{eur(tot_e['coste_directo_total'])}**
- **Precio Venta Base (Sin IVA):** **{eur(tot_e['precio_venta_total'])}**
- **Beneficio Bruto Base:** **+{eur(tot_e['margen_bruto_euros'])}** (**{num(tot_e['margen_bruto_porcentaje'])}%** s/venta)
- **Opción C con Imprimación Epoxi 2C:** Coste directo {eur(tot_e['coste_directo_opcion_c'])} · Venta {eur(tot_e['precio_venta_opcion_c'])} · Beneficio **+{eur(tot_e['margen_bruto_opcion_c_euros'])}** (**{num(tot_e['margen_bruto_opcion_c_pct'])}%** s/venta)

---

## Archivos Generados en el Expediente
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
# 6. PROPUESTA DE EMAIL LISTA PARA ENVIAR AL CLIENTE / ARQUITECTO
# -------------------------------------------------------------------------
def create_email_draft():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    t = DATA["totales_economicos"]
    e = DATA["emisor"]

    email_md = f"""# Propuesta de Email para el Cliente

**Para:** {c['email']}  
**Asunto:** Presupuesto {p['codigo']} — Suministro de 12 Perfiles UPN Cortados a Medida y Transporte · Obra Son Vitamina (Alaior)  
**Adjuntos:** `presupuesto-cliente.pdf`

---

Buenos días Carlos,

En atención a su solicitud, le adjuntamos nuestro presupuesto formal **{p['codigo']}** a nombre de **SARL HSP ALICE** para el suministro de los **12 perfiles metálicos laminados UPN** (acero estructural S275JR), cortados a medida, desbarbados e identificados por pórtico, junto con el transporte a pie de obra en **C. de la Muntanya, 159, Son Vitamina (Alaior)**.

### Resumen del Suministro (12 perfiles · 36,88 ml · 524,92 kg netos):
- **P-21:** 2 UPN 80 de 1.830 mm — 110,00 € (55,00 €/ud)
- **P-12:** 2 UPN 120 de 2.420 mm — 210,00 € (105,00 €/ud)
- **P-04:** 2 UPN 120 de 4.930 mm — 430,00 € (215,00 €/ud)
- **P-23:** 2 UPN 140 de 2.200 mm — 230,00 € (115,00 €/ud)
- **P-25:** 2 UPN 140 de 3.520 mm — 360,00 € (180,00 €/ud)
- **P-20:** 2 UPN 140 de 3.540 mm — 360,00 € (180,00 €/ud)

### Resumen Económico:
- **Material cortado a medida (12 perfiles UPN):** **1.700,00 €**
- **Transporte de ida en camión a pie de obra (Son Vitamina, Alaior):** **180,00 €**
- **Base Imponible Total:** **{eur(t['base_imponible'])}**
- **I.V.A. (21%):** {eur(t['iva_importe'])}
- **Total Presupuesto (I.V.A. incluido):** **{eur(t['total_presupuesto'])}**

### Suplemento Opcional Recomendado (Ambiente Marino de Menorca):
- **Imprimación antioxidante epoxi fosfatante 2C en taller (con preparación mecánica St 3, secado al aire):** **+240,00 € + IVA** (+290,40 € IVA inc.), quedando la opción completa con imprimación y transporte en **2.120,00 € + IVA (2.565,20 € IVA inc.)**.

### Notas Técnicas y Administrativas:
- **Plazo de entrega estimado:** {p['plazo_entrega']}.
- **Validez de la oferta:** {p['validez_dias']} días naturales · **Forma de pago:** {p['forma_pago']}.
- Si además precisaran algún mecanizado en taller (taladrado de almas para cosido con varillas roscadas o soldadura de presillas entre parejas de UPN), indíquennos el detalle y se lo valoramos de inmediato.
- Para la emisión de la factura definitiva a nombre de SARL HSP ALICE (al ser una entrega en Menorca sujeta al 21% de IVA español), les agradeceríamos facilitarnos el **Nº de IVA intracomunitario (TVA FR...)** o NIF español de la sociedad al confirmar el pedido.

Quedamos a su entera disposición para cualquier consulta o ajuste.

Un cordial saludo,

**{e['contacto']}**  
{e['marca_comercial']}  
{e['razon_social']} · CIF {e['cif']}  
Tel: {e['telefono']} · Móvil/WhatsApp: {e['movil']}  
{e['email']} · {e['web']}  
{e['domicilio']} · {e['codigo_postal']} {e['localidad']} (Menorca)
"""

    email_path = os.path.join(BASE_DIR, "respuesta-email-cliente.md")
    with open(email_path, "w", encoding="utf-8") as f:
        f.write(email_md)
    print(f"[OK] Borrador email guardado: {email_path}")
    return email_path


if __name__ == "__main__":
    create_excel()
    cli_html = create_cliente_html()
    int_html = create_interno_html()
    convert_html_to_pdf(cli_html, os.path.join(BASE_DIR, "presupuesto-cliente.pdf"))
    convert_html_to_pdf(int_html, os.path.join(BASE_DIR, "presupuesto-interno-tecnico.pdf"))
    create_readme()
    create_email_draft()
    print("[FIN] Todos los documentos de P-2026-0069 generados correctamente.")
