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
EXCEL_FILENAME = "Presupuesto_P2026_0068_Puerta_Cochera_3H_Cristina_Llabres.xlsx"


def eur(val):
    return f"{val:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def num_es(val, dec=2):
    fmt = f"{{:,.{dec}f}}"
    return fmt.format(val).replace(",", "X").replace(".", ",").replace("X", ".")


# -------------------------------------------------------------------------
# GENERACIÓN DE EXCEL CON FÓRMULAS ACTIVAS (3 HOJAS)
# -------------------------------------------------------------------------
def create_excel():
    wb = Workbook()

    NAVY = "0F172A"
    GOLD = "0284C7"
    FOREST = "1E4631"
    SLATE_LIGHT = "F8FAFC"
    SUBHEADER_FILL = "E2E8F0"
    TOTAL_FILL = "E0F2FE"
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
    m_ori = DATA["medidas_orientativas"]

    # -------------------------------------------------------------
    # HOJA 1: PRESUPUESTO CLIENTE (PARTIDAS + CUADRO COMPARATIVO)
    # -------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "Presupuesto Cliente"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "ALUFAC — CARPINTERÍA DE ALUMINIO, PVC Y CERRAMIENTOS · MENORCA"
    ws1["A1"].font = font_title
    ws1["A2"] = "DIXIS RECURSOS Y SOLUCIONES S.L. · CIF: B57825432 · Av. Circunval·lació 11, 07710 Sant Lluís (Menorca) · www.alufac.es"
    ws1["A2"].font = font_sub

    ws1["A4"] = f"PRESUPUESTO ORIENTATIVO: {p['codigo']} · Ref. Solicitud: {p['referencia']}"
    ws1["A4"].font = font_sec

    meta_rows = [
        ("Cliente:", f"{c['nombre_fiscal']} · DNI: {c['nif']}", "Fecha:", p["fecha"]),
        ("Dirección Obra:", c["direccion_obra"], "Validez:", f"{p['validez_dias']} días naturales"),
        ("Teléfono / Email:", f"{c['telefono']} · {c['email']}", "Plazo Fabricación:", p["plazo_entrega"]),
        ("Medidas Orient.:", f"{m_ori['ancho_total_mm']} × {m_ori['alto_previsto_mm']} mm (3 hojas: 790+800+790 mm)", "Forma de Pago:", p["forma_pago"])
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
    ws1[f"A{curr_row}"] = "1. DESGLOSE DE PARTIDAS (OPCIONES DE MATERIAL + SERVICIOS COMUNES + SUPLEMENTO VIDRIO)"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1

    headers_ws1 = ["Nº", "Código", "Concepto y Descripción Técnica", "Ud.", "Cantidad", "Precio Unit. (€)", "Importe (€)"]
    for idx, h in enumerate(headers_ws1, 1):
        cell = ws1.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 2, 4] else "left" if idx == 3 else "right", vertical="center")
    ws1.row_dimensions[curr_row].height = 22

    curr_row += 1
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
            if item["opcion"] == "A":
                cell.fill = fill_green
            elif item["opcion"] == "OPCIONAL":
                cell.fill = fill_tot
            elif r % 2 == 0:
                cell.fill = fill_alt

        ws1.row_dimensions[r].height = 92 if item["opcion"] in ["A", "B"] else 62
        curr_row += 1

    # Cuadro Comparativo de Opciones con Fórmulas Vivas
    curr_row += 1
    ws1[f"A{curr_row}"] = "2. CUADRO COMPARATIVO DE OPCIONES LLAVE EN MANO (ES CASTELL · TODO INCLUIDO)"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1

    comp_headers = ["Opción / Configuración", "Partidas Incluidas", "Base Imponible (€)", "I.V.A. 21% (€)", "Total IVA Inc. (€)"]
    ws1.merge_cells(f"A{curr_row}:C{curr_row}")
    ws1[f"A{curr_row}"] = comp_headers[0]
    ws1[f"D{curr_row}"] = comp_headers[1]
    ws1[f"E{curr_row}"] = comp_headers[2]
    ws1[f"F{curr_row}"] = comp_headers[3]
    ws1[f"G{curr_row}"] = comp_headers[4]
    for col_idx in range(1, 8):
        cell = ws1.cell(row=curr_row, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if col_idx == 4 else "right" if col_idx >= 5 else "left")
    curr_row += 1

    r_alu = row_by_code["PTA-ALU-3H"]
    r_pvc = row_by_code["PTA-PVC-3H"]
    r_dem = row_by_code["DEM-RET-MAD"]
    r_mon = row_by_code["TRA-MON-ESC"]
    r_vid = row_by_code["OPT-VID-TRA"]

    comp_defs = [
        ("A1", "Opción A1 — Aluminio RPT Qualicoat Seaside (Ciega · sin vidrio) [RECOMENDADA]", "01-A + 02 + 03", f"=G{r_alu}+G{r_dem}+G{r_mon}", True),
        ("A2", "Opción A2 — Aluminio RPT Qualicoat Seaside + 3 Ventanas Translúcidas [RECOMENDADA CON LUZ]", "01-A + 02 + 03 + 04", f"=G{r_alu}+G{r_dem}+G{r_mon}+G{r_vid}", True),
        ("B1", "Opción B1 — PVC Cortizo A 70 Foliado Verde (Ciega · sin vidrio)*", "01-B + 02 + 03", f"=G{r_pvc}+G{r_dem}+G{r_mon}", False),
        ("B2", "Opción B2 — PVC Cortizo A 70 Foliado Verde + 3 Ventanas Translúcidas*", "01-B + 02 + 03 + 04", f"=G{r_pvc}+G{r_dem}+G{r_mon}+G{r_vid}", False),
    ]

    comp_rows = {}
    for code, lbl, incl, f_base, is_rec in comp_defs:
        r = curr_row
        comp_rows[code] = r
        ws1.merge_cells(f"A{r}:C{r}")
        ws1[f"A{r}"] = lbl
        ws1[f"A{r}"].font = font_bold if is_rec else font_reg
        ws1[f"D{r}"] = incl
        ws1[f"D{r}"].alignment = Alignment(horizontal="center")
        ws1[f"D{r}"].font = font_reg
        ws1[f"E{r}"] = f_base
        ws1[f"E{r}"].number_format = "#,##0.00 €"
        ws1[f"E{r}"].alignment = Alignment(horizontal="right")
        ws1[f"E{r}"].font = font_bold if is_rec else font_reg
        ws1[f"F{r}"] = f"=ROUND(E{r}*0.21, 2)"
        ws1[f"F{r}"].number_format = "#,##0.00 €"
        ws1[f"F{r}"].alignment = Alignment(horizontal="right")
        ws1[f"F{r}"].font = font_reg
        ws1[f"G{r}"] = f"=E{r}+F{r}"
        ws1[f"G{r}"].number_format = "#,##0.00 €"
        ws1[f"G{r}"].alignment = Alignment(horizontal="right")
        ws1[f"G{r}"].font = font_tot_gold if code == "A2" else font_bold

        for col_idx in range(1, 8):
            cell = ws1.cell(row=r, column=col_idx)
            cell.border = border_thin
            if code == "A2":
                cell.fill = fill_tot
            elif code == "A1":
                cell.fill = fill_green
            elif r % 2 == 0:
                cell.fill = fill_alt
        curr_row += 1

    # Nota PVC Blanco
    r = curr_row
    ws1.merge_cells(f"A{r}:G{r}")
    ws1[f"A{r}"] = "*Nota alternativa en PVC Blanco estándar por ambas caras: reducción orientativa de -390,00 € sobre la Base Imponible (B1 Blanco: 3.210,00 € + IVA = 3.884,10 € | B2 Blanco + Vidrio: 3.660,00 € + IVA = 4.428,60 €)."
    ws1[f"A{r}"].font = Font(name="Segoe UI", size=8.5, italic=True, color=FOREST)
    curr_row += 2

    ws1[f"A{curr_row}"] = "CONDICIONES TÉCNICAS, RECOMENDACIÓN Y EXCLUSIONES:"
    ws1[f"A{curr_row}"].font = font_bold
    curr_row += 1
    conds = [
        "1. Presupuesto orientativo calculado sobre medidas aproximadas (2.390 × 2.050 mm). Incluye visita técnica de medición definitiva sin coste adicional al confirmar interés.",
        "2. Coordinación de obra: La toma de medidas definitiva debe realizarse una vez definida la cota exacta del nuevo ensolado del porche (+3 cm) para asegurar holgura y cierre perfecto.",
        "3. Recomendación técnica ALUFAC: Para puertas de cochera de 3 hojas (1+2 plegables) en Menorca, recomendamos Aluminio RPT Qualicoat Seaside (Opción A) por su mayor rigidez, menor peso por hoja y ausencia de dilataciones en tonos oscuros.",
        "4. Exclusiones: Trabajos de albañilería/ensolado del porche, saneamiento de mochetas dañadas al retirar el marco antiguo, pintura de paramentos o permisos municipales si procedieran.",
        "5. Condiciones comerciales: Validez 30 días naturales · Forma de pago: 100% a la aceptación del presupuesto · Plazo fabricación: 4-6 semanas desde medición definitiva · Garantía oficial según normativa vigente."
    ]
    for txt in conds:
        ws1[f"A{curr_row}"] = txt
        ws1[f"A{curr_row}"].font = font_reg
        curr_row += 1

    col_widths_ws1 = {1: 8, 2: 15, 3: 64, 4: 18, 5: 16, 6: 16, 7: 17}
    for c_idx, w in col_widths_ws1.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 2: ESCANDALLO INTERNO Y MÁRGENES
    # -------------------------------------------------------------
    ws2 = wb.create_sheet(title="Escandallo Interno")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = "ESTUDIO TÉCNICO INTERNO Y ESCANDALLO DE COSTES (USO INTERNO)"
    ws2["A1"].font = font_title
    ws2["A2"] = f"EXPEDIENTE: {p['codigo']} · Ref. {p['referencia']} · {c['nombre_fiscal']} · Es Castell (Menorca)"
    ws2["A2"].font = font_sub

    esc = DATA["escandallo_interno"]

    def add_cost_block(start_r, title, rows_data, subtotal_label):
        r = start_r
        ws2[f"A{r}"] = title
        ws2[f"A{r}"].font = font_sec
        r += 1
        headers = ["Concepto Coste Directo / Mano de Obra", "Ud.", "Cantidad", "Coste Unit. (€)", "Coste Total (€)"]
        for idx, h in enumerate(headers, 1):
            cell = ws2.cell(row=r, column=idx, value=h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center" if idx == 2 else "right" if idx >= 3 else "left")
        r += 1
        first_r = r
        for item in rows_data:
            ws2[f"A{r}"] = item["concepto"]
            ws2[f"A{r}"].font = font_reg
            ws2[f"B{r}"] = item["unidad"]
            ws2[f"B{r}"].alignment = Alignment(horizontal="center")
            ws2[f"B{r}"].font = font_reg
            ws2[f"C{r}"] = item["cantidad"]
            ws2[f"C{r}"].alignment = Alignment(horizontal="right")
            ws2[f"C{r}"].number_format = "#,##0.00"
            ws2[f"C{r}"].font = font_reg
            ws2[f"D{r}"] = item["coste_unitario"]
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
            r += 1
        last_r = r - 1
        ws2[f"D{r}"] = subtotal_label
        ws2[f"D{r}"].font = font_bold
        ws2[f"D{r}"].alignment = Alignment(horizontal="right")
        ws2[f"E{r}"] = f"=SUM(E{first_r}:E{last_r})"
        ws2[f"E{r}"].font = font_bold
        ws2[f"E{r}"].number_format = "#,##0.00 €"
        ws2[f"E{r}"].border = border_thin
        ws2[f"E{r}"].fill = fill_sub
        return r, r + 2

    r_sub_alu, next_r = add_cost_block(4, "1. BLOQUE A — SUMINISTRO Y FABRICACIÓN PUERTA 3 HOJAS ALUMINIO RPT (QUALICOAT SEASIDE)", esc["aluminio_suministro"], "COSTE DIRECTO BLOQUE A:")
    r_sub_pvc, next_r = add_cost_block(next_r, "2. BLOQUE B — SUMINISTRO Y FABRICACIÓN PUERTA 3 HOJAS PVC CORTIZO A 70 (FOLIADO VERDE)", esc["pvc_suministro"], "COSTE DIRECTO BLOQUE B:")
    r_sub_mon, next_r = add_cost_block(next_r, "3. BLOQUE COMÚN — DESMONTAJE, RETIRADA Y MONTAJE EN ES CASTELL", esc["desmontaje_y_montaje"], "COSTE DIRECTO DESM. + MONTAJE:")
    r_sub_vid, next_r = add_cost_block(next_r, "4. BLOQUE OPCIONAL — SUPLEMENTO 3 VENTANAS SUPERIORES VIDRIO TRANSLÚCIDO (3+3.1/16/4)", esc["suplemento_vidrio"], "COSTE DIRECTO VIDRIO:")

    # Tabla Rentabilidad 4 Opciones con Fórmulas Vivas
    ws2[f"A{next_r}"] = "5. RESUMEN DE RENTABILIDAD Y MÁRGENES POR OPCIÓN"
    ws2[f"A{next_r}"].font = font_sec
    next_r += 1

    m_headers = ["Opción Comercial", "Coste Directo (€)", "Precio Venta Base (€)", "Beneficio Bruto (€)", "Margen s/Venta (%)"]
    for idx, h in enumerate(m_headers, 1):
        cell = ws2.cell(row=next_r, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="left" if idx == 1 else "right")
    next_r += 1

    marg_defs = [
        ("A1 — Aluminio RPT (Ciega)", f"=E{r_sub_alu}+E{r_sub_mon}", f"='Presupuesto Cliente'!E{comp_rows['A1']}"),
        ("A2 — Aluminio RPT + 3 Ventanas Translúcidas", f"=E{r_sub_alu}+E{r_sub_mon}+E{r_sub_vid}", f"='Presupuesto Cliente'!E{comp_rows['A2']}"),
        ("B1 — PVC Foliado Verde (Ciega)", f"=E{r_sub_pvc}+E{r_sub_mon}", f"='Presupuesto Cliente'!E{comp_rows['B1']}"),
        ("B2 — PVC Foliado Verde + 3 Ventanas Translúcidas", f"=E{r_sub_pvc}+E{r_sub_mon}+E{r_sub_vid}", f"='Presupuesto Cliente'!E{comp_rows['B2']}"),
    ]

    for lbl, f_cost, f_sale in marg_defs:
        r = next_r
        ws2[f"A{r}"] = lbl
        ws2[f"A{r}"].font = font_bold
        ws2[f"B{r}"] = f_cost
        ws2[f"B{r}"].number_format = "#,##0.00 €"
        ws2[f"B{r}"].alignment = Alignment(horizontal="right")
        ws2[f"B{r}"].font = font_reg
        ws2[f"C{r}"] = f_sale
        ws2[f"C{r}"].number_format = "#,##0.00 €"
        ws2[f"C{r}"].alignment = Alignment(horizontal="right")
        ws2[f"C{r}"].font = font_bold
        ws2[f"D{r}"] = f"=C{r}-B{r}"
        ws2[f"D{r}"].number_format = "#,##0.00 €"
        ws2[f"D{r}"].alignment = Alignment(horizontal="right")
        ws2[f"D{r}"].font = font_tot_gold
        ws2[f"D{r}"].fill = fill_tot
        ws2[f"E{r}"] = f"=D{r}/C{r}"
        ws2[f"E{r}"].number_format = "0.00%"
        ws2[f"E{r}"].alignment = Alignment(horizontal="right")
        ws2[f"E{r}"].font = font_green
        ws2[f"E{r}"].fill = fill_green
        for c_idx in range(1, 6):
            ws2.cell(row=r, column=c_idx).border = border_thin
        next_r += 1

    col_widths_ws2 = {1: 68, 2: 16, 3: 18, 4: 26, 5: 18}
    for c_idx, w in col_widths_ws2.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    excel_path = os.path.join(BASE_DIR, EXCEL_FILENAME)
    wb.save(excel_path)
    print(f"[OK] Excel guardado: {excel_path}")
    return excel_path


# -------------------------------------------------------------------------
# ESQUEMA SVG TÉCNICO COMPARATIVO (PUERTA 3 HOJAS CIEGA vs CON VIDRIO)
# -------------------------------------------------------------------------
def puerta_svg():
    # Helper to draw one 3-leaf door (x0, y0, with_glass)
    def draw_door(x0, title, with_glass=False):
        # Total door box: w=240 (80+80+80), h=148
        y0 = 36
        w_leaf = 78
        h_door = 142
        gap = 2
        green_fill = "#1f4734"
        green_stroke = "#0f291d"
        slat_stroke = "#163526"
        parts = []
        # Title
        parts.append(f'<text x="{x0 + 122}" y="15" font-family="Segoe UI, Arial" font-size="9.5" font-weight="800" fill="#0f172a" text-anchor="middle">{title}</text>')
        # Top width dimension
        parts.append(f'<line x1="{x0}" y1="26" x2="{x0+244}" y2="26" stroke="#0284c7" stroke-width="1"/>')
        parts.append(f'<line x1="{x0}" y1="22" x2="{x0}" y2="30" stroke="#0284c7" stroke-width="1"/>')
        parts.append(f'<line x1="{x0+244}" y1="22" x2="{x0+244}" y2="30" stroke="#0284c7" stroke-width="1"/>')
        parts.append(f'<text x="{x0+122}" y="23.5" font-family="Segoe UI, Arial" font-size="7.5" font-weight="700" fill="#0369a1" text-anchor="middle">Ancho total ≈ 2.390 mm (790 + 800 + 790 mm)</text>')
        # Outer frame
        parts.append(f'<rect x="{x0}" y="{y0}" width="244" height="{h_door}" fill="#0f291d" rx="1"/>')
        # Upper guide rail indicator
        parts.append(f'<rect x="{x0+2}" y="{y0+1}" width="240" height="4" fill="#94a3b8"/>')

        for i in range(3):
            lx = x0 + 4 + i * (w_leaf + gap)
            ly = y0 + 6
            lh = h_door - 10
            # Leaf base
            parts.append(f'<rect x="{lx}" y="{ly}" width="{w_leaf}" height="{lh}" fill="{green_fill}" stroke="{green_stroke}" stroke-width="1"/>')
            # Vertical slats
            for s in range(1, 7):
                sx = lx + s * (w_leaf / 7.0)
                y_slat_start = ly + 48 if with_glass else ly + 3
                parts.append(f'<line x1="{sx:.1f}" y1="{y_slat_start}" x2="{sx:.1f}" y2="{ly+lh-3}" stroke="{slat_stroke}" stroke-width="0.9"/>')
            # Inner stile lines
            parts.append(f'<rect x="{lx+4}" y="{ly+4}" width="{w_leaf-8}" height="{lh-8}" fill="none" stroke="#2d5e46" stroke-width="0.8"/>')

            if with_glass:
                # Upper translucent glass panel
                gx, gy, gw, gh = lx + 7, ly + 8, w_leaf - 14, 38
                parts.append(f'<rect x="{gx}" y="{gy}" width="{gw}" height="{gh}" fill="#dbeafe" fill-opacity="0.88" stroke="#0f291d" stroke-width="1.2"/>')
                # Frost/translucent diagonal hatch lines
                parts.append(f'<line x1="{gx+6}" y1="{gy+gh-5}" x2="{gx+22}" y2="{gy+6}" stroke="#93c5fd" stroke-width="1"/>')
                parts.append(f'<line x1="{gx+18}" y1="{gy+gh-5}" x2="{gx+38}" y2="{gy+6}" stroke="#93c5fd" stroke-width="1"/>')
                parts.append(f'<line x1="{gx+34}" y1="{gy+gh-5}" x2="{gx+52}" y2="{gy+6}" stroke="#93c5fd" stroke-width="1"/>')
                parts.append(f'<text x="{gx+gw/2}" y="{gy+gh/2+2.5}" font-family="Segoe UI, Arial" font-size="6.2" font-weight="700" fill="#1e3a8a" text-anchor="middle">3+3.1 MATE</text>')

            # Opening convention dashed triangles (vista exterior)
            if i == 0:
                # Hinged on left jamb
                parts.append(f'<polyline points="{lx+w_leaf-3},{ly+10} {lx+4},{ly+lh/2} {lx+w_leaf-3},{ly+lh-10}" fill="none" stroke="#cbd5e1" stroke-width="0.8" stroke-dasharray="3,2"/>')
                parts.append(f'<text x="{lx+w_leaf/2}" y="{ly+lh-6}" font-family="Segoe UI, Arial" font-size="6.2" fill="#e2e8f0" text-anchor="middle">H1 · 790 (Batiente)</text>')
            elif i == 1:
                # Hinged to leaf 3 (folds right) + daily pedestrian lock on left side
                parts.append(f'<polyline points="{lx+4},{ly+10} {lx+w_leaf-3},{ly+lh/2} {lx+4},{ly+lh-10}" fill="none" stroke="#fef08a" stroke-width="0.9" stroke-dasharray="3,2"/>')
                # Handle + lock on left side of center leaf
                parts.append(f'<rect x="{lx+4}" y="{ly+lh/2-8}" width="3.5" height="16" fill="#e2e8f0" rx="1"/>')
                parts.append(f'<line x1="{lx+6}" y1="{ly+lh/2}" x2="{lx+14}" y2="{ly+lh/2}" stroke="#e2e8f0" stroke-width="2" stroke-linecap="round"/>')
                parts.append(f'<text x="{lx+w_leaf/2}" y="{ly+lh-6}" font-family="Segoe UI, Arial" font-size="6.2" font-weight="700" fill="#fef08a" text-anchor="middle">H2 · 800 (Paso)</text>')
            else:
                # Hinged on right jamb (folds with leaf 2)
                parts.append(f'<polyline points="{lx+4},{ly+10} {lx+w_leaf-3},{ly+lh/2} {lx+4},{ly+lh-10}" fill="none" stroke="#cbd5e1" stroke-width="0.8" stroke-dasharray="3,2"/>')
                parts.append(f'<text x="{lx+w_leaf/2}" y="{ly+lh-6}" font-family="Segoe UI, Arial" font-size="6.2" fill="#e2e8f0" text-anchor="middle">H3 · 790 (Plegable)</text>')

        # Floor level note (+3 cm new tile)
        fy = y0 + h_door
        parts.append(f'<line x1="{x0-8}" y1="{fy}" x2="{x0+252}" y2="{fy}" stroke="#475569" stroke-width="1.3" stroke-dasharray="5,3"/>')
        parts.append(f'<text x="{x0+122}" y="{fy+11}" font-family="Segoe UI, Arial" font-size="6.8" fill="#475569" text-anchor="middle">Nuevo pavimento porche (+3 cm) · Paso sin carril elevado</text>')
        return "\n".join(parts)

    return f"""
    <svg viewBox="0 0 680 206" width="100%" height="126" xmlns="http://www.w3.org/2000/svg" style="background:#f8fafc;border:1px solid #cbd5e1;border-radius:4px;">
      <!-- Cota altura izquierda -->
      <line x1="28" y1="36" x2="28" y2="178" stroke="#0f172a" stroke-width="1.1"/>
      <line x1="23" y1="36" x2="33" y2="36" stroke="#0f172a" stroke-width="1.1"/>
      <line x1="23" y1="178" x2="33" y2="178" stroke="#0f172a" stroke-width="1.1"/>
      <text x="17" y="109" font-family="Segoe UI, Arial" font-size="8.2" font-weight="700" fill="#0f172a" text-anchor="middle" transform="rotate(-90 17,109)">Alto ≈ 2.050 mm</text>

      {draw_door(48, "DISEÑO BASE — CIEGA (DUELAS VERTICALES · RAL 6009)", with_glass=False)}

      <!-- Separador central -->
      <line x1="340" y1="16" x2="340" y2="191" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="4,3"/>

      {draw_door(368, "CON SUPLEMENTO OPCIONAL — 3 VENTANAS TRANSLÚCIDAS", with_glass=True)}

      <!-- Nota pie convención vista -->
      <text x="340" y="201" font-family="Segoe UI, Arial" font-size="6.4" fill="#64748b" text-anchor="middle">Esquema orientativo · Vista exterior · Configuración 1+2 hojas (sentido de apertura y dimensiones exactas a confirmar en visita técnica)</text>
    </svg>
    """


# -------------------------------------------------------------------------
# GENERACIÓN DE HTML CLIENTE (A4 LIMPIO)
# -------------------------------------------------------------------------
def create_cliente_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    m = DATA["medidas_orientativas"]
    nb = DATA["nota_pvc_blanco"]

    items_html = ""
    for item in DATA["partidas_cliente"]:
        row_cls = ""
        if item["opcion"] == "A":
            row_cls = ' class="row-rec"'
        elif item["opcion"] == "OPCIONAL":
            row_cls = ' class="row-opt"'
        items_html += f"""
        <tr{row_cls}>
          <td class="center bold">{item['num']}</td>
          <td class="center code">{item['codigo_partida']}</td>
          <td>
            <strong>{item['concepto']}</strong>
            <span class="desc">{item['descripcion']}</span>
          </td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num_es(item['cantidad'], 0)}</td>
          <td class="right bold">{eur(item['importe'])}</td>
        </tr>
        """

    comp_html = ""
    for op in DATA["comparativa_opciones"]:
        cls = ' class="opt-hl"' if op["codigo"] == "A2" else (' class="opt-rec"' if op["codigo"] == "A1" else "")
        badge = ' <span class="badge-rec">RECOMENDADA</span>' if op["recomendada"] else ""
        comp_html += f"""
        <tr{cls}>
          <td><strong>{op['opcion']}</strong>{badge}</td>
          <td class="right">{eur(op['suministro'])}</td>
          <td class="right">{eur(op['desmontaje'] + op['montaje'])}</td>
          <td class="right">{eur(op['vidrio']) if op['vidrio'] > 0 else '—'}</td>
          <td class="right bold">{eur(op['base_imponible'])}</td>
          <td class="right">{eur(op['iva'])}</td>
          <td class="right bold grand-cell">{eur(op['total_iva_inc'])}</td>
        </tr>
        """

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>ALUFAC · Presupuesto {p['codigo']} ({p['referencia']}) — Puerta Cochera 3 Hojas · {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 6mm 9mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.4pt; line-height: 1.2; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #0284c7; padding-bottom: 4px; margin-bottom: 4.5px; }}
    .brand-group {{ display: flex; flex-direction: column; align-items: flex-start; gap: 1px; }}
    .logo {{ height: 32px; width: auto; display: block; }}
    .subbrand {{ font-size: 6.9pt; color: #0369a1; font-weight: 700; letter-spacing: 0.02em; }}
    .company-info {{ text-align: right; font-size: 6.8pt; color: #475569; line-height: 1.18; }}
    .company-info strong {{ color: #0f172a; }}
    h1 {{ font-size: 9pt; color: #0f172a; margin: 0 0 3.5px 0; font-weight: 800; text-transform: uppercase; }}
    .banner-ori {{ background: #f0f9ff; border-left: 3.5px solid #0284c7; padding: 3px 7px; font-size: 7pt; margin-bottom: 4.5px; color: #0c4a6e; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 4.5px; font-size: 7pt; }}
    table.meta td {{ padding: 2px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 14.5%; color: #334155; }}
    .diagram-wrap {{ margin-bottom: 4.5px; }}
    table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 5px; }}
    table.items th {{ background: #0f172a; color: #fff; padding: 3px 4.5px; font-size: 7.1pt; text-align: left; }}
    table.items td {{ padding: 2.8px 4.5px; border-bottom: 1px solid #cbd5e1; vertical-align: top; font-size: 6.9pt; }}
    table.items tr.row-rec td {{ background: #f0fdf4; }}
    table.items tr.row-opt td {{ background: #f0f9ff; }}
    .desc {{ font-size: 6.35pt; color: #475569; margin-top: 1px; line-height: 1.15; display: block; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .code {{ font-family: monospace; font-size: 6.6pt; color: #0369a1; font-weight: 700; white-space: nowrap; }}
    .sec-title {{ font-size: 7.5pt; font-weight: 800; color: #0f172a; text-transform: uppercase; margin: 3px 0 2.5px 0; letter-spacing: 0.03em; }}
    table.comp {{ width: 100%; border-collapse: collapse; font-size: 6.9pt; margin-bottom: 3px; }}
    table.comp th {{ background: #0369a1; color: #fff; padding: 2.8px 4.5px; text-align: left; }}
    table.comp td {{ padding: 2.8px 4.5px; border: 1px solid #cbd5e1; }}
    table.comp tr.opt-rec td {{ background: #f0fdf4; }}
    table.comp tr.opt-hl td {{ background: #e0f2fe; }}
    .grand-cell {{ color: #0f172a; font-size: 7.4pt; }}
    .badge-rec {{ display: inline-block; background: #0284c7; color: #fff; font-size: 5.5pt; padding: 0.5px 3.5px; border-radius: 2px; font-weight: 700; vertical-align: middle; margin-left: 3px; }}
    .note-pvc {{ font-size: 6.45pt; color: #0c4a6e; background: #f8fafc; border: 1px dashed #94a3b8; padding: 2.5px 6px; margin-bottom: 4.5px; border-radius: 3px; }}
    .conds {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4px 6.5px; font-size: 6.45pt; line-height: 1.18; }}
    .conds h3 {{ margin: 0 0 2px 0; font-size: 7pt; color: #0369a1; text-transform: uppercase; letter-spacing: 0.04em; }}
    .conds-grid {{ display: grid; grid-template-columns: 1.08fr 0.92fr; gap: 8px; }}
    .conds ul {{ margin: 1px 0 0 12px; padding: 0; }}
    .conds li {{ margin-bottom: 1px; }}
    .footer-note {{ margin-top: 3.5px; font-size: 6.2pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2px; }}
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

  <h1>PRESUPUESTO ORIENTATIVO {p['codigo']} — PUERTA DE COCHERA 3 HOJAS (ALUMINIO RPT vs PVC)</h1>
  <div class="banner-ori">
    <strong>PRESUPUESTO ORIENTATIVO ({p['referencia']}):</strong> Calculado sobre medidas aproximadas facilitadas ({m['ancho_total_mm']} × {m['alto_previsto_mm']} mm tras ensolado +3 cm). Si los importes encajan con vuestro presupuesto, realizaremos <strong>visita técnica gratuita de medición definitiva en Es Castell</strong> coordinada con el pavimento del porche antes de confirmar fabricación.
  </div>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente</td>
      <td><strong>{c['nombre_fiscal']}</strong> · DNI: <strong>{c['nif']}</strong></td>
      <td class="lbl">Presupuesto / Ref.</td>
      <td><strong>{p['codigo']}</strong> · {p['referencia']}</td>
    </tr>
    <tr>
      <td class="lbl">Dirección Obra</td>
      <td>{c['direccion_obra']}</td>
      <td class="lbl">Fecha / Validez</td>
      <td>{p['fecha']} · {p['validez_dias']} días</td>
    </tr>
    <tr>
      <td class="lbl">Contacto</td>
      <td>Tel: {c['telefono']} · {c['email']}</td>
      <td class="lbl">Plazo Estimado</td>
      <td>{p['plazo_entrega']}</td>
    </tr>
    <tr>
      <td class="lbl">Forma de Pago</td>
      <td>{p['forma_pago']}</td>
      <td class="lbl">Montaje Previsto</td>
      <td>{p['plazo_montaje']} (todo incluido en Es Castell)</td>
    </tr>
  </table>

  <div class="diagram-wrap">
    {puerta_svg()}
  </div>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:5.5%">Nº</th>
        <th class="center" style="width:12%">Código</th>
        <th style="width:63.5%">Concepto y Descripción Técnica</th>
        <th class="center" style="width:4.5%">Ud.</th>
        <th class="right" style="width:4.5%">Cant.</th>
        <th class="right" style="width:10%">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {items_html}
    </tbody>
  </table>

  <div class="sec-title">Resumen Comparativo de Opciones — Llave en Mano Instalado en Es Castell</div>
  <table class="comp">
    <thead>
      <tr>
        <th style="width:43.5%">Configuración Elegida</th>
        <th class="right" style="width:9.5%">Puerta</th>
        <th class="right" style="width:9.5%">Ret.+Mont.</th>
        <th class="right" style="width:8%">Vidrios</th>
        <th class="right" style="width:10%">Base Imp.</th>
        <th class="right" style="width:8.5%">IVA 21%</th>
        <th class="right" style="width:11%">TOTAL (€)</th>
      </tr>
    </thead>
    <tbody>
      {comp_html}
    </tbody>
  </table>

  <div class="note-pvc">
    <strong>*Alternativa económica en PVC Blanco (2 caras):</strong> Si en la Opción B se eligiera PVC en acabado <strong>Blanco estándar</strong> en lugar de foliado verde oscuro, se aplica una reducción orientativa de <strong>-390,00 €</strong> sobre Base Imponible → <strong>B1 Blanco ciega: {eur(nb['base_b1_blanco'])} + IVA ({eur(nb['total_b1_blanco'])})</strong> · <strong>B2 Blanco + 3 ventanas: {eur(nb['base_b2_blanco'])} + IVA ({eur(nb['total_b2_blanco'])})</strong>.
  </div>

  <div class="conds">
    <h3>Recomendación Técnica para Es Castell (Menorca), Incluidos y Exclusiones</h3>
    <div class="conds-grid">
      <div>
        <strong>Por qué recomendamos Aluminio RPT (Opción A) en 3 hojas:</strong>
        <ul>
          <li><strong>Estabilidad en 3 hojas (1+2):</strong> Menor peso por hoja y mayor rigidez estructural que el PVC reforzado, evitando descuelgues y dilataciones térmicas en colores oscuros (Verde RAL 6009).</li>
          <li><strong>Ambiente marino (Es Castell):</strong> Aluminio con lacado certificado <strong>Qualicoat Seaside</strong>, tornillería/anclajes inoxidables A4 y sellado con polímero MS marino.</li>
          <li><strong>Incluye todo:</strong> Replanteo in situ, desmontaje y retirada a punto limpio de la puerta de madera, puerta completa a medida, transporte, montaje, regulación y sellado perimetral.</li>
        </ul>
      </div>
      <div>
        <strong>Coordinación con obra y exclusiones:</strong>
        <ul>
          <li><strong>Ensolado del porche (+3 cm):</strong> Tomaremos medidas definitivas una vez fijada la cota del pavimento nuevo (o tras ensolar) para garantizar holgura exacta y apertura sin roces.</li>
          <li><strong>Sentido de apertura y color:</strong> A confirmar en visita técnica (apertura interior/exterior, tono RAL exacto y tamaño de las 3 ventanas translúcidas si se eligen).</li>
          <li><strong>Exclusiones:</strong> Trabajos de albañilería, ensolado del porche, reparación de mochetas dañadas al extraer el marco antiguo, pintura de paredes y licencias municipales.</li>
        </ul>
      </div>
    </div>
  </div>

  <div class="footer-note">
    Documento emitido por <strong>{e['marca_comercial']}</strong> ({e['submarca']}) · {e['razon_social']} · CIF {e['cif']} · Tel / WhatsApp: {e['movil']} · {e['email']} · {e['web']}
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
    esc = DATA["escandallo_interno"]

    def render_table(rows, sub_label):
        trs = ""
        tot = 0.0
        for m in rows:
            tot += m["coste_total"]
            trs += f"""
            <tr>
              <td>{m['concepto']}</td>
              <td class="center">{m['unidad']}</td>
              <td class="right">{num_es(m['cantidad'])}</td>
              <td class="right">{eur(m['coste_unitario'])}</td>
              <td class="right bold">{eur(m['coste_total'])}</td>
            </tr>"""
        trs += f"""
            <tr class="subrow">
              <td colspan="4" class="right bold">{sub_label}</td>
              <td class="right bold">{eur(tot)}</td>
            </tr>"""
        return trs

    marg_rows = ""
    for r in esc["resumen_margenes"]:
        marg_rows += f"""
        <tr>
          <td><strong>{r['codigo']} — {r['opcion']}</strong></td>
          <td class="right">{eur(r['coste_directo'])}</td>
          <td class="right bold">{eur(r['precio_venta'])}</td>
          <td class="right bold" style="color:#b45309;">{eur(r['beneficio_euros'])}</td>
          <td class="right bold" style="color:#15803d;background:#dcfce7;">{num_es(r['margen_sobre_venta_pct'])}%</td>
        </tr>"""

    risks_html = "".join(f"<li>{rk}</li>" for rk in esc["supuestos_y_riesgos"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Estudio Técnico Interno {p['codigo']} ({p['referencia']}) — {c['nombre_fiscal']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 7mm 10mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.4pt; line-height: 1.22; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2.5px solid #991b1b; padding-bottom: 4px; margin-bottom: 6px; }}
    .title {{ font-size: 10.5pt; font-weight: 800; color: #991b1b; }}
    .badge {{ background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; padding: 2px 7px; border-radius: 3px; font-weight: 700; font-size: 7pt; }}
    .meta {{ background: #f8fafc; border: 1px solid #cbd5e1; padding: 4px 7px; margin-bottom: 6px; font-size: 7.1pt; border-radius: 3px; }}
    h2 {{ font-size: 7.8pt; color: #0f172a; border-left: 3px solid #0284c7; padding-left: 5px; margin: 6px 0 3px 0; text-transform: uppercase; }}
    table {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 7pt; }}
    th {{ background: #0f172a; color: #fff; padding: 2.8px 5px; text-align: left; }}
    td {{ padding: 2.5px 5px; border-bottom: 1px solid #cbd5e1; }}
    tr.subrow td {{ background: #e2e8f0; border-top: 1px solid #94a3b8; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .risks {{ background: #fffbeb; border: 1px solid #fde68a; border-left: 3.5px solid #d97706; padding: 4.5px 7px; font-size: 6.8pt; border-radius: 3px; margin-top: 5px; }}
    .risks ul {{ margin: 2px 0 0 13px; padding: 0; }}
    .risks li {{ margin-bottom: 1.5px; }}
  </style>
</head>
<body>
  <div class="header">
    <div>
      <div class="title">ESTUDIO TÉCNICO INTERNO Y ESCANDALLO — {p['codigo']}</div>
      <div style="font-size:7pt;color:#475569;">Ref. correo: {p['referencia']} · {c['nombre_fiscal']} (DNI {c['nif']}) · {c['direccion_obra']}</div>
    </div>
    <div class="badge">USO INTERNO ALUFAC / DIXIS — NO ENVIAR AL CLIENTE</div>
  </div>

  <div class="meta">
    <strong>Medidas orientativas:</strong> 2.390 × 2.050 mm (4,90 m² · 3 hojas: 790+800+790 mm tras recrecido porche +3 cm) ·
    <strong>Tarifa MO Carpintería Aluminio/PVC:</strong> 35,00 €/h ·
    <strong>Ambiente:</strong> Es Castell (C4 marino, Qualicoat Seaside obligatorio) ·
    <strong>IVA:</strong> 21% (materiales &gt; 40% de base imponible, art. 91 LIVA).
  </div>

  <h2>1. Bloque A — Coste Directo Puerta 3 Hojas Aluminio RPT (Lacado RAL 6009 Qualicoat Seaside)</h2>
  <table>
    <thead><tr><th>Concepto</th><th class="center" style="width:6%">Ud.</th><th class="right" style="width:9%">Cant.</th><th class="right" style="width:12%">Coste Ud.</th><th class="right" style="width:13%">Total (€)</th></tr></thead>
    <tbody>{render_table(esc["aluminio_suministro"], "SUBTOTAL COSTE DIRECTO ALUMINIO (CIEGA):")}</tbody>
  </table>

  <h2>2. Bloque B — Coste Directo Puerta 3 Hojas PVC Cortizo A 70 (Foliado Verde)</h2>
  <table>
    <thead><tr><th>Concepto</th><th class="center" style="width:6%">Ud.</th><th class="right" style="width:9%">Cant.</th><th class="right" style="width:12%">Coste Ud.</th><th class="right" style="width:13%">Total (€)</th></tr></thead>
    <tbody>{render_table(esc["pvc_suministro"], "SUBTOTAL COSTE DIRECTO PVC FOLIADO VERDE (CIEGA):")}</tbody>
  </table>

  <h2>3. Bloque Común — Desmontaje Puerta Madera, Retirada y Montaje en Es Castell</h2>
  <table>
    <thead><tr><th>Concepto</th><th class="center" style="width:6%">Ud.</th><th class="right" style="width:9%">Cant.</th><th class="right" style="width:12%">Coste Ud.</th><th class="right" style="width:13%">Total (€)</th></tr></thead>
    <tbody>{render_table(esc["desmontaje_y_montaje"], "SUBTOTAL COSTE DIRECTO DESMONTAJE + MONTAJE:")}</tbody>
  </table>

  <h2>4. Bloque Opcional — Suplemento 3 Ventanas Superiores Vidrio Translúcido 3+3.1 Mate / 16 / 4</h2>
  <table>
    <thead><tr><th>Concepto</th><th class="center" style="width:6%">Ud.</th><th class="right" style="width:9%">Cant.</th><th class="right" style="width:12%">Coste Ud.</th><th class="right" style="width:13%">Total (€)</th></tr></thead>
    <tbody>{render_table(esc["suplemento_vidrio"], "SUBTOTAL COSTE DIRECTO SUPLEMENTO VIDRIO:")}</tbody>
  </table>

  <h2>5. Cuadro de Rentabilidad y Márgenes Comerciales (Base Imponible sin IVA)</h2>
  <table>
    <thead>
      <tr>
        <th>Opción Comercial</th>
        <th class="right" style="width:15%">Coste Directo</th>
        <th class="right" style="width:15%">Precio Venta</th>
        <th class="right" style="width:15%">Beneficio (€)</th>
        <th class="right" style="width:14%">Margen s/Venta</th>
      </tr>
    </thead>
    <tbody>{marg_rows}</tbody>
  </table>

  <div class="risks">
    <strong>SUPUESTOS, RIESGOS TÉCNICOS Y CHECKLIST DE VISITA A OBRA (ES CASTELL):</strong>
    <ul>{risks_html}</ul>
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
        file_url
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
    print("[FIN] Todos los documentos de P-2026-0068 generados correctamente.")
