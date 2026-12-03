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
EXCEL_FILENAME = "Presupuesto_P2026_0070_Cubierta_Chapa_FV_Flotante_Ciutadella_MPolo.xlsx"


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
    WARN_FILL = "FFFBEB"

    fill_header = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    fill_sub = PatternFill(start_color=SUBHEADER_FILL, end_color=SUBHEADER_FILL, fill_type="solid")
    fill_alt = PatternFill(start_color=SLATE_LIGHT, end_color=SLATE_LIGHT, fill_type="solid")
    fill_tot = PatternFill(start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid")
    fill_green = PatternFill(start_color=GREEN_LIGHT, end_color=GREEN_LIGHT, fill_type="solid")
    fill_warn = PatternFill(start_color=WARN_FILL, end_color=WARN_FILL, fill_type="solid")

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

    ws1["A4"] = f"PRESUPUESTO {p['codigo']} — {p['subcapitulo'].upper()} ({p['proyecto_oficial']})"
    ws1["A4"].font = font_sec

    meta_rows = [
        ("Cliente:", f"{c['nombre_fiscal']} · {c['domicilio']}, {c['codigo_postal']} {c['poblacion']}", "Fecha:", p["fecha"]),
        ("Contacto / Att.:", f"{c['contacto']} · {c['email']} · {c['telefono_movil']}", "Validez:", f"{p['validez_dias']} días naturales"),
        ("Obra / Promotor:", f"{p['lugar_obra']} · Promotor: {p['promotor']}", "Expediente:", p["expediente_proyecto"]),
        ("Plazo Estimado:", p["plazo_entrega"], "Forma de Pago:", p["forma_pago"]),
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
        ws1.row_dimensions[curr_row].height = 22 if curr_row == 9 else 18
        curr_row += 1

    curr_row += 1

    headers_ws1 = ["Nº", "Código Proyecto", "Concepto y Descripción Técnica", "Ud.", "Medición", "Precio Unit. (€)", "Importe (€)"]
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
        ws1[f"B{r}"].font = font_bold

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

        ws1.row_dimensions[r].height = 68
        curr_row += 1

    end_items_row = curr_row - 1

    curr_row += 1
    r_sub = curr_row
    ws1[f"E{r_sub}"] = "BASE IMPONIBLE SUBCAPÍTULO 2.5.1.2:"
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

    # Notas y Condiciones
    curr_row += 2
    ws1[f"A{curr_row}"] = "OBSERVACIONES TÉCNICAS, INCLUIDOS Y EXCLUSIONES:"
    ws1[f"A{curr_row}"].font = font_sec
    curr_row += 1
    notas_cli = [
        "1. Alcance: Suministro completo, fabricación, galvanizado en caliente (2.5.1.2.1), transporte a Menorca/Ciutadella y montaje llave en mano del Subcapítulo 2.5.1.2 (Planos 08A y 08B).",
        "2. Nota medición partida 2.5.1.2.5: Se presupuesta la medición oficial de proyecto (16,00 m²). En el Plano 08A (Vista B-B') las 16 planchas de separación inversor-batería se acotan de 1,00×1,65 m (26,40 m²); la medición final se certificará según superficie realmente ejecutada al precio unitario ofertado.",
        "3. Nota perfil cubierta partida 2.5.1.2.4: Valorado conforme a proyecto en chapa grecada autoportante galv. prelacada blanca e=1,00 mm, h=200 mm, ancho 910 mm (material bajo pedido a fábrica peninsular). Disponible alternativa técnica optimizada previa aprobación de D.F.",
        "4. Ambiente Menorca y tornillería: Estructura íntegramente galvanizada en caliente (UNE-EN ISO 1461) / conformado galvanizado / chapa prelacada, con la totalidad de la tornillería y anclajes en acero galvanizado (sin par galvánico).",
        "5. Exclusiones: Obra civil (soleras, bancadas, muros de bloque, zunchos, falsa cubierta de teja), puntos singulares/remates de cubierta, instalación eléctrica/fijación de inversores y baterías, ensayos externos y licencias.",
        f"6. Validez: {p['validez_dias']} días naturales · Forma de pago: {p['forma_pago']}."
    ]
    for nt in notas_cli:
        ws1[f"A{curr_row}"] = nt
        ws1.merge_cells(f"A{curr_row}:G{curr_row}")
        ws1[f"A{curr_row}"].font = font_reg
        ws1[f"A{curr_row}"].alignment = Alignment(wrap_text=True)
        ws1.row_dimensions[curr_row].height = 24 if len(nt) > 130 else 16
        curr_row += 1

    col_widths_ws1 = {1: 6, 2: 15, 3: 62, 4: 8, 5: 13, 6: 16, 7: 17}
    for c_idx, w in col_widths_ws1.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 2: MEDICIONES DE PROYECTO
    # -------------------------------------------------------------
    ws_m = wb.create_sheet(title="Mediciones Proyecto")
    ws_m.views.sheetView[0].showGridLines = True

    ws_m["A1"] = "DESGLOSE DE MEDICIONES DE PROYECTO — SUBCAPÍTULO 2.5.1.2 (PLANOS 08A Y 08B)"
    ws_m["A1"].font = font_title
    ws_m["A2"] = f"{p['codigo']} · {p['proyecto_oficial']} · Exp. {p['expediente_proyecto']}"
    ws_m["A2"].font = font_sub

    headers_m = ["Código", "Partida / Línea de Medición", "Ud.", "Uds.", "Largo (m)", "Ancho / kg/m", "Parcial", "PVP Unit. (€)", "Importe (€)"]
    for idx, h in enumerate(headers_m, 1):
        cell = ws_m.cell(row=4, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 3, 4] else "left" if idx == 2 else "right", vertical="center")
    ws_m.row_dimensions[4].height = 22

    rm = 5
    start_m = rm
    for item in DATA["partidas_cliente"]:
        for mline in item["mediciones"]:
            ws_m[f"A{rm}"] = item["codigo_partida"]
            ws_m[f"A{rm}"].alignment = Alignment(horizontal="center")
            ws_m[f"A{rm}"].font = font_bold

            ws_m[f"B{rm}"] = f"{item['concepto']} — {mline['detalle']}"
            ws_m[f"B{rm}"].font = font_reg
            ws_m[f"B{rm}"].alignment = Alignment(wrap_text=True)

            ws_m[f"C{rm}"] = item["unidad"]
            ws_m[f"C{rm}"].alignment = Alignment(horizontal="center")
            ws_m[f"C{rm}"].font = font_reg

            ws_m[f"D{rm}"] = mline["uds"]
            ws_m[f"D{rm}"].alignment = Alignment(horizontal="center")
            ws_m[f"D{rm}"].number_format = "#,##0"
            ws_m[f"D{rm}"].font = font_reg

            ws_m[f"E{rm}"] = mline["largo"]
            ws_m[f"E{rm}"].number_format = "0.000"
            ws_m[f"E{rm}"].font = font_reg

            ws_m[f"F{rm}"] = mline["ancho_o_kgm"]
            ws_m[f"F{rm}"].number_format = "0.000"
            ws_m[f"F{rm}"].font = font_reg

            ws_m[f"G{rm}"] = f"=ROUND(D{rm}*E{rm}*F{rm}, 3)"
            ws_m[f"G{rm}"].number_format = "#,##0.000"
            ws_m[f"G{rm}"].font = font_bold

            ws_m[f"H{rm}"] = item["precio_unitario"]
            ws_m[f"H{rm}"].number_format = "#,##0.00 €"
            ws_m[f"H{rm}"].font = font_reg

            ws_m[f"I{rm}"] = f"=ROUND(G{rm}*H{rm}, 2)"
            ws_m[f"I{rm}"].number_format = "#,##0.00 €"
            ws_m[f"I{rm}"].font = font_bold

            for c_idx in range(1, 10):
                ws_m.cell(row=rm, column=c_idx).border = border_thin
                if rm % 2 == 0:
                    ws_m.cell(row=rm, column=c_idx).fill = fill_alt
            ws_m.row_dimensions[rm].height = 26
            rm += 1

    end_m = rm - 1
    ws_m[f"G{rm}"] = "TOTAL SUBCAPÍTULO 2.5.1.2:"
    ws_m.merge_cells(f"G{rm}:H{rm}")
    ws_m[f"G{rm}"].font = font_tot
    ws_m[f"G{rm}"].alignment = Alignment(horizontal="right")
    ws_m[f"I{rm}"] = f"=SUM(I{start_m}:I{end_m})"
    ws_m[f"I{rm}"].font = font_tot_gold
    ws_m[f"I{rm}"].fill = fill_tot
    ws_m[f"I{rm}"].number_format = "#,##0.00 €"
    ws_m[f"I{rm}"].border = border_total

    rm += 2
    ws_m[f"A{rm}"] = "ALERTA TÉCNICA DE MEDICIÓN (PLANO 08A — VISTA B-B'):"
    ws_m[f"A{rm}"].font = font_sub
    rm += 1
    ws_m[f"A{rm}"] = "En el Plano 08A (Vista B-B') se indica: 'Plancha metálica 1,00×1,65 m para separación física inversor-batería'. Para los 16 inversores instalados en la caseta, esto supone 16 × 1,65 m² = 26,40 m² reales frente a los 16,00 m² que figuran en las mediciones de proyecto (+10,40 m²). Si se ejecutaran 26,40 m² al precio unitario de 120,00 €/m², dicha partida sumaría 3.168,00 € + IVA (+1.248,00 € + IVA)."
    ws_m.merge_cells(f"A{rm}:I{rm}")
    ws_m[f"A{rm}"].font = font_reg
    ws_m[f"A{rm}"].fill = fill_warn
    ws_m[f"A{rm}"].alignment = Alignment(wrap_text=True)
    ws_m.row_dimensions[rm].height = 38

    col_widths_m = {1: 12, 2: 56, 3: 7, 4: 8, 5: 11, 6: 13, 7: 13, 8: 14, 9: 15}
    for c_idx, w in col_widths_m.items():
        ws_m.column_dimensions[get_column_letter(c_idx)].width = w

    # -------------------------------------------------------------
    # HOJA 3: ESCANDALLO INTERNO Y RENTABILIDAD
    # -------------------------------------------------------------
    ws2 = wb.create_sheet(title="Escandallo Interno")
    ws2.views.sheetView[0].showGridLines = True

    ws2["A1"] = "ESTUDIO TÉCNICO INTERNO Y ESCANDALLO DE COSTES (USO CONFIDENCIAL)"
    ws2["A1"].font = font_title
    ws2["A2"] = f"PROYECTO: {p['codigo']} · {p['referencia']} · Cliente: {c['nombre_fiscal']} · Obra: Bassa de Ciutadella"
    ws2["A2"].font = font_sub

    # Tabla 1: Resumen por Partida
    ws2["A4"] = "1. RENTABILIDAD POR PARTIDA (COSTE DIRECTO VS VENTA)"
    ws2["A4"].font = font_sec
    h_res = ["Código", "Partida", "Ud.", "Medición", "Coste Unit.", "Coste Total", "PVP Unit.", "Venta Total", "Margen (€)", "Margen (%)"]
    for idx, h in enumerate(h_res, 1):
        cell = ws2.cell(row=5, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 3] else "left" if idx == 2 else "right")

    r_res = 6
    start_res = r_res
    for idx_i, item in enumerate(DATA["partidas_cliente"]):
        cli_row = start_items_row + idx_i
        ws2[f"A{r_res}"] = item["codigo_partida"]
        ws2[f"A{r_res}"].alignment = Alignment(horizontal="center")
        ws2[f"A{r_res}"].font = font_bold
        ws2[f"B{r_res}"] = item["concepto"]
        ws2[f"B{r_res}"].font = font_reg
        ws2[f"C{r_res}"] = item["unidad"]
        ws2[f"C{r_res}"].alignment = Alignment(horizontal="center")
        ws2[f"C{r_res}"].font = font_reg
        ws2[f"D{r_res}"] = f"='Presupuesto Cliente'!E{cli_row}"
        ws2[f"D{r_res}"].number_format = "#,##0.00"
        ws2[f"D{r_res}"].font = font_reg
        ws2[f"E{r_res}"] = f"=ROUND(F{r_res}/D{r_res}, 2)"
        ws2[f"E{r_res}"].number_format = "#,##0.00 €"
        ws2[f"E{r_res}"].font = font_reg
        ws2[f"F{r_res}"] = item["coste_total"]
        ws2[f"F{r_res}"].number_format = "#,##0.00 €"
        ws2[f"F{r_res}"].font = font_bold
        ws2[f"G{r_res}"] = f"='Presupuesto Cliente'!F{cli_row}"
        ws2[f"G{r_res}"].number_format = "#,##0.00 €"
        ws2[f"G{r_res}"].font = font_reg
        ws2[f"H{r_res}"] = f"='Presupuesto Cliente'!G{cli_row}"
        ws2[f"H{r_res}"].number_format = "#,##0.00 €"
        ws2[f"H{r_res}"].font = font_bold
        ws2[f"I{r_res}"] = f"=H{r_res}-F{r_res}"
        ws2[f"I{r_res}"].number_format = "#,##0.00 €"
        ws2[f"I{r_res}"].font = font_tot_gold
        ws2[f"J{r_res}"] = f"=I{r_res}/H{r_res}"
        ws2[f"J{r_res}"].number_format = "0.00%"
        ws2[f"J{r_res}"].font = font_green
        for c_idx in range(1, 11):
            ws2.cell(row=r_res, column=c_idx).border = border_thin
            if r_res % 2 == 0:
                ws2.cell(row=r_res, column=c_idx).fill = fill_alt
        r_res += 1

    end_res = r_res - 1
    ws2[f"B{r_res}"] = "TOTAL SUBCAPÍTULO 2.5.1.2"
    ws2[f"B{r_res}"].font = font_tot
    ws2[f"F{r_res}"] = f"=SUM(F{start_res}:F{end_res})"
    ws2[f"F{r_res}"].number_format = "#,##0.00 €"
    ws2[f"H{r_res}"] = f"=SUM(H{start_res}:H{end_res})"
    ws2[f"H{r_res}"].number_format = "#,##0.00 €"
    ws2[f"I{r_res}"] = f"=H{r_res}-F{r_res}"
    ws2[f"I{r_res}"].number_format = "#,##0.00 €"
    ws2[f"J{r_res}"] = f"=I{r_res}/H{r_res}"
    ws2[f"J{r_res}"].number_format = "0.00%"
    for c_idx in range(1, 11):
        cell = ws2.cell(row=r_res, column=c_idx)
        cell.font = font_tot
        cell.fill = fill_tot
        cell.border = border_total

    # Tabla 2: Materiales, Galvanizado y Logística
    curr_row = r_res + 2
    ws2[f"A{curr_row}"] = "2. DESGLOSE DE MATERIALES, GALVANIZADO, ANCLAJES, LOGÍSTICA Y MEDIOS AUXILIARES"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    headers_mat = ["Partida", "Concepto Material / Galvanizado / Logística", "Ud.", "Cantidad", "Coste Unit. (€)", "Coste Total (€)"]
    for idx, h in enumerate(headers_mat, 1):
        cell = ws2.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 3] else "right" if idx >= 4 else "left")

    curr_row += 1
    start_mat_row = curr_row
    for m in DATA["escandallo_interno"]["materiales_y_logistica"]:
        r = curr_row
        ws2[f"A{r}"] = m["partida"]
        ws2[f"A{r}"].alignment = Alignment(horizontal="center")
        ws2[f"A{r}"].font = font_bold
        ws2[f"B{r}"] = m["concepto"]
        ws2[f"B{r}"].font = font_reg
        ws2[f"C{r}"] = m["unidad"]
        ws2[f"C{r}"].alignment = Alignment(horizontal="center")
        ws2[f"C{r}"].font = font_reg
        ws2[f"D{r}"] = m["cantidad"]
        ws2[f"D{r}"].number_format = "#,##0.00"
        ws2[f"D{r}"].font = font_reg
        ws2[f"E{r}"] = m["coste_unitario"]
        ws2[f"E{r}"].number_format = "#,##0.00 €"
        ws2[f"E{r}"].font = font_reg
        ws2[f"F{r}"] = f"=ROUND(D{r}*E{r}, 2)"
        ws2[f"F{r}"].number_format = "#,##0.00 €"
        ws2[f"F{r}"].font = font_bold
        for c_idx in range(1, 7):
            ws2.cell(row=r, column=c_idx).border = border_thin
            if r % 2 == 0:
                ws2.cell(row=r, column=c_idx).fill = fill_alt
        curr_row += 1

    end_mat_row = curr_row - 1
    r_tot_mat = curr_row
    ws2[f"E{r_tot_mat}"] = "SUBTOTAL MATERIALES Y LOGÍSTICA:"
    ws2[f"E{r_tot_mat}"].font = font_bold
    ws2[f"E{r_tot_mat}"].alignment = Alignment(horizontal="right")
    ws2[f"F{r_tot_mat}"] = f"=SUM(F{start_mat_row}:F{end_mat_row})"
    ws2[f"F{r_tot_mat}"].font = font_bold
    ws2[f"F{r_tot_mat}"].number_format = "#,##0.00 €"
    ws2[f"F{r_tot_mat}"].border = border_thin
    ws2[f"F{r_tot_mat}"].fill = fill_sub

    # Tabla 3: Mano de Obra
    curr_row += 2
    ws2[f"A{curr_row}"] = "3. MANO DE OBRA DIRECTA (TALLER HAM 30,00 €/h · MONTAJE OBRA CIUTADELLA 35,00 €/h)"
    ws2[f"A{curr_row}"].font = font_sec
    curr_row += 1

    headers_mo = ["Partida", "Operación de Taller / Montaje en Obra", "Tipo", "Horas", "Tarifa (€/h)", "Coste Total (€)"]
    for idx, h in enumerate(headers_mo, 1):
        cell = ws2.cell(row=curr_row, column=idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center" if idx in [1, 3] else "right" if idx >= 4 else "left")

    curr_row += 1
    start_mo_row = curr_row
    for mo in DATA["escandallo_interno"]["mano_obra"]:
        r = curr_row
        ws2[f"A{r}"] = mo["partida"]
        ws2[f"A{r}"].alignment = Alignment(horizontal="center")
        ws2[f"A{r}"].font = font_bold
        ws2[f"B{r}"] = mo["concepto"]
        ws2[f"B{r}"].font = font_reg
        ws2[f"C{r}"] = mo["tipo"]
        ws2[f"C{r}"].alignment = Alignment(horizontal="center")
        ws2[f"C{r}"].font = font_reg
        ws2[f"D{r}"] = mo["horas"]
        ws2[f"D{r}"].number_format = "#,##0.00"
        ws2[f"D{r}"].font = font_reg
        ws2[f"E{r}"] = mo["tarifa_hora"]
        ws2[f"E{r}"].number_format = "#,##0.00 €"
        ws2[f"E{r}"].font = font_reg
        ws2[f"F{r}"] = f"=ROUND(D{r}*E{r}, 2)"
        ws2[f"F{r}"].number_format = "#,##0.00 €"
        ws2[f"F{r}"].font = font_bold
        for c_idx in range(1, 7):
            ws2.cell(row=r, column=c_idx).border = border_thin
            if r % 2 == 0:
                ws2.cell(row=r, column=c_idx).fill = fill_alt
        curr_row += 1

    end_mo_row = curr_row - 1
    r_tot_mo = curr_row
    ws2[f"D{r_tot_mo}"] = f"=SUM(D{start_mo_row}:D{end_mo_row})"
    ws2[f"D{r_tot_mo}"].font = font_bold
    ws2[f"D{r_tot_mo}"].number_format = "#,##0.00"
    ws2[f"E{r_tot_mo}"] = "SUBTOTAL MANO DE OBRA:"
    ws2[f"E{r_tot_mo}"].font = font_bold
    ws2[f"E{r_tot_mo}"].alignment = Alignment(horizontal="right")
    ws2[f"F{r_tot_mo}"] = f"=SUM(F{start_mo_row}:F{end_mo_row})"
    ws2[f"F{r_tot_mo}"].font = font_bold
    ws2[f"F{r_tot_mo}"].number_format = "#,##0.00 €"
    ws2[f"F{r_tot_mo}"].border = border_thin
    ws2[f"F{r_tot_mo}"].fill = fill_sub

    # Comprobación Global
    curr_row += 2
    ws2[f"E{curr_row}"] = "COSTE DIRECTO GLOBAL (MAT+MO):"
    ws2[f"E{curr_row}"].font = font_bold
    ws2[f"E{curr_row}"].alignment = Alignment(horizontal="right")
    ws2[f"F{curr_row}"] = f"=F{r_tot_mat}+F{r_tot_mo}"
    ws2[f"F{curr_row}"].font = font_bold
    ws2[f"F{curr_row}"].number_format = "#,##0.00 €"
    ws2[f"F{curr_row}"].border = border_thin
    r_c_dir = curr_row

    curr_row += 1
    ws2[f"E{curr_row}"] = "BASE IMPONIBLE VENTA (Sin IVA):"
    ws2[f"E{curr_row}"].font = font_bold
    ws2[f"E{curr_row}"].alignment = Alignment(horizontal="right")
    ws2[f"F{curr_row}"] = f"='Presupuesto Cliente'!G{r_sub}"
    ws2[f"F{curr_row}"].font = font_bold
    ws2[f"F{curr_row}"].number_format = "#,##0.00 €"
    ws2[f"F{curr_row}"].border = border_thin
    r_p_vta = curr_row

    curr_row += 1
    ws2[f"E{curr_row}"] = "BENEFICIO BRUTO GLOBAL (€):"
    ws2[f"E{curr_row}"].font = font_tot_gold
    ws2[f"E{curr_row}"].alignment = Alignment(horizontal="right")
    ws2[f"F{curr_row}"] = f"=F{r_p_vta}-F{r_c_dir}"
    ws2[f"F{curr_row}"].font = font_tot_gold
    ws2[f"F{curr_row}"].fill = fill_tot
    ws2[f"F{curr_row}"].number_format = "#,##0.00 €"
    ws2[f"F{curr_row}"].border = border_thin
    r_b_bru = curr_row

    curr_row += 1
    ws2[f"E{curr_row}"] = "MARGEN BRUTO S/ VENTA (%):"
    ws2[f"E{curr_row}"].font = font_green
    ws2[f"E{curr_row}"].alignment = Alignment(horizontal="right")
    ws2[f"F{curr_row}"] = f"=F{r_b_bru}/F{r_p_vta}"
    ws2[f"F{curr_row}"].font = font_green
    ws2[f"F{curr_row}"].fill = fill_green
    ws2[f"F{curr_row}"].number_format = "0.00%"
    ws2[f"F{curr_row}"].border = border_total

    col_widths_ws2 = {1: 11, 2: 58, 3: 9, 4: 11, 5: 22, 6: 15, 7: 12, 8: 14, 9: 13, 10: 11}
    for c_idx, w in col_widths_ws2.items():
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    excel_path = os.path.join(BASE_DIR, EXCEL_FILENAME)
    wb.save(excel_path)
    print(f"[OK] Excel guardado: {excel_path}")
    return excel_path


# -------------------------------------------------------------------------
# 2. GENERACIÓN DE HTML CLIENTE (LIMPIO, A4)
# -------------------------------------------------------------------------
def create_cliente_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    t = DATA["totales_economicos"]
    cond = DATA["condiciones_cliente"]

    items_html = ""
    for item in DATA["partidas_cliente"]:
        med_lines = " · ".join(
            f"{m['detalle']}: {m['uds']} uds × {num(m['largo'])} m × {num(m['ancho_o_kgm'])} {m['unidad_factor']} = {num(m['parcial'])} {item['unidad']}"
            for m in item["mediciones"]
        )
        items_html += f"""
        <tr>
          <td class="center bold">{item['num']}</td>
          <td class="center code">{item['codigo_partida']}</td>
          <td>
            <strong>{item['concepto']}</strong>
            <span class="desc">{item['descripcion']}</span>
            <span class="med-note">Medición proyecto: {med_lines}</span>
          </td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num(item['cantidad'])}</td>
          <td class="right">{eur(item['precio_unitario'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
        </tr>
        """

    inc_html = "".join(f"<li>{x}</li>" for x in cond["incluidos"])
    noinc_html = "".join(f"<li>{x}</li>" for x in cond["no_incluidos"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Presupuesto {p['codigo']} — Subcapítulo 2.5.1.2 Cubierta Interior de Chapa · {c['nombre_comercial']}</title>
  <style>
    @page {{ size: A4 portrait; margin: 5.5mm 9mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.0pt; line-height: 1.16; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.2px solid #0f172a; padding-bottom: 3.5px; margin-bottom: 4px; }}
    .brand-group {{ display: flex; align-items: center; gap: 9px; }}
    .logo {{ width: 32px; height: 32px; filter: brightness(0) saturate(100%); }}
    .subbrand {{ font-size: 6.7pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 6.6pt; color: #475569; line-height: 1.18; }}
    h1 {{ font-size: 8.4pt; color: #0f172a; margin: 0 0 3px 0; font-weight: 800; text-transform: uppercase; }}
    .banner-def {{ background: #f0fdf4; border-left: 3.5px solid #16a34a; padding: 3px 7px; font-size: 6.7pt; margin-bottom: 4px; color: #166534; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 6.8pt; }}
    table.meta td {{ padding: 1.8px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 15%; color: #334155; }}
    table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; }}
    table.items th {{ background: #0f172a; color: #fff; padding: 2.8px 4.5px; font-size: 6.8pt; text-align: left; }}
    table.items td {{ padding: 2.3px 4.5px; border-bottom: 1px solid #cbd5e1; vertical-align: top; font-size: 6.65pt; }}
    .desc {{ font-size: 6.25pt; color: #475569; margin-top: 1px; line-height: 1.14; display: block; }}
    .med-note {{ font-size: 6.1pt; color: #0f4c81; margin-top: 1px; display: block; font-style: italic; }}
    .center {{ text-align: center; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .code {{ font-family: monospace; font-size: 6.6pt; color: #b45309; font-weight: 700; white-space: nowrap; }}
    .bottom-grid {{ display: grid; grid-template-columns: 1.25fr 0.75fr; gap: 7px; align-items: start; margin-bottom: 4px; break-inside: avoid; page-break-inside: avoid; }}
    .opt-box {{ background: #fffbeb; border: 1px solid #f59e0b; border-left: 3.5px solid #b45309; border-radius: 3px; padding: 3.8px 6.5px; font-size: 6.45pt; line-height: 1.18; }}
    .opt-box h4 {{ margin: 0 0 1.5px 0; font-size: 6.8pt; color: #92400e; text-transform: uppercase; }}
    table.totals {{ width: 100%; border-collapse: collapse; }}
    table.totals td {{ padding: 2.5px 6px; border: 1px solid #cbd5e1; font-size: 7.2pt; }}
    table.totals .base-row {{ background: #e2e8f0; font-weight: 700; }}
    table.totals .grand {{ background: #fef3c7; font-weight: 800; font-size: 8.3pt; color: #0f172a; }}
    .conds {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 3.8px 6.5px; font-size: 6.45pt; break-inside: avoid; page-break-inside: avoid; }}
    .conds h3 {{ margin: 0 0 2px 0; font-size: 6.85pt; color: #0f172a; text-transform: uppercase; letter-spacing: 0.04em; }}
    .conds-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }}
    .conds ul {{ margin: 1px 0 0 12px; padding: 0; }}
    .conds li {{ margin-bottom: 1.1px; }}
    .footer-note {{ margin-top: 3px; font-size: 6.3pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2px; }}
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

  <h1>PRESUPUESTO {p['codigo']} — SUBCAPÍTULO 2.5.1.2: CUBIERTA INTERIOR DE CHAPA (FV FLOTANTE BASSA CIUTADELLA)</h1>
  <div class="banner-def">
    <strong>ALCANCE:</strong> Suministro completo, fabricación, galvanizado en caliente (UNE-EN ISO 1461), transporte a obra y montaje llave en mano del Subcapítulo <strong>2.5.1.2.- Cubierta interior de chapa</strong> (5 partidas: pilares y soportes de inversores, estructuras metálicas ligeras de cubierta central y perimetral, cubierta de chapa autoportante h=200 mm e=1,00 mm y planchas de aislamiento de inversores) para la caseta de inversores y baterías según <strong>Planos 08A y 08B</strong>.
  </div>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente</td>
      <td><strong>{c['nombre_fiscal']}</strong> · {c['domicilio']}, {c['codigo_postal']} {c['poblacion']}</td>
      <td class="lbl">Presupuesto Nº</td>
      <td><strong>{p['codigo']}</strong></td>
    </tr>
    <tr>
      <td class="lbl">Att. / Contacto</td>
      <td><strong>{c['contacto']}</strong> · {c['email']} · Tel. {c['telefono_movil']}</td>
      <td class="lbl">Fecha Emisión</td>
      <td>{p['fecha']}</td>
    </tr>
    <tr>
      <td class="lbl">Proyecto / Promotor</td>
      <td>{p['proyecto_oficial']} · <strong>{p['promotor']}</strong></td>
      <td class="lbl">Validez Oferta</td>
      <td>{p['validez_dias']} días naturales</td>
    </tr>
    <tr>
      <td class="lbl">Emplazamiento Obra</td>
      <td><strong>{p['lugar_obra']}</strong> (Exp. {p['expediente_proyecto']})</td>
      <td class="lbl">Plazo Estimado</td>
      <td>4-5 sem. fabr. + 2 sem. montaje</td>
    </tr>
  </table>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:4%">Nº</th>
        <th class="center" style="width:11%">Código</th>
        <th style="width:55%">Concepto y Descripción Técnica (Mediciones Proyecto IP 245.03)</th>
        <th class="center" style="width:5%">Ud.</th>
        <th class="right" style="width:8%">Medición</th>
        <th class="right" style="width:8%">Precio (€)</th>
        <th class="right" style="width:9%">Importe (€)</th>
      </tr>
    </thead>
    <tbody>
      {items_html}
    </tbody>
  </table>

  <div class="bottom-grid">
    <div class="opt-box">
      <h4>Observaciones Técnicas de Medición y Suministro (Planos 08A / 08B)</h4>
      <strong>1. Criterio de medición partida 2.5.1.2.5:</strong> Ofertada conforme a la medición oficial de proyecto (<strong>16,00 m²</strong>). En el Plano 08A (Vista B-B') se acotan 16 planchas de separación inversor-batería de <strong>1,00×1,65 m (26,40 m²)</strong>; en obra se certificará la superficie realmente ejecutada al precio unitario ofertado (120,00 €/m²).<br>
      <strong>2. Perfil cubierta partida 2.5.1.2.4:</strong> Presupuestado estrictamente según proyecto (chapa grecada autoportante h=200 mm, e=1,00 mm, ancho 910 mm, prelacada blanca, fabricación bajo pedido). Si la D.F. aprobara chapa grecada estándar 42/52 mm sobre las correas previstas, podemos emitir alternativa optimizada en plazo y coste.<br>
      <strong>3. Tornillería y acabado galvanizado:</strong> Solución íntegramente galvanizada en caliente / conformado galvanizado / chapa prelacada, con la totalidad de la tornillería y anclajes en acero galvanizado (no inoxidable).
    </div>
    <table class="totals">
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
      <tr>
        <td colspan="2" style="font-size:6.5pt; color:#475569; background:#f8fafc;">
          <strong>Forma de pago:</strong> {p['forma_pago']}.<br>
          <strong>Validez:</strong> {p['validez_dias']} días naturales desde fecha de emisión.
        </td>
      </tr>
    </table>
  </div>

  <div class="conds">
    <h3>Alcance Incluido y Exclusiones</h3>
    <div class="conds-grid">
      <div>
        <strong>Incluido en el presente presupuesto:</strong>
        <ul>{inc_html}</ul>
      </div>
      <div>
        <strong>No incluido / Exclusiones:</strong>
        <ul>{noinc_html}</ul>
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
# 3. GENERACIÓN DE HTML TÉCNICO INTERNO (CONFIDENCIAL)
# -------------------------------------------------------------------------
def create_interno_html():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    e = DATA["emisor"]
    esc = DATA["escandallo_interno"]
    tot_e = esc["totales_escandallo"]

    res_rows = ""
    for item in DATA["partidas_cliente"]:
        res_rows += f"""
        <tr>
          <td class="center bold">{item['codigo_partida']}</td>
          <td>{item['concepto']}</td>
          <td class="center">{item['unidad']}</td>
          <td class="right">{num(item['cantidad'])}</td>
          <td class="right">{eur(item['coste_unitario'])}</td>
          <td class="right bold">{eur(item['coste_total'])}</td>
          <td class="right">{eur(item['precio_unitario'])}</td>
          <td class="right bold">{eur(item['importe'])}</td>
          <td class="right bold" style="color:#b45309">{eur(item['margen_euros'])}</td>
          <td class="right bold" style="color:#15803d">{num(item['margen_pct'])}%</td>
        </tr>
        """

    mat_rows = ""
    for m in esc["materiales_y_logistica"]:
        mat_rows += f"""
        <tr>
          <td class="center bold">{m['partida']}</td>
          <td>{m['concepto']}</td>
          <td class="center">{m['unidad']}</td>
          <td class="right">{num(m['cantidad'])}</td>
          <td class="right">{eur(m['coste_unitario'])}</td>
          <td class="right bold">{eur(m['coste_total'])}</td>
        </tr>
        """

    mo_rows = ""
    for mo in esc["mano_obra"]:
        mo_rows += f"""
        <tr>
          <td class="center bold">{mo['partida']}</td>
          <td>{mo['concepto']}</td>
          <td class="center">{mo['tipo']}</td>
          <td class="right">{num(mo['horas'])} h</td>
          <td class="right">{eur(mo['tarifa_hora'])}</td>
          <td class="right bold">{eur(mo['coste_total'])}</td>
        </tr>
        """

    alertas_html = "".join(f"<li>{a}</li>" for a in esc["alertas_tecnicas_y_riesgos"])
    provs_html = "".join(f"<li>{pr}</li>" for pr in esc["proveedores_a_confirmar"])

    html = f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Estudio Técnico Interno {p['codigo']} — Subcapítulo 2.5.1.2 FV Flotante Ciutadella ({c['nombre_comercial']})</title>
  <style>
    @page {{ size: A4 portrait; margin: 7mm 9.5mm; }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: 'Segoe UI', Arial, Helvetica, sans-serif; color: #1e293b; margin: 0; font-size: 7.2pt; line-height: 1.18; background: #fff; }}
    .header {{ display: flex; justify-content: space-between; align-items: flex-start; border-bottom: 2.5px solid #b45309; padding-bottom: 4px; margin-bottom: 4px; }}
    .brand-group {{ display: flex; align-items: center; gap: 9px; }}
    .logo {{ width: 32px; height: 32px; filter: brightness(0) saturate(100%); }}
    .subbrand {{ font-size: 6.8pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }}
    .brand {{ font-size: 11pt; font-weight: 800; color: #0f172a; margin-top: 1px; }}
    .company-info {{ text-align: right; font-size: 6.8pt; color: #475569; line-height: 1.2; }}
    .badge-internal {{ background: #fef3c7; border: 1px solid #f59e0b; color: #92400e; font-size: 6.7pt; font-weight: 700; padding: 1.5px 6px; border-radius: 3px; display: inline-block; margin-bottom: 3px; }}
    h1 {{ font-size: 8.6pt; color: #b45309; margin: 0 0 3.5px 0; font-weight: 800; text-transform: uppercase; }}
    table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 6.9pt; }}
    table.meta td {{ padding: 2px 5px; border: 1px solid #cbd5e1; }}
    table.meta td.lbl {{ background: #f1f5f9; font-weight: 700; width: 15%; color: #334155; }}
    h2 {{ font-size: 7.5pt; color: #0f172a; margin: 5px 0 2.5px 0; text-transform: uppercase; border-bottom: 1px solid #cbd5e1; padding-bottom: 1px; }}
    table.data {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 6.65pt; }}
    table.data th {{ background: #0f172a; color: #fff; padding: 2.5px 4px; text-align: left; white-space: nowrap; }}
    table.data td {{ padding: 2px 4px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }}
    .center {{ text-align: center; white-space: nowrap; }}
    .right {{ text-align: right; white-space: nowrap; }}
    .bold {{ font-weight: 700; }}
    .tot-row {{ background: #f1f5f9; font-weight: 700; }}
    .rent-box {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 6px; margin: 4px 0 5px 0; break-inside: avoid; }}
    .rent-card {{ border: 1px solid #cbd5e1; border-radius: 4px; padding: 4.5px; text-align: center; background: #f8fafc; }}
    .rent-card.highlight {{ background: #fef3c7; border-color: #f59e0b; }}
    .rent-card.green {{ background: #f0fdf4; border-color: #16a34a; }}
    .rent-title {{ font-size: 6.3pt; text-transform: uppercase; color: #64748b; font-weight: 700; margin-bottom: 1.5px; }}
    .rent-val {{ font-size: 9.5pt; font-weight: 800; color: #0f172a; }}
    .rent-val.green {{ color: #15803d; }}
    .rent-val.gold {{ color: #b45309; }}
    .rent-sub {{ font-size: 6.2pt; color: #475569; margin-top: 1px; }}
    .notes-box {{ background: #fffbeb; border: 1px solid #f59e0b; border-left: 3.5px solid #b45309; border-radius: 4px; padding: 4px 7px; font-size: 6.65pt; margin-bottom: 4px; break-inside: avoid; }}
    .prov-box {{ background: #f8fafc; border: 1px solid #cbd5e1; border-left: 3.5px solid #0f4c81; border-radius: 4px; padding: 4px 7px; font-size: 6.65pt; margin-bottom: 4px; break-inside: avoid; }}
    .notes-box ul, .prov-box ul {{ margin: 1.5px 0 0 12px; padding: 0; }}
    .notes-box li, .prov-box li {{ margin-bottom: 2px; }}
    .page-break {{ page-break-before: always; }}
    .footer-note {{ margin-top: 3px; font-size: 6.5pt; color: #64748b; text-align: center; border-top: 1px solid #e2e8f0; padding-top: 2px; }}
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
      Sant Lluís · Menorca · Uso Interno Confidencial
    </div>
  </div>

  <span class="badge-internal">USO INTERNO / NO ENTREGAR AL CLIENTE · ESCANDALLO Y ANÁLISIS TÉCNICO DE PLANOS</span>
  <h1>ESTUDIO TÉCNICO INTERNO: {p['codigo']} — SUBCAPÍTULO 2.5.1.2 FV FLOTANTE BASSA CIUTADELLA ({c['nombre_comercial']})</h1>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente / Contacto</td>
      <td><strong>{c['nombre_fiscal']}</strong> · {c['contacto']} ({c['email']} · {c['telefono_movil']})</td>
      <td class="lbl">Código / Fecha</td>
      <td><strong>{p['codigo']}</strong> · {p['fecha']}</td>
    </tr>
    <tr>
      <td class="lbl">Obra / Promotor</td>
      <td>{p['lugar_obra']} · Promotor: {p['promotor']}</td>
      <td class="lbl">Planos Ref.</td>
      <td>{p['expediente_proyecto']}</td>
    </tr>
  </table>

  <div class="rent-box">
    <div class="rent-card">
      <div class="rent-title">Coste Directo Total</div>
      <div class="rent-val">{eur(tot_e['coste_directo_total'])}</div>
      <div class="rent-sub">Mat/Log: {eur(tot_e['coste_materiales_logistica'])} · MO: {eur(tot_e['coste_mo_total'])}</div>
    </div>
    <div class="rent-card">
      <div class="rent-title">Venta Base (Sin IVA)</div>
      <div class="rent-val">{eur(tot_e['precio_venta_total'])}</div>
      <div class="rent-sub">IVA 21% inc.: {eur(DATA['totales_economicos']['total_presupuesto'])}</div>
    </div>
    <div class="rent-card highlight">
      <div class="rent-title">Beneficio Bruto</div>
      <div class="rent-val gold">+{eur(tot_e['margen_bruto_euros'])}</div>
      <div class="rent-sub">{num(tot_e['horas_totales'])} h MO ({num(tot_e['horas_taller'])} h taller + {num(tot_e['horas_montaje'])} h obra)</div>
    </div>
    <div class="rent-card green">
      <div class="rent-title">Margen Bruto s/ Venta</div>
      <div class="rent-val green">{num(tot_e['margen_bruto_porcentaje'])} %</div>
      <div class="rent-sub">Objetivo HAM estructuras: 30-35%</div>
    </div>
  </div>

  <h2>1. Cuadro Comparativo Coste Directo vs. Venta por Partida</h2>
  <table class="data">
    <thead>
      <tr>
        <th class="center">Código</th>
        <th>Concepto</th>
        <th class="center">Ud.</th>
        <th class="right">Medición</th>
        <th class="right">C. Unit.</th>
        <th class="right">C. Total</th>
        <th class="right">PVP Unit.</th>
        <th class="right">Venta Total</th>
        <th class="right">Margen €</th>
        <th class="right">Margen %</th>
      </tr>
    </thead>
    <tbody>
      {res_rows}
      <tr class="tot-row">
        <td colspan="5" class="right">TOTAL SUBCAPÍTULO 2.5.1.2:</td>
        <td class="right">{eur(tot_e['coste_directo_total'])}</td>
        <td></td>
        <td class="right">{eur(tot_e['precio_venta_total'])}</td>
        <td class="right" style="color:#b45309">{eur(tot_e['margen_bruto_euros'])}</td>
        <td class="right" style="color:#15803d">{num(tot_e['margen_bruto_porcentaje'])}%</td>
      </tr>
    </tbody>
  </table>

  <h2>2. Escandallo Detallado de Materiales, Galvanizado en Caliente, Anclajes y Logística</h2>
  <table class="data">
    <thead>
      <tr>
        <th class="center" style="width:10%">Partida</th>
        <th style="width:55%">Concepto Material / Tratamiento / Porte / Medio Auxiliar</th>
        <th class="center" style="width:6%">Ud.</th>
        <th class="right" style="width:9%">Cant.</th>
        <th class="right" style="width:10%">Coste Unit.</th>
        <th class="right" style="width:10%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mat_rows}
      <tr class="tot-row">
        <td colspan="5" class="right">SUBTOTAL MATERIALES, GALVANIZADO, ANCLAJES Y LOGÍSTICA:</td>
        <td class="right">{eur(tot_e['coste_materiales_logistica'])}</td>
      </tr>
    </tbody>
  </table>

  <div class="page-break"></div>

  <h2>3. Mano de Obra Directa (Taller 30,00 €/h · Montaje Ciutadella 35,00 €/h)</h2>
  <table class="data">
    <thead>
      <tr>
        <th class="center" style="width:10%">Partida</th>
        <th style="width:54%">Operación de Fabricación en Taller / Montaje en Obra</th>
        <th class="center" style="width:8%">Tipo</th>
        <th class="right" style="width:9%">Horas</th>
        <th class="right" style="width:9%">Tarifa</th>
        <th class="right" style="width:10%">Coste Total</th>
      </tr>
    </thead>
    <tbody>
      {mo_rows}
      <tr class="tot-row">
        <td colspan="3" class="right">SUBTOTAL MANO DE OBRA DIRECTA (Taller: 80 h · Obra: 150 h):</td>
        <td class="right">{num(tot_e['horas_totales'])} h</td>
        <td class="right">—</td>
        <td class="right">{eur(tot_e['coste_mo_total'])}</td>
      </tr>
    </tbody>
  </table>

  <h2>4. Alertas Técnicas Detectadas en Planos 08A / 08B y Control de Riesgos</h2>
  <div class="notes-box">
    <ul>{alertas_html}</ul>
  </div>

  <h2>5. Validación Obligatoria con Proveedores Antes de Cierre Contractual</h2>
  <div class="prov-box">
    <ul>{provs_html}</ul>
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
- **Cliente:** {c['nombre_fiscal']} ({c['domicilio']}, {c['codigo_postal']} {c['poblacion']})
- **Contacto:** {c['contacto']} · {c['email']} · Móvil: {c['telefono_movil']} · Oficina: {c['telefono_oficina']}
- **Proyecto Oficial:** {p['proyecto_oficial']}
- **Promotor:** {p['promotor']} · **Ingeniería:** {p['ingenieria']}
- **Emplazamiento:** {p['lugar_obra']}
- **Expediente / Planos:** {p['expediente_proyecto']}
- **Fecha:** {p['fecha']} · **Validez:** {p['validez_dias']} días naturales

---

## Resumen Económico para el Cliente (Subcapítulo 2.5.1.2)

| Nº | Código | Concepto | Medición | Ud. | Precio (€) | Importe (€) |
|:--:|:--:|---|--:|:--:|--:|--:|
{rows_md}| | | **BASE IMPONIBLE TOTAL:** | | | | **{eur(t['base_imponible'])}** |
| | | **I.V.A. (21%):** | | | | **{eur(t['iva_importe'])}** |
| | | **TOTAL PRESUPUESTO (I.V.A. Inc.):** | | | | **{eur(t['total_presupuesto'])}** |

---

## Escandallo Interno y Rentabilidad (Uso Confidencial)
- **Materiales, Galvanizado en Caliente, Anclajes, Portes y Medios Auxiliares:** {eur(tot_e['coste_materiales_logistica'])}
- **Mano de Obra Taller ({num(tot_e['horas_taller'])} h a 30,00 €/h):** {eur(tot_e['coste_mo_taller'])}
- **Mano de Obra Montaje Ciutadella ({num(tot_e['horas_montaje'])} h a 35,00 €/h):** {eur(tot_e['coste_mo_montaje'])}
- **Coste Directo Total:** **{eur(tot_e['coste_directo_total'])}**
- **Base Imponible Venta:** **{eur(tot_e['precio_venta_total'])}**
- **Beneficio Bruto:** **+{eur(tot_e['margen_bruto_euros'])}** (**{num(tot_e['margen_bruto_porcentaje'])}%** s/venta)

---

## Alertas Técnicas Clave Detectadas en Planos 08A / 08B
1. **Partida 2.5.1.2.5 (16,00 m² vs 26,40 m²):** El Plano 08A (Vista B-B') acota 16 planchas de separación inversor-batería de `1,00 × 1,65 m = 26,40 m²`, frente a los `16,00 m²` medidos en proyecto. Ofertado sobre 16,00 m² oficiales (120,00 €/m²), certificable por superficie real ejecutada. Toda la tornillería y anclajes del presupuesto son en acero galvanizado.
2. **Partida 2.5.1.2.4 (Perfil autoportante h=200 mm e=1,00 mm):** Material especial de gran canto bajo pedido a fábrica peninsular; validar plazo/precio real con fabricante (y valorar alternativa chapa grecada estándar 42/52 mm si la D.F. lo autorizase).
3. **Partida 2.5.1.2.1 (Galvanizado en caliente + pesaje en báscula):** 72 piezas (40 pilares cubierta + 32 soportes inversores) con placas base y 288 anclajes a hormigón; confirmar cotización de galvanizado en caliente UNE-EN ISO 1461 en península.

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
# 6. PROPUESTA DE EMAIL CLIENTE + SOLICITUDES A PROVEEDORES
# -------------------------------------------------------------------------
def create_email_draft():
    p = DATA["proyecto"]
    c = DATA["cliente"]
    t = DATA["totales_economicos"]
    e = DATA["emisor"]

    email_md = f"""# Propuesta de Email para el Cliente (M. Polo, S.L.)

**Para:** {c['email']}  
**Asunto:** Presupuesto {p['codigo']} — Subcapítulo 2.5.1.2 Cubierta Interior de Chapa · FV Flotante Bassa de Ciutadella  
**Adjuntos:** `presupuesto-cliente.pdf`

---

Buenos días Gabriela,

En respuesta a su correo y tras revisar los planos de la caseta de inversores y baterías (**Planos 08A y 08B**) junto con las mediciones del **Subcapítulo 2.5.1.2.- Cubierta interior de chapa** (*Instal·lació FV Flotant Bassa Ciutadella*, Exp. IP 245.03), le adjuntamos nuestro presupuesto **{p['codigo']}** llave en mano (suministro, fabricación, galvanizado en caliente, transporte a Ciutadella y montaje en obra).

### Resumen Económico por Partida (Subcapítulo 2.5.1.2):
- **2.5.1.2.1 — Pilares con uniones atornilladas** (S275J0H galv. caliente, placas y pernos galv. · 1.246,40 kg × 9,50 €/kg): **11.840,80 €**
- **2.5.1.2.2 — Estructura metálica ligera autoportante cubierta central** (S235JRC galv., 7 kg/m² · 103,20 m² × 62,00 €/m²): **6.398,40 €**
- **2.5.1.2.3 — Estructura metálica ligera autoportante cubierta perimetral s/muro** (S235JRC galv. · 12,24 m² × 128,00 €/m²): **1.566,72 €**
- **2.5.1.2.4 — Cubierta plana autoportante chapa grecada galv. prelacada blanca e=1,00 mm h=200 mm** (115,44 m² × 90,00 €/m²): **10.389,60 €**
- **2.5.1.2.5 — Plancha metálica aislamiento inversores e=0,6 mm mate s/omegas galv. 85 mm** (16,00 m² × 120,00 €/m²): **1.920,00 €**

**Base Imponible Total:** **{eur(t['base_imponible'])}**  
**I.V.A. (21%):** {eur(t['iva_importe'])}  
**Total Presupuesto (I.V.A. incluido):** **{eur(t['total_presupuesto'])}**

### Observaciones técnicas importantes tras estudiar el Plano 08A:
1. **Tornillería y anclajes:** La totalidad de la tornillería (estructural, autoperforantes con arandela EPDM y fijación de planchas) y anclajes a solera y muros se presupuestan íntegramente en **acero galvanizado**.
2. **Partida 2.5.1.2.5 (Separadores metálicos inversor-batería):** Hemos presupuestado los **16,00 m²** que constan en el estado de mediciones del proyecto. No obstante, en la Vista B-B' del Plano 08A se indica *"Plancha metálica 1,00×1,65 m para separación física inversor-batería"*, lo que para los 16 inversores supondría **26,40 m²** reales. Conforme al criterio de medición de obra del proyecto, se liquidará la superficie finalmente ejecutada al precio unitario ofertado (120,00 €/m²).
3. **Partida 2.5.1.2.4 (Perfil autoportante h=200 mm, e=1,00 mm):** Está valorada estrictamente con el perfil autoportante de 200 mm de canto indicado en proyecto (material fabricado bajo pedido con plazo aprox. de 3-4 semanas). Si la Dirección Facultativa autorizara sustituirlo por chapa grecada estándar de 42/52 mm (ya que apoya sobre las correas de la partida 2.5.1.2.2 con luces reducidas), podríamos presentarles una alternativa más económica y ágil en plazo.

Quedamos a su entera disposición para comentar cualquier detalle técnico o ajustar la oferta según las necesidades de la licitación/obra.

Un cordial saludo,

**{e['contacto']}**  
{e['marca_comercial']}  
{e['razon_social']} · CIF {e['cif']}  
Tel: {e['telefono']} · Móvil/WhatsApp: {e['movil']}  
{e['email']} · {e['web']}  
{e['domicilio']} · {e['codigo_postal']} {e['localidad']} (Menorca)

---
---

# Borradores de Solicitud de Cotización a Proveedores (Uso Interno)

## 1. Proveedor Acero y Galvanizado en Caliente (ej. Ferros Puig)
**Asunto:** Solicitud presupuesto suministro + galvanizado en caliente (Bassa Ciutadella, Menorca) — Ref. P-2026-0070

Hola, solicitamos presupuesto, disponibilidad, plazo de entrega y porte a Menorca (Sant Lluís / Ciutadella) para:
- **164 ml** de tubo hueco laminado en caliente **UNE-EN 10210-1 S275J0H** de peso aprox. **7,60 kg/m** (ej. SHS 70×70×3,6 ó SHS 80×80×3,2 mm), cortado en **40 uds × 2,50 m** y **32 uds × 2,00 m** (~1.246,40 kg netos), con **72 placas base 160×160×10 mm (4 taladros Ø14)** y **40 placas cabeza** soldadas, todo ello **galvanizado en caliente por inmersión UNE-EN ISO 1461** (o bien precio desglosado del perfil + servicio de galvanizado).
- **~795 kg** de perfiles conformados en frío galvanizados (series C/Z/U/L S235JRC / S250GD+Z275) para estructura ligera de cubierta (4 módulos de 6,00×4,30 m + 2 viseras de 6,80×0,90 m).
Por favor indicar precio unitario, precio total, IVA, transporte marítimo a Menorca, plazo de entrega y validez de oferta.

## 2. Fabricante Perfil Autoportante Cubierta h=200 mm (ej. INCO / Europerfil / Hiansa)
**Asunto:** Solicitud presupuesto perfil autoportante grecado h=200 mm e=1,00 mm prelacado blanco (Menorca) — Ref. P-2026-0070

Hola, solicitamos presupuesto puesto en Menorca (o en puerto de Barcelona), plazo de fabricación y validez de oferta para:
- **115,44 m²** (+ merma de corte) de **perfil autoportante de chapa de acero galvanizado prelacado color blanco**, forma grecada, **espesor 1,00 mm**, **anchura útil ~910 mm** y **altura de perfil 200 mm** (tipo H200 / equivalente), cortado a medida para 4 paños de 6,00×4,30 m y 2 paños de 6,80×0,90 m.
- Opcionalmente, cotizar también lote de tornillería autoperforante de fijación y cosido con arandela EPDM.
Gracias.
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
    print("[FIN] Todos los documentos de P-2026-0070 generados correctamente.")
