import os
import subprocess
import html

OUT_DIR = r"C:\Users\grupo\Documents\Presupuestador\presupuestos\analisis-c-moli-3-mao"
os.makedirs(OUT_DIR, exist_ok=True)

HTML_PATH = os.path.join(OUT_DIR, "Analisis_Presupuesto_y_Medicion_C_Moli_3_Mao.html")
PDF_PATH = os.path.join(OUT_DIR, "Analisis_Presupuesto_y_Medicion_C_Moli_3_Mao.pdf")

CAPITULOS = {
    "01": "Rehabilitación estructural forjado PP3",
    "02": "Rehabilitación estructural otros forjados",
    "03": "Rehabilitación cubierta",
    "04": "Rehabilitación fachada",
    "05": "Instalación eléctrica",
    "06": "Gestión de residuos",
    "07": "Seguridad y salud",
    "08": "Control de calidad",
}

# (cod, cap, desc, ud, cant, precio_pdf, importe_pdf, ref_min, ref_max, nota_breve)
PARTIDAS = [
    ("01.01.01", "01", "Protección temporal elementos existentes (escalera + viv. 7 y 8)", "m²", 178.00, 13.39, 2383.42, 6.00, 11.00, "Alto (+58 %); viv. 8 mide 65 m² aquí vs 70 m² en techo"),
    ("01.01.02", "01", "Demolición manual falso techo yeso laminado", "m²", 23.45, 17.22, 403.81, 12.00, 18.00, "En precio; verificar si el resto (119,55 m²) no tiene falso techo"),
    ("01.02.01", "01", "Apuntalamiento y desapuntalamiento h=3 m (secuencial, 4 niveles)", "ml", 927.84, 32.99, 30609.44, 12.00, 18.00, "Crítico: medido por ml de cada vigueta × 4 niveles (214 €/m² planta)"),
    ("01.03.01", "01", "Saneado de hormigón deteriorado en viguetas (50 %)", "ml", 115.98, 22.01, 2552.72, 18.00, 26.00, "En precio de mercado Menorca"),
    ("01.03.02", "01", "Reparación estructural R1 (pasivador + mortero Sika Rep)", "ml", 115.98, 73.18, 8487.42, 45.00, 65.00, "Elevado (+33 %); sumado a saneado = 95,19 €/ml"),
    ("01.03.03", "01", "Huecos en muros portantes para apoyo de viguetas", "ud", 100.00, 68.57, 6857.00, 45.00, 65.00, "Banda alta (+25 %); incluye reposición de fábrica y revestimientos"),
    ("01.03.04", "01", "Suministro acero laminado IPE S275JR con pletinas (sin coloc.)", "kg", 6188.40, 6.57, 40657.79, 2.80, 4.20, "Crítico (+88 %): 6,57 €/kg solo suministro + 2 perfiles de más en T1"),
    ("01.03.05", "01", "Colocación de perfil metálico laminado bajo vigueta", "ml", 215.41, 63.89, 13762.54, 45.00, 65.00, "Banda alta (+16 %); unido a 01.03.04+06 total acero = 9,10 €/kg"),
    ("01.03.06", "01", "Empalmes estructurales en obra de perfiles S275JR", "ud", 50.00, 37.52, 1876.00, 35.00, 60.00, "En precio / competitivo para soldadura in situ"),
    ("01.04.01", "01", "Falso techo continuo yeso laminado resistencia EI 60", "m²", 143.00, 96.33, 13775.19, 58.00, 78.00, "Elevado (+42 %); mercado Menorca 58–78 €/m²"),
    ("01.04.02", "01", "Registro falso techo 60×60 cm EI 60", "ud", 6.00, 108.62, 651.72, 80.00, 120.00, "En precio de mercado"),
    ("01.05.01", "01", "Luminaria LED empotrable 7W compatible techo EI", "ud", 14.00, 27.94, 391.16, 30.00, 50.00, "Económico; verificar si incluye caja/capuchón cortafuegos EI 60"),
    ("01.05.02", "01", "PA Reposición de instalaciones interiores (2 viviendas)", "PA", 1.00, 13497.60, 13497.60, 3000.00, 6000.00, "Crítico (+200 %): partida alzada sin desglose (6.749 €/vivienda)"),
    ("01.06.01", "01", "Pintura plástica mate alta calidad en techos", "m²", 143.00, 9.68, 1384.24, 9.00, 13.00, "En precio / competitivo"),
    ("01.06.02", "01", "Enlucido mortero CP blanco en zonas de apoyo de perfiles", "m²", 12.50, 187.66, 2345.75, 40.00, 75.00, "Crítico (+226 %): posible duplicidad con 01.03.03 y 01.03.05"),
    ("01.06.03", "01", "Limpieza de paredes interiores con limpiador concentrado", "m²", 338.00, 9.88, 3339.44, 3.00, 5.50, "Crítico (+132 %): cuesta más limpiar paredes que pintarlas"),
    ("01.06.04", "01", "Pintura plástica mate alta calidad en paredes", "m²", 338.00, 9.68, 3271.84, 9.00, 13.00, "En precio / competitivo"),

    ("02.01", "02", "Cata de inspección 50×50 cm en cielo raso y reposición", "ud", 16.00, 36.31, 580.96, 45.00, 75.00, "Económico (por debajo de mercado Menorca)"),
    ("02.02", "02", "R1 Reparación estructural localizada con mortero R4", "ml", 39.24, 95.19, 3735.26, 65.00, 90.00, "Elevado (+23 %); coherente con 01.03.01 + 01.03.02"),
    ("02.03", "02", "R2 Refuerzo CFRP laminado fibra carbono (Sika CarboDur)", "ml", 12.94, 250.55, 3242.12, 130.00, 185.00, "Crítico (+59 %); referencia Menorca 130–185 €/ml"),
    ("02.04", "02", "Reparación y protección estructura metálica trasteros (R60)", "ud", 16.00, 519.23, 8307.68, 180.00, 300.00, "Crítico (+116 %): sin definir longitud (ml) ni superficie (m²) por ud"),

    ("03.01", "03", "Revisión, limpieza y reparación/sustitución desagüe cubierta", "ud", 1.00, 990.36, 990.36, 450.00, 850.00, "Crítico (+52 %): medido como 1 ud global sin concretar alcance"),
    ("03.02", "03", "Limpieza y preparación mecánica del soporte de cubierta", "m²", 105.45, 13.94, 1469.97, 8.00, 14.00, "Elevado (+27 %); techo de rango aceptable"),
    ("03.03", "03", "Sistema continuo impermeabilización líquida armada UV", "m²", 105.45, 63.99, 6747.75, 45.00, 62.00, "Banda alta (+20 %); defendible solo con sistema certificado y garantía"),
    ("03.04", "03", "Ejecución de rebosadero de seguridad PVC Ø75 mm", "ud", 4.00, 87.58, 350.32, 65.00, 100.00, "En precio de mercado"),

    ("04.01.01", "04", "Andamio multidireccional acero galvanizado (4 fachadas)", "m²", 589.00, 38.55, 22705.95, 22.00, 32.00, "Elevado (+43 %); no precisa meses incluidos ni tasas vía pública"),
    ("04.02.01", "04", "Arranque manual de persiana enrollable <2 m²", "ud", 16.00, 38.10, 609.60, 28.00, 45.00, "En precio de mercado"),
    ("04.02.02", "04", "Arranque de cerco <2 m² para recuperación", "ud", 2.00, 67.89, 135.78, 45.00, 75.00, "Banda alta (+13 %)"),
    ("04.02.03", "04", "Saneado, aislamiento y cierre hueco resultante cajón", "ud", 16.00, 257.93, 4126.88, 120.00, 180.00, "Crítico (+72 %); cita una 'unidad N-13' inexistente en el presupuesto"),
    ("04.02.04", "04", "Suministro y coloc. persiana librillo aluminio 2H 110×110 marino", "ud", 16.00, 820.37, 13125.92, 520.00, 680.00, "Elevado (+37 %): equivale a 678 €/m² (ref. Menorca 420–550 €/m²)"),
    ("04.02.05", "04", "Enfoscado exterior en zonas reparadas de huecos", "m²", 12.80, 85.44, 1093.63, 35.00, 55.00, "Crítico (+90 %); alto incluso por escasa entidad"),
    ("04.02.06", "04", "Enlucido o guarnecido interior zona antiguo cajón", "m²", 9.60, 51.21, 491.62, 30.00, 48.00, "Elevado (+31 %)"),
    ("04.02.07", "04", "Pintado interior zona afectada eliminación cajón", "ud", 16.00, 30.04, 480.64, 20.00, 35.00, "Banda alta (+9 %)"),
    ("04.03.01", "04", "PA Revisión, retirada o fijación de cableados fachada calle", "PA", 1.00, 3944.35, 3944.35, 800.00, 1800.00, "Crítico (+203 %): partida alzada sin desglose ni unidades"),
    ("04.03.02", "04", "PA Desmontaje y reposición puntual elementos fachada", "PA", 1.00, 1893.27, 1893.27, 600.00, 1200.00, "Crítico (+110 %): solapada funcionalmente con 04.03.01"),
    ("04.04.01", "04", "Sellado de fisuras finas no estructurales", "ml", 20.00, 27.90, 558.00, 14.00, 22.00, "Crítico (+55 %)"),
    ("04.04.02", "04", "Reparación de grietas mediante apertura en V y mortero", "ml", 10.00, 72.13, 721.30, 32.00, 50.00, "Crítico (+76 %)"),
    ("04.04.03", "04", "Cosido de grietas con grapas/barras helicoidales inox", "ud", 3.00, 70.81, 212.43, 35.00, 55.00, "Crítico (+57 %)"),
    ("04.04.04", "04", "Reparación de aristas, jambas, dinteles y alféizares", "ml", 40.00, 57.13, 2285.20, 35.00, 55.00, "Elevado (+27 %)"),
    ("04.05.01", "04", "Limpieza exterior fachadas agua a presión y biocida", "m²", 571.93, 9.96, 5696.42, 4.50, 7.50, "Crítico (+66 %) con andamio aparte; falta sumar línea 32,65×0,30"),
    ("04.05.02", "04", "Pintura exterior transpirable compatible con marès", "m²", 571.93, 17.57, 10048.81, 14.00, 19.00, "En precio de mercado Menorca; falta sumar línea 32,65×0,30"),
    ("04.05.03", "04", "Limpieza exterior trasteros y elementos de cubierta", "m²", 135.95, 9.96, 1354.06, 4.50, 7.50, "Crítico (+66 %); muy alto para limpieza superficial"),
    ("04.05.04", "04", "Pintura exterior transpirable trasteros cubierta", "m²", 135.95, 17.57, 2388.64, 14.00, 19.00, "En precio de mercado Menorca"),

    ("05.01", "05", "Instalación general de puesta a tierra (edificio 8 viv.)", "ud", 1.00, 15000.00, 15000.00, 3000.00, 6000.00, "Crítico (+233 %): fuera de mercado (2,5× a 5× coste habitual Menorca)"),
    ("05.02", "05", "Revisión y verificación instalación eléctrica comunitaria", "ud", 1.00, 7500.00, 7500.00, 700.00, 1500.00, "Crítico (+582 %): solo inspección + informe; excluye reparaciones"),

    ("06.01", "06", "Carga mecánica, transporte a planta RCD y canon (Es Milà)", "m³", 11.25, 196.06, 2205.68, 65.00, 110.00, "Crítico (+124 %): precio excesivo + línea fantasma de 5,67 m³"),

    ("07.01", "07", "Redacción y tramitación Plan de Seguridad y Salud", "ud", 1.00, 355.00, 355.00, 300.00, 500.00, "En precio de mercado"),
    ("07.02", "07", "Comunicación de apertura / alta centro de trabajo", "ud", 1.00, 100.00, 100.00, 80.00, 150.00, "En precio de mercado"),
    ("07.03", "07", "Medidas de protección Seguridad y Salud (alzada)", "ud", 1.00, 7500.00, 7500.00, 3500.00, 5500.00, "Crítico (+67 %): texto genérico obra nueva; andamio ya pagado aparte"),

    ("08.01", "08", "Prueba de servicio para comprobar estanqueidad cubierta", "ud", 4.00, 100.00, 400.00, 120.00, 220.00, "Económico; faltan ensayos estructurales de Cap. 01 y 02"),
]

def fmt_eur(v, decimals=2):
    s = f"{v:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".") + " €"

def fmt_num(v, decimals=2):
    s = f"{v:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_ref_range(r_min, r_max):
    if r_max < 15:
        return f"{fmt_num(r_min, 2)}–{fmt_num(r_max, 2)} €"
    return f"{fmt_num(r_min, 0)}–{fmt_num(r_max, 0)} €"

def fmt_pct(v):
    sign = "+" if v > 0 else ""
    s = f"{sign}{v:.1f} %"
    return s.replace(".", ",")

def badge_info(dev_pct):
    if dev_pct > 45:
        return ("badge-red", "Sobreprecio crítico")
    elif dev_pct > 20:
        return ("badge-orange", "Elevado")
    elif dev_pct > 5:
        return ("badge-yellow", "Banda alta")
    else:
        return ("badge-green", "En mercado / bajo")

# Cálculos globales
tot_pdf = sum(p[6] for p in PARTIDAS)
tot_min = sum(p[4] * p[7] for p in PARTIDAS)
tot_max = sum(p[4] * p[8] for p in PARTIDAS)
tot_mid = (tot_min + tot_max) / 2.0
diff_mid = tot_pdf - tot_mid
diff_max = tot_pdf - tot_max
diff_min = tot_pdf - tot_min
pct_mid = (tot_pdf / tot_mid - 1.0) * 100.0
pct_max = (tot_pdf / tot_max - 1.0) * 100.0

assert round(tot_pdf, 2) == 276604.68, f"Total PDF mismatch: {tot_pdf}"

# Cálculos por capítulo
cap_stats = []
for c in sorted(CAPITULOS.keys()):
    ps = [p for p in PARTIDAS if p[1] == c]
    s_pdf = sum(p[6] for p in ps)
    s_min = sum(p[4] * p[7] for p in ps)
    s_max = sum(p[4] * p[8] for p in ps)
    s_mid = (s_min + s_max) / 2.0
    dev = (s_pdf / s_mid - 1.0) * 100.0
    cap_stats.append({
        "cod": c,
        "nombre": CAPITULOS[c],
        "pdf": s_pdf,
        "peso": s_pdf / tot_pdf * 100.0,
        "min": s_min,
        "max": s_max,
        "mid": s_mid,
        "diff": s_pdf - s_mid,
        "dev": dev,
        "count": len(ps),
    })

# Conteo por estado de partidas
n_crit = sum(1 for p in PARTIDAS if ((p[5] / ((p[7]+p[8])/2) - 1)*100) > 45)
n_elev = sum(1 for p in PARTIDAS if 20 < ((p[5] / ((p[7]+p[8])/2) - 1)*100) <= 45)
n_band = sum(1 for p in PARTIDAS if 5 < ((p[5] / ((p[7]+p[8])/2) - 1)*100) <= 20)
n_ok = sum(1 for p in PARTIDAS if ((p[5] / ((p[7]+p[8])/2) - 1)*100) <= 5)

# Partidas alzadas opacas
pa_codes = {"01.05.02", "04.03.01", "04.03.02", "05.01", "05.02", "07.03"}
tot_pa = sum(p[6] for p in PARTIDAS if p[0] in pa_codes)
pct_pa = tot_pa / tot_pdf * 100.0

# Gráfico SVG horizontal por capítulos
def build_svg_chart():
    max_val = 155000.0
    w = 720
    left = 205
    bar_w = 415
    row_h = 34
    top = 28
    h = top + len(cap_stats) * row_h + 32
    lines = [f'<svg viewBox="0 0 {w} {h}" xmlns="http://www.w3.org/2000/svg" style="width:100%;height:auto;font-family:\'Segoe UI\',Arial,sans-serif;">']
    # Legend
    lines.append('<rect x="205" y="4" width="12" height="10" rx="2" fill="#c53030"/>')
    lines.append('<text x="222" y="13" font-size="10" fill="#2d3748" font-weight="600">Presupuesto Ofertado (Cirlan)</text>')
    lines.append('<rect x="395" y="4" width="12" height="10" rx="2" fill="#2b6cb0"/>')
    lines.append('<text x="412" y="13" font-size="10" fill="#2d3748" font-weight="600">Referencia Media Menorca (con horquilla Mín–Máx)</text>')

    # Grid lines
    for tick in [0, 30000, 60000, 90000, 120000, 150000]:
        x = left + (tick / max_val) * bar_w
        lines.append(f'<line x1="{x:.1f}" y1="{top-4}" x2="{x:.1f}" y2="{h-22}" stroke="#e2e8f0" stroke-width="1"/>')
        lbl = f"{tick//1000}k €"
        lines.append(f'<text x="{x:.1f}" y="{h-8}" font-size="9" fill="#718096" text-anchor="middle">{lbl}</text>')

    for idx, cs in enumerate(cap_stats):
        y = top + idx * row_h
        label = f"Cap. {cs['cod']} · {cs['nombre'][:24]}" + ("…" if len(cs['nombre']) > 24 else "")
        lines.append(f'<text x="{left-8}" y="{y+15}" font-size="9.5" fill="#1a202c" text-anchor="end" font-weight="600">{html.escape(label)}</text>')
        # Bar PDF
        w_pdf = max(2.0, (cs["pdf"] / max_val) * bar_w)
        lines.append(f'<rect x="{left}" y="{y+2}" width="{w_pdf:.1f}" height="10" rx="2" fill="#c53030"/>')
        # Bar Ref mid + range
        w_mid = max(2.0, (cs["mid"] / max_val) * bar_w)
        w_min = left + (cs["min"] / max_val) * bar_w
        w_max = left + (cs["max"] / max_val) * bar_w
        lines.append(f'<rect x="{left}" y="{y+14}" width="{w_mid:.1f}" height="10" rx="2" fill="#2b6cb0" opacity="0.88"/>')
        lines.append(f'<line x1="{w_min:.1f}" y1="{y+19}" x2="{w_max:.1f}" y2="{y+19}" stroke="#1a365d" stroke-width="2"/>')
        lines.append(f'<line x1="{w_min:.1f}" y1="{y+15}" x2="{w_min:.1f}" y2="{y+23}" stroke="#1a365d" stroke-width="1.5"/>')
        lines.append(f'<line x1="{w_max:.1f}" y1="{y+15}" x2="{w_max:.1f}" y2="{y+23}" stroke="#1a365d" stroke-width="1.5"/>')
        # Value label right
        tx = left + max(w_pdf, w_max - left) + 6
        dev_str = fmt_pct(cs["dev"])
        dev_col = "#c53030" if cs["dev"] > 45 else ("#c05621" if cs["dev"] > 20 else ("#b7791f" if cs["dev"] > 5 else "#2f855a"))
        lines.append(f'<text x="{tx:.1f}" y="{y+11}" font-size="9" fill="#1a202c" font-weight="700">{fmt_eur(cs["pdf"], 0)}</text>')
        lines.append(f'<text x="{tx:.1f}" y="{y+22}" font-size="8.5" fill="{dev_col}" font-weight="700">{dev_str}</text>')

    lines.append('</svg>')
    return "\n".join(lines)

# Filas tabla resumen capítulos
cap_rows_html = []
for cs in cap_stats:
    b_cls, b_txt = badge_info(cs["dev"])
    cap_rows_html.append(f"""
    <tr>
      <td class="tc"><strong>{cs['cod']}</strong></td>
      <td>{html.escape(cs['nombre'])}</td>
      <td class="tr"><strong>{fmt_eur(cs['pdf'])}</strong></td>
      <td class="tr">{fmt_num(cs['peso'], 1)} %</td>
      <td class="tr">{fmt_eur(cs['min'], 0)} – {fmt_eur(cs['max'], 0)}</td>
      <td class="tr">{fmt_eur(cs['mid'])}</td>
      <td class="tr {'neg' if cs['diff'] > 0 else 'pos'}"><strong>{'+' if cs['diff']>0 else ''}{fmt_eur(cs['diff'])}</strong></td>
      <td class="tr {'neg' if cs['dev'] > 20 else ('warn' if cs['dev'] > 5 else 'pos')}"><strong>{fmt_pct(cs['dev'])}</strong></td>
      <td class="tc"><span class="badge {b_cls}">{b_txt}</span></td>
    </tr>""")

cap_rows_html.append(f"""
    <tr class="total-row">
      <td colspan="2"><strong>TOTAL PRESUPUESTO (SIN IVA)</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_pdf)}</strong></td>
      <td class="tr"><strong>100,0 %</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_min, 0)} – {fmt_eur(tot_max, 0)}</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_mid)}</strong></td>
      <td class="tr neg"><strong>+{fmt_eur(diff_mid)}</strong></td>
      <td class="tr neg"><strong>{fmt_pct(pct_mid)}</strong></td>
      <td class="tc"><span class="badge badge-red">Sobreprecio global</span></td>
    </tr>""")

# Filas tabla completa 50 partidas
full_rows_html = []
for c in sorted(CAPITULOS.keys()):
    ps = [p for p in PARTIDAS if p[1] == c]
    cs = next(x for x in cap_stats if x["cod"] == c)
    row_cls = "cap-header-row page-break-row" if c == "04" else "cap-header-row"
    full_rows_html.append(f"""
    <tr class="{row_cls}">
      <td colspan="10">CAPÍTULO {c} — {html.escape(CAPITULOS[c].upper())} (Ofertado: {fmt_eur(cs['pdf'])} | Media Menorca: {fmt_eur(cs['mid'])} | Desviación: {fmt_pct(cs['dev'])})</td>
    </tr>""")
    for p in ps:
        cod, cap, desc, ud, cant, p_pdf, imp_pdf, r_min, r_max, nota = p
        r_mid = (r_min + r_max) / 2.0
        imp_mid = cant * r_mid
        diff_p = imp_pdf - imp_mid
        dev_p = (p_pdf / r_mid - 1.0) * 100.0
        b_cls, b_txt = badge_info(dev_p)
        short_badge = "Crítico" if dev_p > 45 else ("Elevado" if dev_p > 20 else ("B. alta" if dev_p > 5 else "OK"))
        full_rows_html.append(f"""
        <tr>
          <td class="mono tc">{cod}</td>
          <td><strong>{html.escape(desc)}</strong><div class="subnote">{html.escape(nota)}</div></td>
          <td class="tc">{ud}</td>
          <td class="tr">{fmt_num(cant)}</td>
          <td class="tr">{fmt_eur(p_pdf)}</td>
          <td class="tr"><strong>{fmt_eur(imp_pdf)}</strong></td>
          <td class="tr">{fmt_ref_range(r_min, r_max)}</td>
          <td class="tr">{fmt_eur(imp_mid)}</td>
          <td class="tr {'neg' if diff_p > 0 else 'pos'}">{'+' if diff_p>0 else ''}{fmt_eur(diff_p, 0)}</td>
          <td class="tc"><span class="badge {b_cls}">{short_badge}</span></td>
        </tr>""")

# Top 10 tabla
top10_data = [
    ("01.03.04", "Suministro acero IPE S275JR + pletinas (sin colocación)", "6.188,40 kg", "6,57 €/kg", "40.657,79 €", "2,80 – 4,20 €/kg", "+18.998 €",
     "Cobra 6,57 €/kg solo por suministro (corte, taladro e imprimación). En Menorca el suministro elaborado ronda 2,80–4,20 €/kg. Sumando colocación (01.03.05: 13.763 €) y empalmes (01.03.06: 1.876 €), el acero instalado alcanza 9,10 €/kg frente a 5,00–6,80 €/kg de mercado insular. Además hay 2 perfiles IPE-180 de sobra en Tramo 1 (+1.101 €)."),
    ("01.02.01", "Apuntalamiento y desapuntalamiento h=3 m (4 niveles)", "927,84 ml", "32,99 €/ml", "30.609,44 €", "12 – 18 €/ml (10k–16k €)", "+16.692 €",
     "Mide cada vigueta individual multiplicada por 4 niveles (927,84 ml para un forjado de 143 m² = 214 €/m²), pese a ejecutarse con sopandas transversales y de forma secuencial por crujías reutilizando los puntales. Doble penalización: criterio de medición inflado + precio unitario alto."),
    ("05.01", "Instalación de puesta a tierra (edificio 8 viviendas)", "1,00 ud", "15.000,00 €", "15.000,00 €", "3.000 – 6.000 €", "+10.500 €",
     "Precio entre 2,5× y 5× el mercado real en Menorca. Incluso contemplando excavación en marès/roca, picas, arqueta practicable, línea principal y certificado REBT en un edificio de 8 viviendas, el rango de contrata es 3.000–6.000 €."),
    ("01.05.02", "PA Reposición de instalaciones interiores (2 viviendas)", "1,00 PA", "13.497,60 €", "13.497,60 €", "3.000 – 6.000 €", "+8.998 €",
     "Partida alzada completamente opaca (una sola línea de descripción) que imputa 6.749 € por vivienda solo por desmontar y recolocar instalaciones afectadas por el falso techo en dos pisos de ~70 m²."),
    ("04.01.01", "Andamio multidireccional acero galvanizado (4 fachadas)", "589,00 m²", "38,55 €/m²", "22.705,95 €", "22 – 32 €/m²", "+6.803 €",
     "En Menorca, montaje/desmontaje + 2-3 meses de alquiler en casco urbano se sitúa en 22–32 €/m². La partida lleva marca '*' roja de precio sin descomponer y no especifica meses de alquiler incluidos ni tasas municipales de ocupación de vía pública."),
    ("05.02", "Revisión y verificación instalación eléctrica comunitaria", "1,00 ud", "7.500,00 €", "7.500,00 €", "700 – 1.500 €", "+6.400 €",
     "El sobreprecio porcentual más extremo (+582 %). La propia partida excluye expresamente cualquier reparación o sustitución de cuadros o líneas: 7.500 € solo por inspeccionar, medir y entregar un informe en 8 viviendas."),
    ("01.04.01", "Falso techo continuo PYL resistente al fuego EI 60", "143,00 m²", "96,33 €/m²", "13.775,19 €", "58 – 78 €/m²", "+4.051 €",
     "Un falso techo continuo homologado EI 60 (doble placa RF, perfilería, lana mineral y sellados) en Menorca se contrata entre 58 y 78 €/m² terminado. A 96,33 €/m² supera en más de un 40 % la media insular."),
    ("02.04", "Reparación y protección est. metálica trasteros (R60)", "16,00 ud", "519,23 €/ud", "8.307,68 €", "180 – 300 €/ud", "+4.468 €",
     "Cobra 519,23 € por cada perfil metálico (sin indicar metros lineales ni m² a tratar, y excluyendo sustituciones) por lijado, anticorrosivo y pintura intumescente R60."),
    ("04.02.04", "Persiana librillo aluminio 2 hojas 110×110 cm (marino)", "16,00 ud", "820,37 €/ud", "13.125,92 €", "520 – 680 €/ud", "+3.526 €",
     "Equivale a 678 €/m² (referencia Menorca aluminio lacado marino con herraje inox colocado: 420–550 €/m²). Sumando arranque, cierre de cajón y remates (425 €/ud), cada hueco asciende a 1.245 €/ventana."),
    ("04.03.01/02", "PA Revisión/fijación + desmontaje cableados fachada", "2 PA", "5.837,62 €", "5.837,62 €", "1.400 – 3.000 €", "+3.638 €",
     "Dos partidas alzadas con alcance parcialmente solapado para una única fachada a calle de 186 m², sin inventario previo de cajas, antenas o líneas afectadas."),
]

top10_html = []
for idx, t in enumerate(top10_data, 1):
    top10_html.append(f"""
    <div class="focus-card">
      <div class="focus-head">
        <div><span class="focus-num">#{idx}</span> <span class="mono">{t[0]}</span> · <strong>{html.escape(t[1])}</strong></div>
        <div class="focus-money">Ofertado: <strong>{t[4]}</strong> &nbsp;|&nbsp; Exceso medio: <span class="neg"><strong>{t[6]}</strong></span></div>
      </div>
      <div class="focus-meta">
        <span>Medición: <strong>{t[2]}</strong></span>
        <span>Precio ofertado: <strong>{t[3]}</strong></span>
        <span>Referencia Menorca: <strong>{t[5]}</strong></span>
      </div>
      <p class="focus-desc">{html.escape(t[7])}</p>
    </div>""")

html_doc = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Análisis de Presupuesto y Medición — C/ Molí, 3, Maó</title>
<style>
  @page {{
    size: A4 portrait;
    margin: 16mm 14mm 17mm 14mm;
    @bottom-left {{
      content: "Análisis de Presupuesto y Medición · Rehabilitación C/ Molí, 3, Maó (Menorca)";
      font-family: 'Segoe UI', Arial, sans-serif;
      font-size: 7.5pt;
      color: #718096;
    }}
    @bottom-right {{
      content: "Página " counter(page) " de " counter(pages);
      font-family: 'Segoe UI', Arial, sans-serif;
      font-size: 7.5pt;
      color: #718096;
    }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Roboto, Arial, sans-serif;
    color: #1a202c;
    font-size: 9.2pt;
    line-height: 1.45;
    margin: 0;
    background: #fff;
  }}

  /* Cabecera corporativa */
  .doc-header {{
    background: linear-gradient(135deg, #0f2942 0%, #1b4965 100%);
    color: #fff;
    padding: 20px 24px;
    border-radius: 6px;
    margin-bottom: 16px;
  }}
  .doc-kicker {{
    font-size: 8pt;
    text-transform: uppercase;
    letter-spacing: 1.4px;
    color: #90cdf4;
    font-weight: 700;
    margin-bottom: 4px;
  }}
  .doc-title {{
    font-size: 18pt;
    font-weight: 800;
    margin: 0 0 4px 0;
    letter-spacing: -0.2px;
  }}
  .doc-subtitle {{
    font-size: 10pt;
    color: #e2e8f0;
    margin: 0 0 14px 0;
  }}
  .meta-grid {{
    display: table;
    width: 100%;
    border-top: 1px solid rgba(255,255,255,0.2);
    padding-top: 10px;
    font-size: 8.3pt;
  }}
  .meta-cell {{
    display: table-cell;
    width: 25%;
    vertical-align: top;
    padding-right: 8px;
  }}
  .meta-label {{
    display: block;
    font-size: 7pt;
    text-transform: uppercase;
    letter-spacing: 0.6px;
    color: #90cdf4;
    margin-bottom: 2px;
  }}
  .meta-val {{
    font-weight: 600;
    color: #fff;
  }}

  /* KPI cards */
  .kpi-row {{
    display: table;
    width: 100%;
    border-spacing: 8px 0;
    margin: 0 -8px 14px -8px;
  }}
  .kpi-card {{
    display: table-cell;
    width: 25%;
    background: #f8fafc;
    border: 1px solid #cbd5e0;
    border-top: 3.5px solid #1b4965;
    border-radius: 5px;
    padding: 10px 12px;
    vertical-align: top;
  }}
  .kpi-card.alert {{ border-top-color: #c53030; background: #fff5f5; border-color: #feb2b2; }}
  .kpi-card.warn {{ border-top-color: #dd6b20; background: #fffaf0; border-color: #fbd38d; }}
  .kpi-card.info {{ border-top-color: #2b6cb0; background: #ebf8ff; border-color: #bee3f8; }}
  .kpi-label {{
    font-size: 7.3pt;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    color: #4a5568;
    font-weight: 700;
    margin-bottom: 4px;
  }}
  .kpi-value {{
    font-size: 13.5pt;
    font-weight: 800;
    color: #1a202c;
    line-height: 1.15;
  }}
  .kpi-card.alert .kpi-value {{ color: #9b2c2c; }}
  .kpi-card.info .kpi-value {{ color: #1a365d; }}
  .kpi-card.warn .kpi-value {{ color: #9c4221; }}
  .kpi-sub {{
    font-size: 7.5pt;
    color: #4a5568;
    margin-top: 4px;
  }}

  /* Secciones */
  h2 {{
    font-size: 12pt;
    color: #0f2942;
    border-bottom: 2px solid #0f2942;
    padding-bottom: 4px;
    margin: 18px 0 10px 0;
    page-break-after: avoid;
    text-transform: uppercase;
    letter-spacing: 0.4px;
  }}
  h3 {{
    font-size: 10pt;
    color: #1b4965;
    margin: 12px 0 6px 0;
    page-break-after: avoid;
  }}
  p {{ margin: 0 0 8px 0; text-align: justify; }}

  /* Callouts */
  .callout {{
    background: #f7fafc;
    border-left: 4px solid #1b4965;
    padding: 10px 14px;
    border-radius: 0 4px 4px 0;
    margin: 10px 0 12px 0;
    page-break-inside: avoid;
  }}
  .callout.danger {{ background: #fff5f5; border-left-color: #c53030; }}
  .callout.warning {{ background: #fffaf0; border-left-color: #dd6b20; }}
  .callout.success {{ background: #f0fff4; border-left-color: #2f855a; }}
  .callout-title {{
    font-weight: 700;
    color: #0f2942;
    margin-bottom: 4px;
    font-size: 9.3pt;
  }}
  .callout.danger .callout-title {{ color: #9b2c2c; }}
  .callout.warning .callout-title {{ color: #9c4221; }}
  .callout.success .callout-title {{ color: #22543d; }}

  /* Chart box */
  .chart-box {{
    border: 1px solid #cbd5e0;
    border-radius: 5px;
    padding: 12px 14px 8px 14px;
    background: #fcfdff;
    margin: 10px 0 14px 0;
    page-break-inside: avoid;
  }}
  .chart-title {{
    font-size: 9pt;
    font-weight: 700;
    color: #0f2942;
    margin-bottom: 8px;
  }}

  /* Tables */
  table {{
    width: 100%;
    border-collapse: collapse;
    margin: 8px 0 14px 0;
    font-size: 8.1pt;
  }}
  thead {{ display: table-header-group; }}
  tr {{ page-break-inside: avoid; }}
  th {{
    background: #0f2942;
    color: #fff;
    font-weight: 700;
    padding: 6px 6px;
    border: 1px solid #0f2942;
    text-align: left;
    font-size: 7.6pt;
    letter-spacing: 0.2px;
  }}
  td {{
    padding: 5px 6px;
    border: 1px solid #cbd5e0;
    vertical-align: top;
  }}
  tbody tr:nth-child(even) {{ background: #f8fafc; }}
  .tr {{ text-align: right; white-space: nowrap; }}
  .tc {{ text-align: center; }}
  .mono {{ font-family: Consolas, 'Courier New', monospace; font-size: 7.7pt; }}
  .subnote {{ font-size: 7.2pt; color: #4a5568; margin-top: 2px; line-height: 1.3; }}
  .total-row td {{
    background: #edf2f7 !important;
    border-top: 2px solid #0f2942;
    border-bottom: 2px solid #0f2942;
    font-size: 8.4pt;
    padding: 7px 6px;
  }}
  .cap-header-row {{ page-break-after: avoid; break-after: avoid; }}
  .page-break-row {{ page-break-before: always; break-before: page; }}
  .cap-header-row td {{
    background: #e2e8f0 !important;
    color: #0f2942;
    font-weight: 800;
    font-size: 7.9pt;
    padding: 6px 8px;
    border-top: 1.5px solid #1b4965;
  }}
  .neg {{ color: #c53030; }}
  .warn {{ color: #c05621; }}
  .pos {{ color: #2f855a; }}

  /* Badges */
  .badge {{
    display: inline-block;
    padding: 2px 6px;
    border-radius: 3px;
    font-size: 7pt;
    font-weight: 700;
    white-space: nowrap;
  }}
  .badge-red {{ background: #fed7d7; color: #9b2c2c; border: 1px solid #feb2b2; }}
  .badge-orange {{ background: #feebc8; color: #9c4221; border: 1px solid #fbd38d; }}
  .badge-yellow {{ background: #fefcbf; color: #975a16; border: 1px solid #f6e05e; }}
  .badge-green {{ background: #c6f6d5; color: #22543d; border: 1px solid #9ae6b4; }}

  /* Focus cards Top 10 */
  .focus-card {{
    border: 1px solid #cbd5e0;
    border-left: 4px solid #c53030;
    border-radius: 4px;
    padding: 8px 11px;
    margin-bottom: 8px;
    background: #fff;
    page-break-inside: avoid;
  }}
  .focus-head {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    font-size: 8.8pt;
    margin-bottom: 4px;
    gap: 10px;
  }}
  .focus-num {{
    display: inline-block;
    background: #c53030;
    color: #fff;
    font-weight: 800;
    font-size: 7.4pt;
    padding: 1px 5px;
    border-radius: 3px;
    margin-right: 4px;
  }}
  .focus-money {{ font-size: 8.2pt; white-space: nowrap; }}
  .focus-meta {{
    font-size: 7.7pt;
    color: #4a5568;
    background: #f7fafc;
    padding: 3px 7px;
    border-radius: 3px;
    margin-bottom: 5px;
    display: flex;
    gap: 16px;
    flex-wrap: wrap;
  }}
  .focus-desc {{
    margin: 0;
    font-size: 8.2pt;
    color: #2d3748;
    text-align: justify;
  }}

  /* Incidencias de medición */
  .inc-grid {{
    display: table;
    width: 100%;
    border-collapse: separate;
    border-spacing: 0 7px;
  }}
  .inc-item {{
    border: 1px solid #cbd5e0;
    border-left: 4px solid #dd6b20;
    border-radius: 4px;
    padding: 6.5px 10px;
    background: #fffdf9;
    margin-bottom: 6px;
    page-break-inside: avoid;
  }}
  .inc-item.err {{ border-left-color: #c53030; background: #fff9f9; }}
  .inc-title {{ font-weight: 700; font-size: 8.5pt; color: #1a202c; margin-bottom: 2px; }}
  .inc-body {{ font-size: 8pt; color: #2d3748; margin: 0; line-height: 1.38; }}

  /* Listas */
  ul, ol {{ margin: 4px 0 10px 0; padding-left: 18px; }}
  li {{ margin-bottom: 4px; text-align: justify; }}

  .page-break {{ page-break-before: always; }}

  /* Tabla pequeña para escenarios */
  .compact-table th, .compact-table td {{ font-size: 8.2pt; padding: 6px 8px; }}
  .small-table th, .small-table td {{ font-size: 7.4pt; padding: 4px 4.5px; }}
</style>
</head>
<body>

<!-- CABECERA -->
<div class="doc-header">
  <div class="doc-kicker">Informe Técnico-Económico de Auditoría · Mercado de Construcción en Menorca</div>
  <div class="doc-title">ANÁLISIS DE PRESUPUESTO Y MEDICIÓN</div>
  <div class="doc-subtitle">Obra de Rehabilitación Integral (Estructura, Cubierta, Fachada e Instalaciones) — <strong>C/ Molí, 3, Maó (Menorca)</strong></div>
  <div class="meta-grid">
    <div class="meta-cell">
      <span class="meta-label">Oferta Analizada</span>
      <span class="meta-val">Cirlan Inversiones S.L.</span>
    </div>
    <div class="meta-cell">
      <span class="meta-label">Fecha Oferta / Análisis</span>
      <span class="meta-val">29/09/2026 · Rev. Dic. 2026</span>
    </div>
    <div class="meta-cell">
      <span class="meta-label">Alcance Auditado</span>
      <span class="meta-val">8 Capítulos · 50 Partidas</span>
    </div>
    <div class="meta-cell">
      <span class="meta-label">Importe Ofertado (s/ IVA)</span>
      <span class="meta-val">{fmt_eur(tot_pdf)}</span>
    </div>
  </div>
</div>

<!-- KPI ROW -->
<div class="kpi-row">
  <div class="kpi-card">
    <div class="kpi-label">Presupuesto Ofertado</div>
    <div class="kpi-value">{fmt_eur(tot_pdf, 0)}</div>
    <div class="kpi-sub">GG+BI en precios unitarios · Sin IVA indicado</div>
  </div>
  <div class="kpi-card info">
    <div class="kpi-label">Rango Mercado Menorca</div>
    <div class="kpi-value">{fmt_eur(tot_min, 0)} – {fmt_eur(tot_max, 0)}</div>
    <div class="kpi-sub">Valor medio de referencia: <strong>{fmt_eur(tot_mid, 0)}</strong></div>
  </div>
  <div class="kpi-card alert">
    <div class="kpi-label">Sobreprecio Estimado</div>
    <div class="kpi-value">+{fmt_eur(diff_mid, 0)} ({fmt_pct(pct_mid)})</div>
    <div class="kpi-sub">Incluso vs. techo mercado: <strong>+{fmt_eur(diff_max, 0)} ({fmt_pct(pct_max)})</strong></div>
  </div>
  <div class="kpi-card warn">
    <div class="kpi-label">Alertas Detectadas</div>
    <div class="kpi-value">{n_crit} críticas · 6 med.</div>
    <div class="kpi-sub">{n_crit} partidas &gt;+45 % · {fmt_eur(tot_pa, 0)} ({fmt_num(pct_pa,1)} %) en PA opacas</div>
  </div>
</div>

<!-- VEREDICTO -->
<div class="callout danger">
  <div class="callout-title">CONCLUSIÓN EJECUTIVA: EXISTEN SOBREPRECIOS MUY SEVEROS E INCIDENCIAS DE MEDICIÓN</div>
  El presupuesto ofertado por Cirlan Inversiones S.L. (<strong>{fmt_eur(tot_pdf)}</strong> sin IVA) presenta una <strong>desviación media del {fmt_pct(pct_mid)} (+{fmt_eur(diff_mid)})</strong> respecto a los precios reales de contrata en Menorca para las mismas mediciones, superando en <strong>+{fmt_eur(diff_max)} ({fmt_pct(pct_max)})</strong> incluso el <strong>techo de mercado insular</strong> (escenario conservador con sobrecoste de insularidad, logística de casco urbano de Maó y margen de contrata incluidos). El sobrecoste se concentra principalmente en el <strong>acero estructural</strong> (9,10 €/kg instalado), el <strong>apuntalamiento</strong> (medido vigueta a vigueta × 4 plantas), la <strong>instalación eléctrica</strong> (+302 %), las <strong>partidas alzadas sin desglose</strong> ({fmt_eur(tot_pa)}) y los trabajos de fachada y acabados. <strong>No se recomienda la adjudicación en los términos actuales</strong> sin una revisión profunda de precios, corrección de errores de medición y solicitud de ofertas comparativas.
</div>

<h2>1. Metodología y Marco de Referencia en Menorca (2025–2026)</h2>
<p>Para realizar una comparación justa y defendible frente a la constructora y la Dirección Facultativa, todas las partidas han sido contrastadas contra <strong>precios reales de contrata directa en Menorca (venta sin IVA, incluyendo Gastos Generales y Beneficio Industrial)</strong>, dado que el presupuesto analizado iguala el PEM y el Presupuesto de Contrata ({fmt_eur(tot_pdf)}) integrando el margen directamente en cada precio unitario.</p>
<p>Los rangos de referencia (Mínimo–Máximo) incorporan explícitamente las particularidades del mercado menorquín en 2025–2026: <strong>sobrecoste estructural de insularidad (+15 % a +25 % sobre península)</strong> por transporte marítimo de acero, perfiles, carpinterías y morteros técnicos; disponibilidad limitada de mano de obra cualificada local; exigencias anticorrosivas por ambiente salino marino (clases C4/C5); compatibilidad con fábrica de marès; y restricciones logísticas propias de una obra de rehabilitación en el núcleo urbano de Maó.</p>
<p>Criterio de clasificación (semáforo frente al valor medio de referencia en Menorca): <span class="badge badge-red">Sobreprecio crítico (&gt; +45 %)</span> &nbsp; <span class="badge badge-orange">Elevado (+20 % a +45 %)</span> &nbsp; <span class="badge badge-yellow">Banda alta (+5 % a +20 %)</span> &nbsp; <span class="badge badge-green">En mercado / económico (≤ +5 %)</span>. Del total de 50 partidas: <strong>{n_crit} están en nivel crítico</strong>, <strong>{n_elev} en nivel elevado</strong>, <strong>{n_band} en banda alta</strong> y <strong>{n_ok} en precio de mercado o económico</strong>.</p>

<h2>2. Resumen Comparativo por Capítulos</h2>
<div class="chart-box">
  <div class="chart-title">Comparativa Gráfica por Capítulo: Presupuesto Ofertado vs. Referencia de Mercado en Menorca (€ sin IVA)</div>
  {build_svg_chart()}
</div>

<table>
  <thead>
    <tr>
      <th class="tc" style="width:5%;">Cap.</th>
      <th style="width:27%;">Descripción del Capítulo</th>
      <th class="tr" style="width:12%;">Ofertado PDF</th>
      <th class="tr" style="width:6%;">Peso</th>
      <th class="tr" style="width:15%;">Horquilla Menorca</th>
      <th class="tr" style="width:11%;">Media Ref.</th>
      <th class="tr" style="width:10%;">Desv. (€)</th>
      <th class="tr" style="width:7%;">Desv. %</th>
      <th class="tc" style="width:7%;">Estado</th>
    </tr>
  </thead>
  <tbody>
    {"".join(cap_rows_html)}
  </tbody>
</table>

<div class="page-break"></div>

<h2>3. Top 10 Focos de Sobreprecio (Análisis Técnico-Económico)</h2>
<p>Las diez partidas siguientes representan <strong>170.967,14 €</strong> (el <strong>61,8 %</strong> del presupuesto) y concentran aproximadamente <strong>84.000 €</strong> del sobrecoste medio detectado. Son los puntos prioritarios de impugnación o negociación:</p>

{"".join(top10_html)}

<div class="callout warning">
  <div class="callout-title">Otras partidas con desviaciones significativas a revisar</div>
  <ul>
    <li><strong>Limpieza de paredes interiores (<code>01.06.03</code>):</strong> 338 m² × 9,88 €/m² = <strong>3.339,44 €</strong>. Resulta más caro limpiar con pulverizador las paredes de dos viviendas que pintarlas enteras con imprimación y dos manos (<code>01.06.04</code>: 9,68 €/m² = 3.271,84 €). Referencia: 3,00–5,50 €/m².</li>
    <li><strong>Limpieza exterior de fachadas y trasteros (<code>04.05.01</code> y <code>04.05.03</code>):</strong> 707,88 m² × 9,96 €/m² = <strong>7.050,48 €</strong>, teniendo el andamio pagado aparte (22.706 €). Referencia Menorca: 4,50–7,50 €/m². En contraste, la pintura exterior transpirable (17,57 €/m²) sí es coherente con el mercado insular.</li>
    <li><strong>Refuerzo CFRP Sika CarboDur (<code>02.03</code>):</strong> 12,94 ml × 250,55 €/ml = <strong>3.242,12 €</strong> frente a 130–185 €/ml habituales en Menorca.</li>
    <li><strong>Gestión de residuos RCD (<code>06.01</code>):</strong> 11,25 m³ × 196,06 €/m³ = <strong>2.205,68 €</strong>. En Menorca el servicio de cuba de 5–6 m³ con transporte y canon de gestor autorizado (Es Milà) ronda 180–280 €/cuba (35–55 €/m³, o 65–110 €/m³ incluyendo bajada manual en casco urbano).</li>
    <li><strong>Seguridad y Salud (<code>07.03</code>):</strong> Partida alzada de <strong>7.500,00 €</strong> con descripción genérica de obra nueva (redes S/V/T, huecos de ascensor, marquesinas) cuando el andamio (22.706 €) y las protecciones interiores (2.383 €) se abonan en partidas independientes.</li>
  </ul>
</div>

<div class="page-break"></div>

<h2>4. Auditoría de Mediciones, Errores Aritméticos y Duplicidades</h2>
<p>La revisión línea por línea de las hojas de medición del PDF ha puesto de manifiesto <strong>seis incidencias objetivas</strong> (errores de unidades, líneas omitidas, líneas sin descripción y posibles duplicidades entre partidas) que deben corregirse antes de cualquier contratación:</p>

<div class="inc-item err">
  <div class="inc-title">M1 · Error de unidades y longitudes en el acero estructural (<code>01.03.04</code> vs. resto del Cap. 01) — Impacto: +1.101,45 €</div>
  <p class="inc-body">En todas las partidas estructurales (<code>01.02.01</code>, <code>01.03.01</code>, <code>01.03.02</code>, <code>01.03.03</code> y <code>01.03.05</code>) el forjado cuenta con <strong>50 viguetas</strong> (Tramo 1: 18 · Tramo 2: 13 · Tramo 3: 17 · Tramo 4: 2). Sin embargo, en el suministro de acero (<code>01.03.04</code>) se miden <strong>20 perfiles en Tramo 1</strong> (15 IPE-180 + 3 IPE-200 + 2 IPE-240 = <strong>52 perfiles totales</strong>), mientras que las pletinas de ese mismo tramo suman <code>26 + 6 + 4 = 36 uds</code> (= <strong>18 perfiles × 2</strong>). Hay <strong>2 perfiles IPE-180 medidos por error</strong> (<code>2 × 4,35 m × 19,27 kg/m = 167,65 kg × 6,57 € = 1.101,45 €</code>). Además, en Tramo 1 se suministran 4,35 m para una colocación de 4,37 m (el acero resultaría 2 cm más corto que el vano), mientras en Tramo 3.2 se suministran 5,20 m para colocar 5,05 m.</p>
</div>

<div class="inc-item err">
  <div class="inc-title">M2 · Posible duplicidad en el enlucido de apoyos de perfiles (<code>01.06.02</code> vs. <code>01.03.03</code> y <code>01.03.05</code>) — Impacto: hasta 2.345,75 €</div>
  <p class="inc-body">La partida <code>01.06.02</code> factura <strong>2.345,75 €</strong> (<code>100 × 0,25 × 0,50 = 12,50 m²</code> a <strong>187,66 €/m²</strong>, es decir, 23,46 €/apoyo) por enlucir con mortero blanco los 100 apoyos de perfiles. Sin embargo, la partida <code>01.03.03</code> (<em>Huecos muros para apoyo de viguetas</em>, 100 ud × 68,57 € = 6.857 €) ya establece literalmente que incluye <em>«reposición de fábrica y revestimientos y todos los medios auxiliares necesarios»</em>, y <code>01.03.05</code> incluye <em>«remates de albañilería necesarios»</em>. Se está cobrando dos veces el remate de los mismos 100 alojamientos.</p>
</div>

<div class="inc-item err">
  <div class="inc-title">M3 · Sobredimensionamiento del criterio de medición del apuntalamiento (<code>01.02.01</code>) — Impacto: ~14.000 – 18.000 €</div>
  <p class="inc-body">La medición multiplica la longitud de <strong>cada una de las 50 viguetas individuales × 4 niveles</strong> (<code>927,84 ml</code> a 32,99 €/ml = 30.609,44 €). Técnicamente, el apeo de un forjado unidireccional se realiza mediante <strong>sopandas transversales</strong> (perpendiculares a las viguetas cada 1,5–2,0 m) que recogen todas las viguetas simultáneamente, y la propia descripción especifica un sistema <strong>secuencial por crujías con traslado progresivo</strong> del mismo material. Medir por metro lineal de vigueta individual infla artificialmente la cantidad y eleva el coste a <strong>214 €/m² de forjado intervenido</strong>.</p>
</div>

<div class="inc-item err">
  <div class="inc-title">M4 · Línea fantasma sin descripción que duplica los residuos (<code>06.01</code>) — Impacto: +1.111,66 €</div>
  <p class="inc-body">Las cuatro líneas descritas de escombros (cielo raso 1,06 m³ + hormigón saneado 3,75 m³ + morteros 0,72 m³ + persianas 0,05 m³) suman exactamente <strong>5,58 m³</strong>. A continuación figura una quinta línea <strong>sin ningún concepto descriptivo</strong> (<code>1,5 × 3,78 = 5,67 m³</code>) que dobla el volumen hasta 11,25 m³. Asimismo, en la línea de <em>persianas</em> se multiplica por <code>1,5</code> (coeficiente de esponjamiento) omitiendo multiplicar por las <strong>16 unidades</strong> desmontadas.</p>
</div>

<div class="inc-item">
  <div class="inc-title">M5 · Línea de coronación de muros omitida en la suma de fachadas (<code>04.05.01</code> y <code>04.05.02</code>) — Impacto: -269,79 €</div>
  <p class="inc-body">En ambas partidas de limpieza y pintura exterior aparece una última línea de medición (<code>32,65 × 0,30</code>, correspondiente a la albardilla/coronación de los muros de cubierta: <code>12,80 + 19,85 = 32,65 ml</code>) sin columna de unidades ni parcial calculado, por lo que sus <strong>9,80 m²</strong> no están sumados en los 571,93 m² totales. Debe regularizarse en medición cerrada para evitar reclamaciones posteriores de obra ejecutada.</p>
</div>

<div class="inc-item">
  <div class="inc-title">M6 · Incoherencia de superficie en Vivienda 8 y demolición de falsos techos (<code>01.01.01</code>, <code>01.01.02</code>, <code>01.04.01</code>)</div>
  <p class="inc-body">La Vivienda 8 se mide como <strong>65,00 m²</strong> en protección de elementos existentes (<code>01.01.01</code>), pero como <strong>70,00 m²</strong> en falso techo nuevo (<code>01.04.01</code>) y pintura de techos (<code>01.06.01</code>). Además, se presupuestan únicamente <strong>23,45 m²</strong> de demolición de falso techo (<code>01.01.02</code>) frente a <strong>143,00 m²</strong> de falso techo nuevo: conviene verificar en visita que los 119,55 m² restantes son realmente techo de yeso directo sobre forjado y no falsos techos previos que generarían un sobrecoste de demolición.</p>
</div>

<div class="page-break"></div>

<h2>5. Riesgos Contractuales, Partidas Opacas y Omisiones Relevantes</h2>
<ul>
  <li><strong>IVA no indicado:</strong> El resumen final (Pág. 1) no indica si se aplica el <strong>10 %</strong> (tipo reducido para obras de rehabilitación/renovación en comunidades de propietarios que cumplan los requisitos del Art. 91 Ley IVA) o el <strong>21 %</strong> general. La diferencia supone <strong>30.426,51 €</strong> sobre la oferta actual.</li>
  <li><strong>17,8 % del presupuesto en Partidas Alzadas sin descomposición ({fmt_eur(tot_pa)}):</strong> Las partidas <code>01.05.02</code> (13.498 €), <code>04.03.01</code> (3.944 €), <code>04.03.02</code> (1.893 €), <code>05.01</code> (15.000 €), <code>05.02</code> (7.500 €) y <code>07.03</code> (7.500 €) carecen de medición verificable o presupuesto desglosado, otorgando total discrecionalidad económica al contratista.</li>
  <li><strong>Tasas municipales y ocupación de vía pública (Ajuntament de Maó):</strong> No se especifica si el presupuesto incluye tasas de ocupación de vía pública para los 589 m² de andamio y las cubas de escombro, proyecto/certificado de montaje de andamio ni posibles cortes de tráfico. Tampoco se fija el <strong>número de meses de alquiler de andamio incluidos</strong> en los 22.705,95 €.</li>
  <li><strong>Referencia a unidad inexistente («N-13»):</strong> La partida <code>04.02.03</code> indica que <em>«el refuerzo de dintel se abonará con la unidad N-13»</em>, código que no existe en el documento. Si al retirar los 16 cajones aparecen dinteles deteriorados, quedará abierto a precio contradictorio.</li>
  <li><strong>Exclusión de reparaciones eléctricas:</strong> Tras abonar 7.500 € por la revisión eléctrica (<code>05.02</code>), cualquier defecto detectado en cuadros, centralización de contadores o derivaciones comunitarias generará un presupuesto adicional completo.</li>
  <li><strong>Control de calidad estructural ausente del Cap. 08:</strong> Las partidas <code>01.03.06</code>, <code>02.02</code> y <code>02.03</code> exigen ensayos de adherencia, controles de soldadura y Plan de Calidad, pero el Cap. 08 (400 €) solo contempla pruebas de estanqueidad de cubierta.</li>
  <li><strong>Falta de condiciones contractuales básicas:</strong> El documento no fija plazo de ejecución, calendario de ocupación/afección a viviendas (crítico con apuntalamiento a 4 niveles), forma de pago, retenciones de garantía ni validez de oferta.</li>
</ul>

<div class="page-break"></div>

<h2>6. Auditoría Completa Partida a Partida (50 Partidas)</h2>
<p>Tabla comparativa íntegra de todas las partidas del presupuesto de Cirlan Inversiones S.L. frente a la horquilla y media de mercado en Menorca (2025–2026, precios de contrata sin IVA, manteniendo las mediciones literales del PDF para aislar el efecto precio):</p>

<table class="small-table">
  <thead>
    <tr>
      <th class="tc" style="width:7%;">Código</th>
      <th style="width:31%;">Descripción y Observación Técnica</th>
      <th class="tc" style="width:4%;">Ud</th>
      <th class="tr" style="width:7%;">Med. PDF</th>
      <th class="tr" style="width:9%;">P.U. PDF</th>
      <th class="tr" style="width:10%;">Imp. PDF</th>
      <th class="tr" style="width:10%;">Ref. Menorca</th>
      <th class="tr" style="width:9%;">Imp. Medio</th>
      <th class="tr" style="width:7%;">Dif. (€)</th>
      <th class="tc" style="width:6%;">Estado</th>
    </tr>
  </thead>
  <tbody>
    {"".join(full_rows_html)}
    <tr class="total-row">
      <td colspan="5"><strong>TOTAL GENERAL (50 PARTIDAS · SIN IVA)</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_pdf)}</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_min,0)}–{fmt_eur(tot_max,0)}</strong></td>
      <td class="tr"><strong>{fmt_eur(tot_mid)}</strong></td>
      <td class="tr neg"><strong>+{fmt_eur(diff_mid,0)}</strong></td>
      <td class="tc"><span class="badge badge-red">{fmt_pct(pct_mid)}</span></td>
    </tr>
  </tbody>
</table>

<div class="page-break"></div>

<h2>7. Escenarios Económicos y Plan de Acción Recomendado</h2>
<p>Consolidando tanto la <strong>corrección de precios unitarios a mercado real de Menorca</strong> como el <strong>ajuste de errores y criterios de medición</strong> (2 perfiles IPE duplicados, línea fantasma de residuos, posible duplicidad de enlucido de apoyos y racionalización del apuntalamiento), el presupuesto real de esta rehabilitación se sitúa en las siguientes bandas:</p>

<table class="compact-table">
  <thead>
    <tr>
      <th style="width:28%;">Escenario</th>
      <th style="width:36%;">Hipótesis Aplicada</th>
      <th class="tr" style="width:18%;">Importe s/ IVA</th>
      <th class="tr" style="width:18%;">Ahorro vs. Oferta</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>Oferta Actual (Cirlan)</strong></td>
      <td>Presupuesto original tal como está redactado (con errores y sobreprecios)</td>
      <td class="tr neg"><strong>{fmt_eur(tot_pdf)}</strong></td>
      <td class="tr">—</td>
    </tr>
    <tr>
      <td><strong>Escenario Conservador (Techo Menorca)</strong></td>
      <td>Precios en banda alta de Menorca + corrección de errores objetivos de medición</td>
      <td class="tr"><strong>190.000 – 204.000 €</strong></td>
      <td class="tr pos"><strong>72.600 – 86.600 € (-26 % a -31 %)</strong></td>
    </tr>
    <tr>
      <td><strong>Escenario Objetivo Negociación</strong></td>
      <td>Precios medios de contrata Menorca tras licitación con 3 constructoras locales</td>
      <td class="tr pos"><strong>165.000 – 185.000 €</strong></td>
      <td class="tr pos"><strong>91.600 – 111.600 € (-33 % a -40 %)</strong></td>
    </tr>
    <tr>
      <td><strong>Escenario Optimizado por Gremios</strong></td>
      <td>Contratación directa de especialidades clave (acero, electricidad, aluminio) + albañilería</td>
      <td class="tr pos"><strong>140.000 – 160.000 €</strong></td>
      <td class="tr pos"><strong>116.600 – 136.600 € (-42 % a -49 %)</strong></td>
    </tr>
  </tbody>
</table>

<div class="callout success">
  <div class="callout-title">Hoja de Ruta Recomendada para la Propiedad / Comunidad (7 Pasos Concretos)</div>
  <ol>
    <li><strong>Solicitar al técnico redactor unas mediciones ciegas corregidas:</strong> Subsanar las 6 incidencias de medición (M1 a M6), sustituir el criterio de apuntalamiento por m²/fase o ml de sopanda, y eliminar las referencias rotas (<em>unidad N-13</em>) antes de pedir precios comparativos.</li>
    <li><strong>Pedir un mínimo de 2–3 ofertas adicionales a constructoras locales de Menorca</strong> sobre las mediciones ciegas corregidas, comparando en estricta igualdad de condiciones.</li>
    <li><strong>Exigir el desglose inmediato de todas las Partidas Alzadas (49.335 €):</strong> No aceptar precios cerrados sin medición ni desglose en <code>01.05.02</code> (13.498 €), <code>05.01</code> (15.000 €), <code>05.02</code> (7.500 €), <code>04.03.01/02</code> (5.838 €) y <code>07.03</code> (7.500 €).</li>
    <li><strong>Segregar o contrastar directamente el Capítulo 05 (Electricidad) y el Acero/Aluminio:</strong> Un instalador electricista habilitado en Menorca puede ejecutar puesta a tierra + revisión completa por <strong>4.000 – 7.500 €</strong> frente a los 22.500 € ofertados (ahorro directo de hasta 15.000 €). Lo mismo aplica al suministro de los 6.020 kg de IPE + pletinas (ahorro directo de 15.000–20.000 €) y a las 16 persianas mallorquinas de aluminio marino.</li>
    <li><strong>Auditar el precio del acero y la justificación de las 100 pletinas:</strong> Confirmar con el calculista si los 1.633 kg de pletinas laterales (120×4 mm a toda longitud a ambos lados) son estrictamente necesarios en todas las crujías y exigir el suministro en rango de mercado (≤ 4,00 €/kg) y el conjunto instalado ≤ 6,50 €/kg.</li>
    <li><strong>Cerrar por contrato los «costes ocultos»:</strong> Dejar explícitos por escrito el tipo de IVA aplicable (10 % vs. 21 %), el número de meses de alquiler de andamio incluidos, quién asume las tasas municipales de ocupación de vía pública en Maó, y los ensayos de control de calidad estructural.</li>
    <li><strong>Establecer contrato a precio cerrado con certificaciones a origen:</strong> Fijar plazo de ejecución, plan de afección a viviendas ocupadas, retención de garantía del 5 % durante 1 año y prohibición de precios contradictorios no aprobados previamente por escrito por la propiedad y la Dirección Facultativa.</li>
  </ol>
</div>

</body>
</html>
"""

with open(HTML_PATH, "w", encoding="utf-8") as f:
    f.write(html_doc)

print(f"HTML generado: {HTML_PATH}")

# Convertir a PDF con Edge / Chrome headless
edge_paths = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
]
browser_exe = next((p for p in edge_paths if os.path.exists(p)), None)
if not browser_exe:
    raise RuntimeError("No se encontró Edge ni Chrome para generar el PDF.")

file_url = "file:///" + HTML_PATH.replace("\\", "/")
res = subprocess.run([
    browser_exe,
    "--headless=new",
    "--disable-gpu",
    "--no-pdf-header-footer",
    f"--print-to-pdf={PDF_PATH}",
    file_url,
], capture_output=True, text=True)

if res.returncode != 0 or not os.path.exists(PDF_PATH):
    # Fallback sin =new
    res = subprocess.run([
        browser_exe,
        "--headless",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={PDF_PATH}",
        file_url,
    ], capture_output=True, text=True)

if os.path.exists(PDF_PATH):
    print(f"PDF generado correctamente: {PDF_PATH} ({os.path.getsize(PDF_PATH):,} bytes)")
else:
    raise RuntimeError(f"Fallo al generar PDF: {res.stderr}")
