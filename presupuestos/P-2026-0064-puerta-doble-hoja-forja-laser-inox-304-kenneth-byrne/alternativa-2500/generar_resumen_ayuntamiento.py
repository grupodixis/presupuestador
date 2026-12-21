import os
import subprocess

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"

html_content = """<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Presupuesto P-2026-0064-AYTO — Puerta Doble Hoja Exterior Acero Inox Negro · Kenneth Byrne</title>
  <style>
    @page { size: A4 portrait; margin: 14mm 15mm; }
    * { box-sizing: border-box; }
    body {
      font-family: 'Segoe UI', Arial, Helvetica, sans-serif;
      color: #1e293b;
      margin: 0;
      font-size: 9.5pt;
      line-height: 1.42;
      background: #fff;
    }
    .header {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      border-bottom: 3px solid #0f172a;
      padding-bottom: 10px;
      margin-bottom: 16px;
    }
    .brand-group { display: flex; align-items: center; gap: 12px; }
    .logo { width: 44px; height: 44px; filter: brightness(0) saturate(100%); }
    .subbrand { font-size: 7.8pt; color: #b45309; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; }
    .brand { font-size: 13.5pt; font-weight: 800; color: #0f172a; margin-top: 1px; }
    .company-info { text-align: right; font-size: 8pt; color: #475569; line-height: 1.35; }

    h1 {
      font-size: 12pt;
      color: #0f172a;
      margin: 0 0 12px 0;
      font-weight: 800;
      text-transform: uppercase;
      letter-spacing: 0.02em;
    }

    table.meta {
      width: 100%;
      border-collapse: collapse;
      margin-bottom: 18px;
      font-size: 8.8pt;
    }
    table.meta td { padding: 5.5px 8px; border: 1px solid #cbd5e1; }
    table.meta td.lbl { background: #f1f5f9; font-weight: 700; width: 18%; color: #334155; }

    table.items {
      width: 100%;
      border-collapse: collapse;
      margin-bottom: 16px;
    }
    table.items th {
      background: #0f172a;
      color: #fff;
      padding: 7px 8px;
      font-size: 8.6pt;
      text-align: left;
    }
    table.items td {
      padding: 9px 8px;
      border-bottom: 1px solid #cbd5e1;
      vertical-align: top;
      font-size: 8.8pt;
    }
    .desc { display: block; font-size: 8.1pt; color: #475569; margin-top: 3px; }
    .center { text-align: center; white-space: nowrap; }
    .right { text-align: right; white-space: nowrap; }
    .bold { font-weight: 700; }

    .totals-wrap { display: flex; justify-content: flex-end; margin-bottom: 22px; }
    table.totals { width: 46%; border-collapse: collapse; }
    table.totals td { padding: 6px 10px; border: 1px solid #cbd5e1; font-size: 9.2pt; }
    table.totals .grand { background: #fef3c7; font-weight: 800; font-size: 10.5pt; color: #0f172a; }

    .notes {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 4px;
      padding: 10px 12px;
      font-size: 8.4pt;
      margin-bottom: 28px;
    }
    .notes h3 {
      margin: 0 0 6px 0;
      font-size: 8.8pt;
      color: #0f172a;
      text-transform: uppercase;
      letter-spacing: 0.03em;
    }
    .notes ul { margin: 0 0 0 16px; padding: 0; }
    .notes li { margin-bottom: 3.5px; }

    .signs {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 28px;
      margin-top: 24px;
      font-size: 8.4pt;
    }
    .sign-box {
      border-top: 1px solid #94a3b8;
      padding-top: 6px;
      color: #475569;
      min-height: 60px;
    }
    .sign-box strong { color: #0f172a; display: block; margin-bottom: 2px; }

    .footer-note {
      position: fixed;
      bottom: 0;
      left: 0;
      right: 0;
      font-size: 7.5pt;
      color: #64748b;
      text-align: center;
      border-top: 1px solid #e2e8f0;
      padding-top: 5px;
    }
  </style>
</head>
<body>
  <div class="header">
    <div class="brand-group">
      <img src="logo-ham.svg" class="logo" alt="HAM">
      <div>
        <div class="subbrand">DIXIS RECURSOS Y SOLUCIONES S.L. · CIF B57825432</div>
        <div class="brand">HAM ESTRUCTURAS METÁLICAS MENORCA</div>
      </div>
    </div>
    <div class="company-info">
      Av. Circunval·lació, 11 · Pol. Ind. Sant Lluís, 07710 (Menorca)<br>
      Tel: +34 971 35 20 18 · WhatsApp: +34 669 769 541<br>
      info@hamenorca.com · www.hamenorca.com
    </div>
  </div>

  <h1>Presupuesto P-2026-0064 — Suministro e Instalación de Puerta Metálica Exterior</h1>

  <table class="meta">
    <tr>
      <td class="lbl">Cliente</td>
      <td><strong>Kenneth Byrne</strong></td>
      <td class="lbl">Fecha</td>
      <td>21 de diciembre de 2026</td>
    </tr>
    <tr>
      <td class="lbl">Ubicación</td>
      <td>Menorca (Illes Balears)</td>
      <td class="lbl">Validez</td>
      <td>30 días naturales</td>
    </tr>
    <tr>
      <td class="lbl">Objeto</td>
      <td colspan="3">Fabricación, acabado exterior en negro (RAL 9005) e instalación de puerta abatible de doble hoja estilo forja en acero inoxidable (1,73 m ancho × 2,30 m altura al centro / ≈ 2,00 m laterales).</td>
    </tr>
  </table>

  <table class="items">
    <thead>
      <tr>
        <th class="center" style="width:6%">Nº</th>
        <th style="width:58%">Concepto</th>
        <th class="center" style="width:7%">Ud.</th>
        <th class="right" style="width:8%">Cant.</th>
        <th class="right" style="width:10%">Precio Ud.</th>
        <th class="right" style="width:11%">Importe</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td class="center bold">01</td>
        <td>
          <strong>Fabricación y suministro de puerta exterior de doble hoja estilo forja en acero inoxidable</strong>
          <span class="desc">Puerta abatible de dos hojas simétricas (1,73 m ancho total × 2,30 m altura máxima al centro y ≈ 2,00 m en laterales), realizada en acero inoxidable AISI 304 con barrotes, arcos superiores y motivos decorativos clásicos tipo forja, equipada con herrajes completos, cerradura exterior con llaves, bisagras reforzadas y pasador al suelo.</span>
        </td>
        <td class="center">ud</td>
        <td class="right bold">1,00</td>
        <td class="right">1.910,00 €</td>
        <td class="right bold">1.910,00 €</td>
      </tr>
      <tr>
        <td class="center bold">02</td>
        <td>
          <strong>Tratamiento protector y pintura de acabado exterior negro (RAL 9005)</strong>
          <span class="desc">Preparación superficial del acero inoxidable, imprimación epoxi de adherencia y acabado en esmalte poliuretano bicomponente negro apto para exterior marino.</span>
        </td>
        <td class="center">ud</td>
        <td class="right bold">1,00</td>
        <td class="right">260,00 €</td>
        <td class="right bold">260,00 €</td>
      </tr>
      <tr>
        <td class="center bold">03</td>
        <td>
          <strong>Transporte e instalación completa en obra</strong>
          <span class="desc">Transporte hasta el emplazamiento, fijación mecánica y química sobre pilares existentes, colgado, nivelación y ajuste final de hojas y cierres.</span>
        </td>
        <td class="center">ud</td>
        <td class="right bold">1,00</td>
        <td class="right">330,00 €</td>
        <td class="right bold">330,00 €</td>
      </tr>
    </tbody>
  </table>

  <div class="totals-wrap">
    <table class="totals">
      <tr>
        <td class="bold">Base Imponible</td>
        <td class="right bold">2.500,00 €</td>
      </tr>
      <tr>
        <td>IVA (21%)</td>
        <td class="right">525,00 €</td>
      </tr>
      <tr class="grand">
        <td>TOTAL PRESUPUESTO</td>
        <td class="right">3.025,00 €</td>
      </tr>
    </table>
  </div>

  <div class="notes">
    <h3>Condiciones Generales y Alcance</h3>
    <ul>
      <li><strong>Incluye:</strong> Medición en obra, fabricación completa en acero inoxidable, herrajes, pintura exterior negro RAL 9005, transporte e instalación sobre hueco existente.</li>
      <li><strong>No incluye:</strong> Trabajos de albañilería u obra civil en pilares/solera, automatización eléctrica, ni tasas o licencias municipales.</li>
      <li><strong>Plazo estimado de ejecución:</strong> 4 a 5 semanas desde la confirmación y obtención de licencia.</li>
    </ul>
  </div>

  <div class="signs">
    <div class="sign-box">
      <strong>Por HAM Estructuras Metálicas Menorca</strong>
      Dixis Recursos y Soluciones S.L. · CIF B57825432
    </div>
    <div class="sign-box">
      <strong>Conforme el Cliente</strong>
      Kenneth Byrne
    </div>
  </div>

  <div class="footer-note">
    Dixis Recursos y Soluciones S.L. · CIF B57825432 · HAM Estructuras Metálicas Menorca · Av. Circunval·lació, 11, Pol. Sant Lluís, 07710 Menorca
  </div>
</body>
</html>
"""

html_path = os.path.join(BASE_DIR, "presupuesto-ayuntamiento-resumido.html")
pdf_path = os.path.join(BASE_DIR, "presupuesto-ayuntamiento-resumido.pdf")

with open(html_path, "w", encoding="utf-8") as f:
    f.write(html_content)

if os.path.exists(CHROME_PATH):
    subprocess.run(
        [
            CHROME_PATH,
            "--headless",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={pdf_path}",
            html_path,
        ],
        check=False,
    )

print(f"Generados: {html_path} ({os.path.getsize(html_path)} bytes) y {pdf_path} ({os.path.getsize(pdf_path)} bytes)")
