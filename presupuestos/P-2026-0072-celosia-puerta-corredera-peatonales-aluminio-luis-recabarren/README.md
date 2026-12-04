# P-2026-0072 — Celosía de Lamas Diagonales (70 ml), Puerta Corredera Motorizada (3,80×2,20 m) y Puertas Peatonales Doble y Simple · Luis Recabarren

Presupuesto técnico y comercial llave en mano (fabricación, suministro, automatización, pestillos eléctricos y montaje en obra) elaborado bajo marca comercial **ALUFAC** (`Dixis Recursos y Soluciones S.L.`, CIF `B57825432`) para el cliente **Luis Recabarren** en Menorca.

## Resumen Económico (Base Imponible + IVA 21%)

| Nº | Código | Partida | Medición | Coste Directo | P. Unit. Venta | Importe Venta | Margen s/Venta |
|---:|---|---|---:|---:|---:|---:|---:|
| 01 | `CEL-ALU-70ML` | Celosía lamas diagonales anodizado negro mate h=1,00 m con postes 40×40 embutidos c/1,20 ml | 70,00 ml | 12.754,53 € | 270,00 € | 18.900,00 € | 32,52% |
| 02 | `COR-ALU-380M` | Puerta corredera motorizada 3,80×2,20 m (marco + lamas verticales machihembradas, motor 24V + 2 mandos + rodadura inox 316) | 1 ud | 4.060,00 € | 6.100,00 € | 6.100,00 € | 33,44% |
| 03 | `PEA-DOB-180E` | Puerta paso peatonal doble 1,80×2,20 m (2 hojas ~0,90 m, lamas verticales machihembradas + pestillo eléctrico 12V) | 1 ud | 2.315,00 € | 3.480,00 € | 3.480,00 € | 33,48% |
| 04 | `PEA-SIM-100E` | Puerta paso peatonal simple 1,00×2,20 m (1 hoja, lamas verticales machihembradas + pestillo eléctrico 12V) | 1 ud | 1.387,74 € | 2.090,00 € | 2.090,00 € | 33,60% |
| | | **BASE IMPONIBLE TOTAL** | | **20.517,27 €** | | **30.570,00 €** | **32,88%** |
| | | **I.V.A. (21%)** | | | | **6.419,70 €** | |
| | | **TOTAL PRESUPUESTO (IVA INCLUIDO)** | | | | **36.989,70 €** | |

## Auditoría Oferta Proveedor (Maderesa `2.026/OFM/4.548` · 03/12/2026)

La oferta recibida de **Madereros Reunidos, S.A.** (`11.530,23 €` netos) se ha utilizado como base de aluminio, pero el escandallo corrige **4 desviaciones críticas detectadas** (`+1.072,00 €` de aluminio ajustado + herrajes/automatismos excluidos por Maderesa):

1. **Falta 1 hoja peatonal (Partidas 3 y 4):** Maderesa cotizó solo `2 uds × 1,00×2,20 m` (`1.325,48 €` y 6 bisagras), pero el cliente solicita 1 puerta **doble** de `1,80×2,20 m` (2 hojas) + 1 puerta **simple** de `1,00×2,20 m` (1 hoja) = **3 hojas peatonales** (9 bisagras y 16 escuadras totales con la corredera).
2. **Ancho de corredera (Partida 2):** Maderesa cotizó `3,50 × 2,20 m` (`1.490,26 €`) en vez de `3,80 × 2,20 m` (`+30 cm`).
3. **Postes de celosía cada 1,20 ml embutidos (Partida 1):** Para 70 ml cada 1,20 m hacen falta `~60 postes × 1,25 m ≈ 75 ml` (12 barras de 6,50 m), mientras que Maderesa presupuestó 8 barras (`52 ml` y `44 tapones`, paso ~1,60 m).
4. **Sistema de lama en cancelas (validación con Alfonso):** Maderesa cotizó lama de celosía/ventilación `2747` sobrepuesta sobre las puertas (advirtiendo que es un invento y que no sabe acoplar manetas/cerraduras), mientras que la foto modelo y descripción del cliente corresponden a **lamas verticales machihembradas ciegas** (ej. `COR-2290` apilable de Cortizo Portales).

## Archivos de la Carpeta

- `datos.json`: Fuente única de datos, mediciones, costes y alertas.
- `generar_documentos.py`: Script generador de Excel, HTML y PDFs.
- `presupuesto-cliente.html` / `presupuesto-cliente.pdf`: Oferta comercial A4 (1 página) con foto de referencia y esquema.
- `presupuesto-interno-tecnico.html` / `presupuesto-interno-tecnico.pdf`: Escandallo completo, rentabilidad y auditoría Maderesa (uso interno).
- `Presupuesto_P2026_0072_Celosia_Cancelas_Aluminio_Luis_Recabarren.xlsx`: Libro Excel con 3 hojas y fórmulas activas.
- `respuesta-email-cliente.md`: Borrador de correo para Luis Recabarren + borrador de respuesta a Maderesa solicitando la revisión de oferta.
- `foto-modelo-puertas-referencia.jpg`: Fotografía modelo aportada por el cliente.
- `fuentes/`: PDFs originales de la oferta Maderesa (`2.026/OFM/4.548` y `2157/1`).
