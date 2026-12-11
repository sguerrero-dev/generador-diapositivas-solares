# Generador de diapositivas solares (Salva Energy)

Página web que lee el Excel de análisis económico de un sistema solar fotovoltaico y arma la presentación de análisis conceptual (14 diapositivas).

- Paso 1: subir el Excel (.xlsx) con la estructura de siempre.
- Paso 2: escribir cliente y ubicación de la portada y cargar la foto del área.
- Paso 3: revisar los valores leídos (cada campo indica su celda de origen).
- Paso 4: retocar textos y tablas sobre las diapositivas y descargar en PDF o en PowerPoint editable.

Todo corre en el navegador; el Excel no se envía a ningún servidor.

## Archivos

| Archivo | Qué hace |
|---|---|
| `index.html` | La página y su lógica |
| `core.js` | Lectura del Excel (`extract`) y armado de las diapositivas (`build`) |
| `deckhtml.js` | Dibuja las mismas diapositivas en HTML editable para la vista previa y el PDF |
| `assets.js` | Logos y fotos fijas, en base64 (se sube aparte por su tamaño) |
| Librerías (desde cdnjs y jsDelivr) | SheetJS 0.18.5, PptxGenJS 3.12.0, jsPDF 2.5.1, html2canvas 1.4.1 |

## Celdas que se leen

| Diapositiva | Hoja | Celdas |
|---|---|---|
| Energía tradicional | Datos2 | filas «Consumo actual» y «Costo energía …» (unidad miles o millones según la etiqueta) y la fila de meses encima |
| 4 · Requerimientos | Área / Cálculos | Área B3 (texto), Cálculos C47 |
| 5 · Tamaño del sistema | Cálculos / Liquidación / Capex completo | D2, H3, D8; D2, D3, D6:E29, F32, F37, F38; B9:F16 |
| 6 · Factura | Resumen | E12:Q17 (fila 14 desde F) |
| 7 · Valor de la planta | SIGO | tabla de precios (columnas «PV antes de IVA» / «PV IVA incluido») y «Flujo de caja», ubicadas por sus títulos |
| 8 · Indicadores | Capital propio / A O&M / Prestamo 5 años | G49:Z52, B61, B64:D67; fila 3; L7, D5, D6 |
| Disponibilidad en la red | — | capacidad del TR (kVA) y captura: se ingresan a mano |
| Indicadores con financiamiento | Análisis cliente financiamiento / Prestamo 5 años / A O&M | tabla «5 años / 20 años», fila «Flujo acumulado» (millones), «Pago mensual», O&M × 1,19 |
| O&M y Garantías | — | texto fijo editable |
| Beneficios tributarios | SIGO | el bloque de 3 valores que calcula el Excel (IVA; antes de IVA ÷ 2; antes de IVA ÷ 5), esté donde esté; si no existe: PV IVA incluido − PV antes de IVA, ÷ 2 y ÷ 5 |

## Cotización

Sección «Cotización» (paso 5): arma la cotización de 3 páginas con el texto fijo de Salva Energy. Lo variable sale del Excel (kWp y producción de Cálculos/Liquidación, paneles e inversores de Capex completo, tabla de oferta, IVA, total y forma de pago de SIGO) o de los campos del formulario (número, cliente, NIT, fecha, saludo, ubicación, operador de red, asesor). El documento se puede editar antes de descargarlo en PDF. Archivo: `cotizacion.js`.

## Uso fuera de claude.ai

Dentro de claude.ai la descarga usa la capacidad `downloads` de los artefactos. Fuera de claude.ai (por ejemplo en GitHub Pages) la página descarga los archivos de forma normal, así que basta con publicar esta carpeta tal cual.
