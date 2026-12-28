# Generador de diapositivas solares (Salva Energy)

Página web que lee el Excel de análisis económico de un sistema solar fotovoltaico y arma la presentación de análisis conceptual (14 diapositivas).

- Paso 1: subir el Excel (.xlsx) con la estructura de siempre, o una propuesta ya hecha en PowerPoint (.pptx) o PDF.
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
| `propuesta.js` | Lee una propuesta ya hecha (.pptx o .pdf) y arma los mismos datos que `extract` |
| `assets.js` | Logos y fotos fijas, en base64 (se sube aparte por su tamaño) |
| Librerías (desde cdnjs y jsDelivr) | SheetJS 0.18.5, PptxGenJS 3.12.0, jsPDF 2.5.1, html2canvas 1.4.1 |

## Leer una propuesta en PowerPoint o PDF

- Todo se busca por títulos y etiquetas («Tamaño del Sistema», «PV antes IVA», «Flujo de caja»…), sin depender del número de diapositiva.
- PowerPoint: las gráficas se leen con sus datos y siguen siendo editables. PDF: las gráficas se copian como imagen, salvo en los PDF descargados de esta página, que llevan guardados los datos de las gráficas y una capa de texto invisible.
- PDF solo de imágenes (los que descargaba antes esta página): se reconoce el texto con Tesseract; tarda cerca de un minuto y conviene revisar las cifras.
- Lo que no está en la propuesta queda vacío y se avisa; también se avisa si los totales no cuadran entre sí.
- La propuesta no separa paneles de inversor ni trae administración, imprevistos y utilidad: en la cotización van en una sola línea.
- Librerías que se cargan solo al usarlas: JSZip 3.10.1, pdf.js 3.11.174, Tesseract.js 5.1.1.

## Celdas que se leen

| Diapositiva | Hoja | Celdas |
|---|---|---|
| Energía tradicional | Datos2 | filas «Consumo actual» y «Costo energía …» (unidad miles o millones según la etiqueta) y la fila de meses encima |
| 4 · Requerimientos | Área / Cálculos | Área B3 (texto), Cálculos C47 |
| 5 · Tamaño del sistema | Cálculos / Liquidación / Capex completo | D2, H3, D8; D2, D3, D6:E29, F32, F37, F38; B9:F16 |
| 6 · Factura | Resumen | E12:Q17 (todas las filas con los meses de la fila 12); líneas «Promedio Actual» y «Promedio Futuro» = promedio de las filas 13 y 14 |
| 7 · Valor de la planta | SIGO | tabla de precios (columnas «PV antes de IVA» / «PV IVA incluido») y «Flujo de caja», ubicadas por sus títulos |
| 8 · Indicadores | Capital propio / Producción / Prestamo 5 años | G49:Z52, B61, B64:D67; O&M (ver abajo); L7, D5, D6 |
| Disponibilidad en la red | — | capacidad del TR (kVA) y captura: se ingresan a mano |
| Indicadores con financiamiento | Análisis cliente financiamiento / Prestamo 5 años / Producción | tabla «5 años / 20 años», fila «Flujo acumulado» (millones), «Pago mensual», O&M × 1,19 |
| O&M y Garantías | — | texto fijo editable |

### Costos de O&M (diapositivas de indicadores)

- Hoja **Producción**, bloque **«Costos para el cliente CP»**: se suman mes a mes las filas **Mantenimiento**, **Reposición** y **Operación**.
- Se empieza en el primer mes (columna con fecha) que tiene algún valor de O&M.
- **Anual** = suma de 12 meses · **5 años** = suma de 60 meses. Sin multiplicar por 1,19.
- En el paso 3 cada valor muestra el cálculo: meses usados, suma de cada fila y total.
- Si el Excel no trae ese bloque, se usa la hoja «A O&M» (primer año completo y 5 años), también sin × 1,19.
- Las celdas con error de Excel (#¡VALOR!, #N/A…) se toman como vacías en toda la lectura.
| Beneficios tributarios | SIGO | el bloque de 3 valores que calcula el Excel (IVA; antes de IVA ÷ 2; antes de IVA ÷ 5), esté donde esté; si no existe: PV IVA incluido − PV antes de IVA, ÷ 2 y ÷ 5 |

## Cotización

Sección «Cotización» (paso 5): arma la cotización de 3 páginas con el texto fijo de Salva Energy. Lo variable sale del Excel (kWp y producción de Cálculos/Liquidación, paneles e inversores de Capex completo, tabla de oferta, IVA, total y forma de pago de SIGO) o de los campos del formulario (número, cliente, NIT, fecha, saludo, ubicación, operador de red, asesor). El documento se puede editar antes de descargarlo en PDF. Archivo: `cotizacion.js`.

El número de cotización (`SE-DDMMAAAA###`) sale solo y se aparta al descargar en la lista **Contratos** de SharePoint. El código está en `generador-contratos/consecutivo.js`, que esta página carga por ruta relativa.

## Uso fuera de claude.ai

Dentro de claude.ai la descarga usa la capacidad `downloads` de los artefactos. Fuera de claude.ai (por ejemplo en GitHub Pages) la página descarga los archivos de forma normal, así que basta con publicar esta carpeta tal cual.
