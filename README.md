# Gestión de Acta Técnica DICOL

Aplicación web para diligenciar el Acta Técnica de Despiece y generar un documento imprimible en PDF, conservando la estructura y el estilo visual de la plantilla suministrada.

## Funciones incluidas

- Formulario HTML para datos generales, declaración de importación, motivo del despiece, responsable técnico y estado del equipo.
- Formulario de firmas, aprobaciones y envío a Revisoría Fiscal.
- Importación local de Excel para completar la relación de piezas.
- Cálculo automático de total de ítems, total de unidades, valor estimado en COP y valor en USD cuando la columna está disponible.
- Páginas de relación de piezas con encabezado repetido y numeración consecutiva.
- Impresión del acta o guardado como PDF desde el navegador.

## Columnas reconocidas del Excel de costeo

El importador busca la fila de encabezados y reconoce estas columnas del archivo de ejemplo:

| Encabezado Excel | Campo del acta |
| --- | --- |
| PIEZAS | Código interno |
| DESCRIPCION | Descripción de la pieza |
| SERIAL | Serial / Part No. |
| CANTIDAD | Cantidad |
| COSTO UND COP | Valor unitario (COP) |
| COSTO REAL COP | Valor total de línea en COP |
| COSTO REAL USD | Valor total de línea en USD |

El importador también toma el primer valor de la celda A1 como serial del equipo cuando existe y el campo de serial del formulario está vacío.

Las filas de totales y notas del costeo se descartan porque no contienen simultáneamente código, descripción y cantidad válida.

## Cómo usar

1. Abre el archivo index.html en un navegador moderno o publica el repositorio con GitHub Pages.
2. Diligencia las secciones 1 y 2 del formulario.
3. En «Relación de piezas», selecciona el Excel de costeo.
4. Verifica los registros y los totales calculados.
5. Selecciona «Generar acta / Guardar PDF».
6. En el diálogo de impresión del navegador, selecciona «Guardar como PDF», papel A4 y escala 100%.

## Privacidad y operación

El archivo Excel se lee en el navegador mediante SheetJS. Esta aplicación no incluye un servidor ni sube el Excel o los datos del acta a GitHub. El repositorio contiene el código fuente, no los documentos diligenciados.

## Estructura

- index.html: formularios y controles.
- styles.css: interfaz y formato de impresión A4.
- app.js: lectura del Excel, cálculo de totales y armado del documento.
- assets/dicol-header.svg y assets/dicol-footer.svg: recursos vectoriales de encabezado y pie.

## Nota de identidad visual

Los encabezados y pies vectoriales de esta primera versión reproducen la composición y los colores visibles en el PDF escaneado de referencia. Para garantizar identidad exacta con los artes oficiales, se deben sustituir por los archivos maestros de marca de DICOL (preferiblemente SVG, PDF vectorial o PNG transparente de alta resolución) cuando estén disponibles.
