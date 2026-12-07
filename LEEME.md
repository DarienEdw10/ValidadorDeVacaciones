# Validador de vacaciones (versión portable)

Aplicación de solo HTML, CSS y JavaScript. No requiere instalación, servidor ni internet.

## Uso

1. Copie la carpeta completa (no solo `index.html`).
2. Abra `index.html` con doble clic. Funciona en Edge, Chrome o Firefox.
3. Capture las fechas, adjunte los 3 archivos y presione **Enviar Solicitud**.

Los archivos se procesan en el navegador y no salen del equipo.

## Contenido

| Ruta | Descripción |
|---|---|
| `index.html` | Página única: formulario y resultados |
| `js/fechas.js` | Manejo de fechas sin desfases por zona horaria |
| `js/lector-excel.js` | Lectura de los 3 archivos (solicitudes, saldos, ausentismos) |
| `js/validador.js` | Reglas de validación y calendarios por supervisor |
| `js/exportar-excel.js` | Descarga del Excel de resultados |
| `js/exportar-reporte-pdf.js` | Exportación del reporte a PDF |
| `js/app.js` | Interfaz |
| `Plantillas/` | Archivos de muestra |
| `lib/` | Librerías locales: Bootstrap 5.3.3, Bootstrap Icons 1.11.3, SweetAlert2 11.22.5, SheetJS 0.20.3, jsPDF 2.5.1, jsPDF-AutoTable 5.0.8, html2canvas 1.4.1 |

## Diferencias con la versión web (ASP.NET MVC)

- **Solicitudes sin saldo:** si el empleado no aparece en el archivo de saldos, la solicitud se muestra como
  "No tiene saldo en archivo". Antes se omitía del reporte.
- **Ausentismos:**
  - Las columnas se ubican por el texto del encabezado (Empleado, Nombre, Fecha Falta, Concepto Desc, ...).
    La versión web leía los datos desde la columna A aunque el reporte oficial empieza en la C, por lo que
    nunca detectaba faltas injustificadas.
  - Si falta la hoja "Reporte de Ausentismos" o su fila de encabezados, se muestra un error. Antes se
    continuaba como si nadie tuviera ausentismos.
- Se aceptan archivos `.xls` además de `.xlsx`.
