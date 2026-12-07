// Exporta el reporte completo (calendarios por supervisor + tabla general
// de resultados) a un único PDF.
//
// - Los calendarios se capturan con html2canvas tal cual se ven en pantalla
//   (colores, días encimados, etc.), una página por supervisor.
// - La tabla se agrega como tabla real de PDF (no como imagen) usando
//   jspdf-autotable, leyendo directamente el <table id="tablaResultados">
//   del DOM, para que se pagine bien si hay muchas filas.
async function exportarReportePDF() {
    const boton = document.getElementById('btnExportarPdf');
    const textoOriginal = boton.innerHTML;

    const bloquesSupervisor = document.querySelectorAll('#acordeonSupervisores .accordion-item');
    const tabla = document.getElementById('tablaResultados');

    if (!bloquesSupervisor.length && !tabla) return;

    boton.disabled = true;
    boton.innerHTML = 'Generando PDF...';

    // Los calendarios de supervisores colapsados no están visibles en el DOM
    // (Bootstrap les quita "show"), así que los abrimos todos temporalmente
    // para poder capturarlos y luego restauramos el estado original.
    const colapsos = document.querySelectorAll('#acordeonSupervisores .accordion-collapse');
    const estadoOriginal = new Map();
    colapsos.forEach(function (c) {
        estadoOriginal.set(c, c.classList.contains('show'));
        c.classList.add('show');
    });

    // Pequeña espera para que el navegador termine de pintar antes de capturar
    await new Promise(function (resolve) { setTimeout(resolve, 200); });

    try {
        const jsPDFCtor = window.jspdf.jsPDF;
        const pdf = new jsPDFCtor({ orientation: 'landscape', unit: 'pt', format: 'a4' });
        const margen = 24;
        let paginaUsada = false;

        // ─────────────────────────────────────────────
        // Página(s) de calendarios: una por supervisor
        // ─────────────────────────────────────────────
        for (let i = 0; i < bloquesSupervisor.length; i++) {
            const canvas = await html2canvas(bloquesSupervisor[i], {
                scale: 2,
                backgroundColor: '#ffffff',
                useCORS: true
            });
            const imgData = canvas.toDataURL('image/png');

            const pageWidth = pdf.internal.pageSize.getWidth();
            const pageHeight = pdf.internal.pageSize.getHeight();
            const anchoDisponible = pageWidth - margen * 2;
            const altoDisponible = pageHeight - margen * 2;

            const ratio = Math.min(anchoDisponible / canvas.width, altoDisponible / canvas.height);
            const anchoFinal = canvas.width * ratio;
            const altoFinal = canvas.height * ratio;

            if (paginaUsada) pdf.addPage();
            paginaUsada = true;

            const x = margen + (anchoDisponible - anchoFinal) / 2;
            pdf.addImage(imgData, 'PNG', x, margen, anchoFinal, altoFinal);
        }

        // ─────────────────────────────────────────────
        // Página(s) con la tabla general de resultados
        // ─────────────────────────────────────────────
        if (tabla) {
            if (paginaUsada) pdf.addPage();
            paginaUsada = true;

            pdf.setFontSize(14);
            pdf.text('Tabla general de resultados', margen, margen);

            pdf.autoTable({
                html: '#tablaResultados',
                startY: margen + 16,
                margin: { left: margen, right: margen },
                styles: { fontSize: 8, cellPadding: 4, overflow: 'linebreak' },
                headStyles: { fillColor: [33, 37, 41] },
                didParseCell: function (data) {
                    // Colorea la fila según la columna "Aprobada" (Sí/No),
                    // para que se parezca a los colores de la vista en pantalla.
                    if (data.section === 'body' && Array.isArray(data.row.raw)) {
                        const valor = data.row.raw[data.row.raw.length - 1];
                        if (typeof valor === 'string') {
                            const texto = valor.trim();
                            if (texto === 'No') {
                                data.cell.styles.fillColor = [253, 236, 234];
                            } else if (texto === 'Sí') {
                                data.cell.styles.fillColor = [230, 244, 234];
                            }
                        }
                    }
                }
            });
        }

        const fecha = new Date().toISOString().slice(0, 10);
        pdf.save('Reporte_vacaciones_' + fecha + '.pdf');
    } catch (err) {
        console.error('Error generando el PDF del reporte:', err);
        alert('Ocurrió un error al generar el PDF. Revisa la consola para más detalle.');
    } finally {
        colapsos.forEach(function (c) {
            if (!estadoOriginal.get(c)) c.classList.remove('show');
        });
        boton.disabled = false;
        boton.innerHTML = textoOriginal;
    }
}
