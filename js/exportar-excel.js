// ─────────────────────────────────────────────────────────────────────────────
// Genera el Excel de resultados en el navegador (equivalente a
// VacacionesController.DescargarExcel). Mismas columnas y nombres que el MVC.
// ─────────────────────────────────────────────────────────────────────────────
(function (RRHH) {
    'use strict';

    const F = RRHH.Fechas;

    const COLUMNAS = [
        'IdFormulario', 'HoraDeSolicitud', 'NumeroDeEmpleado', 'NombreCompleto',
        'VacacionesAprobadas', 'Resultado', 'Supervisor', 'SaldoGanado',
        'FechaInicioVacaciones', 'FechaFinVacaciones', 'TotalDiasSolicitados'
    ];

    // Las fechas anteriores a 1900 (p. ej. 01/01/0001 cuando no se pudo leer)
    // no son válidas en Excel; se escriben como texto.
    function celdaFecha(serial, formato, textoAlterno) {
        return serial >= 1 ? { t: 'n', v: serial, z: formato } : { t: 's', v: textoAlterno };
    }

    function exportar(resultados, nombreArchivo) {
        const filas = [COLUMNAS.map(c => ({ t: 's', v: c }))];

        for (const r of resultados) {
            filas.push([
                { t: 'n', v: r.IdFormulario },
                celdaFecha(F.serialExcelDesdeMarca(r.HoraDeSolicitud), 'dd/mm/yyyy hh:mm', F.formatearMarca(r.HoraDeSolicitud)),
                { t: 'n', v: r.NumeroDeEmpleado },
                { t: 's', v: r.NombreCompleto },
                { t: 'b', v: r.VacacionesAprobadas },
                { t: 's', v: r.Resultado },
                { t: 's', v: r.Supervisor },
                { t: 'n', v: r.SaldoGanado },
                celdaFecha(F.serialExcelDesdeDia(r.FechaInicioVacaciones), 'dd/mm/yyyy', F.formatearDia(r.FechaInicioVacaciones)),
                celdaFecha(F.serialExcelDesdeDia(r.FechaFinVacaciones), 'dd/mm/yyyy', F.formatearDia(r.FechaFinVacaciones)),
                { t: 'n', v: r.TotalDiasSolicitados }
            ]);
        }

        const ws = XLSX.utils.aoa_to_sheet(filas);
        ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: filas.length - 1, c: COLUMNAS.length - 1 } }) };
        ws['!cols'] = [10, 17, 12, 38, 10, 40, 38, 11, 12, 12, 10].map(w => ({ wch: w }));

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Resultados');
        XLSX.writeFile(wb, nombreArchivo);
    }

    RRHH.ExportarExcel = { exportar };
})(globalThis.RRHH = globalThis.RRHH || {});
