// ─────────────────────────────────────────────────────────────────────────────
// Interfaz: formulario → validación → vista de resultados.
// Todo se procesa en el navegador; ningún archivo sale del equipo.
// ─────────────────────────────────────────────────────────────────────────────
(function (RRHH) {
    'use strict';

    const F = RRHH.Fechas;
    const L = RRHH.LectorExcel;
    const DIAS_SEMANA = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'];
    const EXTENSIONES_VALIDAS = ['.xlsx', '.xls'];

    const $ = id => document.getElementById(id);

    let resultadosActuales = [];
    let nombreArchivoExcel = '';

    // ── Utilidades ──────────────────────────────────────────────────────────

    function escapar(s) {
        return String(s ?? '').replace(/[&<>"']/g, c => ({
            '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
        })[c]);
    }

    function mostrarError(mensaje) {
        Swal.fire({
            icon: 'error',
            title: 'Error en la validación',
            text: mensaje,
            confirmButtonColor: '#dc3545'
        });
    }

    function extensionValida(archivo) {
        const nombre = archivo.name.toLowerCase();
        return EXTENSIONES_VALIDAS.some(ext => nombre.endsWith(ext));
    }

    /** Lee el archivo con SheetJS. Regresa null si está vacío o corrupto. */
    async function leerLibro(archivo) {
        try {
            const datos = new Uint8Array(await archivo.arrayBuffer());
            const libro = XLSX.read(datos, { type: 'array', cellDates: false });
            const hoja = L.primeraHoja(libro);
            return hoja && !L.hojaVacia(hoja) ? libro : null;
        } catch (e) {
            console.error('No se pudo leer ' + archivo.name, e);
            return null;
        }
    }

    function marcaArchivo() {
        const d = new Date();
        const dos = n => String(n).padStart(2, '0');
        return d.getFullYear() + dos(d.getMonth() + 1) + dos(d.getDate()) + '_'
            + dos(d.getHours()) + dos(d.getMinutes()) + dos(d.getSeconds());
    }

    // ── Envío del formulario ────────────────────────────────────────────────

    async function alEnviar(evento) {
        evento.preventDefault();

        const archivoSolicitudes = $('ArchivoSolicitudes').files[0];
        const archivoSaldos = $('ArchivoSaldos').files[0];
        const archivoAusentismos = $('ArchivoAusentismos').files[0];
        const diaSolicitud = F.diaDesdeInput($('FechaSolicitud').value);
        const diaInicio = F.diaDesdeInput($('FechaInicio').value);
        const diaFin = F.diaDesdeInput($('FechaFin').value);

        // [1] Archivos adjuntos
        if (!archivoSolicitudes || !archivoSaldos || !archivoAusentismos) {
            return mostrarError('Es obligatorio adjuntar los 3 archivos requeridos.');
        }

        // [2] Extensiones
        if (![archivoSolicitudes, archivoSaldos, archivoAusentismos].every(extensionValida)) {
            return mostrarError('Todos los archivos adjuntos deben ser hojas de cálculo de Excel (.xlsx o .xls).');
        }

        // [3] Fechas
        if (diaSolicitud === null || diaInicio === null || diaFin === null) {
            return mostrarError('Indique la fecha de solicitud y las fechas de inicio y fin del periodo vacacional.');
        }
        if (diaFin < diaInicio) {
            return mostrarError('La fecha fin debe ser mayor o igual a la fecha de inicio del periodo vacacional.');
        }

        const boton = $('btnEnviar');
        const textoBoton = boton.innerHTML;
        boton.disabled = true;
        boton.innerHTML = '<span class="spinner-border spinner-border-sm me-2"></span>Procesando...';

        try {
            // [4] Contenido de los archivos
            const [libroSolicitudes, libroSaldos, libroAusentismos] = await Promise.all([
                leerLibro(archivoSolicitudes), leerLibro(archivoSaldos), leerLibro(archivoAusentismos)
            ]);
            if (!libroSolicitudes || !libroSaldos || !libroAusentismos) {
                return mostrarError('Uno o más archivos Excel están vacíos o corruptos.');
            }

            // [5] Validación
            resultadosActuales = RRHH.Validador.validar({
                libroSolicitudes, libroSaldos, libroAusentismos,
                diaSolicitud, diaInicioPeriodo: diaInicio, diaFinPeriodo: diaFin
            });
            nombreArchivoExcel = 'Validación de solicitudes - ' + marcaArchivo() + '.xlsx';

            mostrarResultados(resultadosActuales);
        } catch (e) {
            console.error(e);
            mostrarError(e.message || String(e));
        } finally {
            boton.disabled = false;
            boton.innerHTML = textoBoton;
        }
    }

    // ── Carga de tabla modificada ───────────────────────────────────────────

    /** Recibe el Excel de resultados editado por el usuario y regenera tabla y calendarios. */
    async function alCargarTablaModificada(evento) {
        const input = evento.target;
        const archivo = input.files && input.files[0];
        if (!archivo) return;

        if (!extensionValida(archivo)) {
            input.value = '';
            return mostrarError('La tabla modificada debe ser un archivo de Excel (.xlsx o .xls).');
        }

        try {
            const libro = await leerLibro(archivo);
            if (!libro) {
                return mostrarError('El archivo de tabla modificada está vacío o corrupto.');
            }

            resultadosActuales = L.leerResultadosModificados(libro);
            nombreArchivoExcel = 'Validación de solicitudes (modificada) - ' + marcaArchivo() + '.xlsx';

            mostrarResultados(resultadosActuales);

            Swal.fire({
                icon: 'success',
                title: 'Calendario actualizado',
                text: `Se cargaron ${resultadosActuales.length} registro(s) desde la tabla modificada.`,
                confirmButtonColor: '#198754'
            });
        } catch (e) {
            console.error(e);
            mostrarError(e.message || String(e));
        } finally {
            // Permite volver a seleccionar el mismo archivo si el usuario lo vuelve a editar
            input.value = '';
        }
    }

    // ── Vista de resultados ─────────────────────────────────────────────────

    function mostrarResultados(resultados) {
        const aprobadas = resultados.filter(r => r.VacacionesAprobadas).length;
        $('lblTotal').textContent = resultados.length;
        $('lblAprobadas').textContent = aprobadas;
        $('lblNoAprobadas').textContent = resultados.length - aprobadas;
        $('contenedorAcciones').classList.toggle('d-none', resultados.length === 0);

        $('contenedorCalendarios').innerHTML = htmlCalendarios(RRHH.Validador.construirCalendarios(resultados));
        $('cuerpoResultados').innerHTML = resultados.map(htmlFila).join('');

        $('vistaFormulario').classList.add('d-none');
        $('vistaResultados').classList.remove('d-none');
        document.title = 'Resultados de validación de vacaciones - SVacaciones';
        window.scrollTo(0, 0);
    }

    function mostrarFormulario() {
        $('vistaResultados').classList.add('d-none');
        $('vistaFormulario').classList.remove('d-none');
        document.title = 'Solicitud de Vacaciones - SVacaciones';
        window.scrollTo(0, 0);
    }

    function htmlCalendarios(calendarios) {
        if (!calendarios.length) {
            return '<p class="text-muted">No hay solicitudes aprobadas para mostrar en calendario.</p>';
        }

        const items = calendarios.map((cal, i) => {
            const abierto = i === 0;
            const encimados = cal.totalDiasEncimados > 0
                ? `<span class="badge bg-danger ms-2">${cal.totalDiasEncimados} día(s) encimado(s)</span>` : '';

            const meses = cal.meses.map(mes => {
                const encabezados = DIAS_SEMANA.map(d => `<div class="calendario-encabezado">${d}</div>`).join('');
                const dias = mes.dias.map(dia => {
                    if (!dia) return '<div class="calendario-dia vacio"></div>';
                    const clase = dia.empleados.length > 1 ? 'encimado' : (dia.empleados.length ? 'con-solicitudes' : '');
                    const titulo = escapar(dia.empleados.map(e => e.nombreCompleto).join(', '));
                    const etiquetas = dia.empleados
                        .map(e => `<span class="empleado-tag">${escapar(e.nombreCompleto)}</span>`).join('');
                    return `<div class="calendario-dia ${clase}" title="${titulo}">`
                        + `<div class="numero-dia">${dia.numero}</div>${etiquetas}</div>`;
                }).join('');

                return `<div class="col-md-6 mb-4">
                            <h5 class="text-capitalize">${escapar(mes.nombreMes)}</h5>
                            <div class="calendario-mes">${encabezados}${dias}</div>
                        </div>`;
            }).join('');

            return `<div class="accordion-item">
                <h2 class="accordion-header">
                    <button class="accordion-button ${abierto ? '' : 'collapsed'}" type="button"
                            data-bs-toggle="collapse" data-bs-target="#colapso-${i}"
                            aria-expanded="${abierto}" aria-controls="colapso-${i}">
                        ${escapar(cal.supervisor)}${encimados}
                    </button>
                </h2>
                <div id="colapso-${i}" class="accordion-collapse collapse ${abierto ? 'show' : ''}"
                     data-bs-parent="#acordeonSupervisores">
                    <div class="accordion-body"><div class="row">${meses}</div></div>
                </div>
            </div>`;
        }).join('');

        return `<div class="accordion mb-5" id="acordeonSupervisores">${items}</div>`;
    }

    function htmlFila(r) {
        const aprobada = r.VacacionesAprobadas
            ? '<span class="badge bg-success">Sí</span>'
            : '<span class="badge bg-danger">No</span>';
        return `<tr class="${r.VacacionesAprobadas ? 'table-success' : 'table-warning'}">
            <td>${r.IdFormulario}</td>
            <td>${r.NumeroDeEmpleado}</td>
            <td>${escapar(r.NombreCompleto)}</td>
            <td>${escapar(r.Supervisor)}</td>
            <td>${F.formatearMarca(r.HoraDeSolicitud)}</td>
            <td>${F.formatearDia(r.FechaInicioVacaciones)}</td>
            <td>${F.formatearDia(r.FechaFinVacaciones)}</td>
            <td>${r.TotalDiasSolicitados}</td>
            <td>${r.SaldoGanado}</td>
            <td>${escapar(r.Resultado)}</td>
            <td>${aprobada}</td>
        </tr>`;
    }

    // ── Inicio ──────────────────────────────────────────────────────────────

    document.addEventListener('DOMContentLoaded', function () {
        const hoy = F.hoy();
        $('FechaSolicitud').value = F.inputDesdeDia(hoy);
        $('FechaInicio').value = F.inputDesdeDia(hoy + 1);
        $('FechaFin').value = F.inputDesdeDia(hoy + 1);

        $('frmSolicitud').addEventListener('submit', alEnviar);
        $('btnVolver').addEventListener('click', mostrarFormulario);
        $('lnkInicio').addEventListener('click', function (e) { e.preventDefault(); mostrarFormulario(); });
        $('btnDescargarExcel').addEventListener('click', function () {
            if (!resultadosActuales.length) return mostrarError('No hay resultados para exportar.');
            RRHH.ExportarExcel.exportar(resultadosActuales, nombreArchivoExcel);
        });

        // Enlazar botón de exportación a PDF si está presente en la vista
        const btnPdf = $('btnExportarPdf');
        if (btnPdf && typeof exportarReportePDF === 'function') {
            btnPdf.addEventListener('click', exportarReportePDF);
        }

        // Inputs para cargar tabla modificada (en vista inicial y en vista resultados)
        ['ArchivoTablaModificadaInicio', 'ArchivoTablaModificadaResultados'].forEach(id => {
            const el = $(id);
            if (el) el.addEventListener('change', alCargarTablaModificada);
        });
    });
})(globalThis.RRHH = globalThis.RRHH || {});