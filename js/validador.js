// ─────────────────────────────────────────────────────────────────────────────
// Reglas de validación de solicitudes (equivalente a VacacionesController.Solicitar)
// y armado de calendarios por supervisor (equivalente a CalendarioVacacionesBuilder).
// ─────────────────────────────────────────────────────────────────────────────
(function (RRHH) {
    'use strict';

    const F = RRHH.Fechas;
    const L = RRHH.LectorExcel;

    /** Evita errores de punto flotante al sumar/restar días (C# usa decimal). */
    function redondear(x) {
        return Math.round(x * 1e6) / 1e6;
    }

    /**
     * Determina la fecha fin real para la tabla y el calendario:
     *  - Si el rango de fechas capturado es mayor o igual a los días solicitados,
     *    se ignora la fecha fin del Excel y se toman únicamente los días solicitados
     *    a partir de la fecha de inicio.
     *  - En caso contrario (cuando el rango de fechas es pequeño y los días
     *    solicitados son más), se respeta el rango de fechas original.
     */
    function calcularFechaFin(inicio, fin, diasSolicitados) {
        if (diasSolicitados <= 0) return fin;
        const diasRango = fin - inicio + 1;
        if (diasSolicitados <= diasRango) {
            return inicio + diasSolicitados - 1;
        }
        return fin;
    }

    /**
     * @param {object} p
     * @param {object} p.libroSolicitudes  Libro SheetJS
     * @param {object} p.libroSaldos       Libro SheetJS
     * @param {object} p.libroAusentismos  Libro SheetJS
     * @param {number} p.diaSolicitud      Día en que se capturaron las solicitudes
     * @param {number} p.diaInicioPeriodo  Inicio del periodo vacacional
     * @param {number} p.diaFinPeriodo     Fin del periodo vacacional
     * @returns {object[]} Lista de resultados
     */
    function validar(p) {
        const solicitudes = L.solicitudesPorEmpleado(p.libroSolicitudes, p.diaSolicitud);
        const saldos = L.saldosPorEmpleado(p.libroSaldos, -Infinity);
        const ausentismosMapa = L.ausentismosPorEmpleado(p.libroAusentismos);

        const resultados = [];

        for (const [numCtrl, solicitudesEmpleado] of solicitudes) {
            const faltasEmpleado = ausentismosMapa.get(numCtrl) || [];

            for (const solicitud of solicitudesEmpleado) {
                const fechasValidas = solicitud.InicioVacaciones > F.DIA_MIN
                    && solicitud.FinVacaciones > F.DIA_MIN
                    && solicitud.FinVacaciones >= solicitud.InicioVacaciones;

                // Calcula la fecha fin según los días solicitados o el rango si este es menor
                const finCalculado = fechasValidas
                    ? calcularFechaFin(solicitud.InicioVacaciones, solicitud.FinVacaciones, solicitud.TotalDiasSolicitados)
                    : solicitud.FinVacaciones;

                const resultado = {
                    IdFormulario: solicitud.Id,
                    HoraDeSolicitud: solicitud.TimeStampSolicitud,
                    NumeroDeEmpleado: numCtrl,
                    NombreCompleto: solicitud.Nombre.toLocaleUpperCase('es-MX'),
                    Supervisor: solicitud.Supervisor,
                    VacacionesAprobadas: false,
                    Resultado: '',
                    SaldoGanado: 0,
                    FechaInicioVacaciones: solicitud.InicioVacaciones > F.DIA_MIN ? solicitud.InicioVacaciones : null,
                    FechaFinVacaciones: finCalculado > F.DIA_MIN ? finCalculado : null,
                    TotalDiasSolicitados: solicitud.TotalDiasSolicitados,
                    Ausentismo: null
                };

                // [1] Aceptación del periodo de vacaciones
                if (!solicitud.PeriodoVacacionesAceptado) {
                    resultado.Resultado = 'No aceptó haber leído periodo de vacaciones';
                    resultados.push(resultado);
                    continue;
                }

                // [2] Medidas disciplinarias (TieneDisciplinas === 'Sí' rechaza la solicitud)
                if (solicitud.TieneDisciplinas) {
                    resultado.Resultado = 'Tiene medidas disciplinarias';
                    resultados.push(resultado);
                    continue;
                }

                // [3] Validez de fechas y días solicitados (se respetan los días del Excel)
                if (!fechasValidas) {
                    resultado.Resultado = 'Fechas de vacaciones inválidas';
                    resultados.push(resultado);
                    continue;
                }
                if (solicitud.TotalDiasSolicitados <= 0) {
                    resultado.Resultado = 'Total de días solicitados inválido';
                    resultados.push(resultado);
                    continue;
                }

                // [4] Ausentismo en los 6 meses previos al inicio de vacaciones (FechaFalta → InicioVacaciones)
                const faltasPrevias = faltasEmpleado.filter(a => a.FechaFalta <= solicitud.InicioVacaciones);
                const ultimaFalta = faltasPrevias.length ? faltasPrevias[faltasPrevias.length - 1] : null;
                if (ultimaFalta && F.sumarMeses(ultimaFalta.FechaFalta, 6) > solicitud.InicioVacaciones) {
                    resultado.Resultado = 'Tiene ausentismo';
                    resultado.Ausentismo = ultimaFalta;
                    resultados.push(resultado);
                    continue;
                }

                // [5] Saldos de vacaciones disponibles
                const saldosEmpleado = saldos.get(numCtrl);
                if (!saldosEmpleado || !saldosEmpleado.length) {
                    // CORRECCIÓN: en el proyecto MVC esta solicitud no se agregaba
                    // a la lista y desaparecía del reporte.
                    resultado.Resultado = 'No tiene saldo en archivo';
                    resultados.push(resultado);
                    continue;
                }

                // Descontar cualquier saldo negativo (días adelantados/deuda previa) antes de sumar disponibles
                let deudaDias = 0;
                for (const s of saldosEmpleado) {
                    if (s.SaldoRestante < 0) {
                        deudaDias = redondear(deudaDias + Math.abs(s.SaldoRestante));
                        s.SaldoRestante = 0;
                    }
                }

                const saldosValidos = [];
                const ordenados = [...saldosEmpleado].sort((a, b) => a.FinEjercicio - b.FinEjercicio);
                let motivoDescarte = '';

                for (const saldo of ordenados) {
                    if (saldo.SaldoRestante <= 0) continue;

                    // [5.1] Saldo vencido antes del inicio de vacaciones del colaborador
                    if (saldo.FinVencimiento > F.DIA_MIN && saldo.FinVencimiento < solicitud.InicioVacaciones) {
                        motivoDescarte = 'Saldo no vigente; ';
                        continue;
                    }

                    // [5.2] Saldo que aún no se gana al cierre del periodo
                    const limiteEjercicio = Math.max(p.diaFinPeriodo, finCalculado);
                    if (saldo.FinEjercicio > limiteEjercicio && saldo.DiasGanados <= 0) {
                        motivoDescarte = 'Sin saldo ganado; ';
                        continue;
                    }

                    if (deudaDias > 0) {
                        const descuento = Math.min(saldo.SaldoRestante, deudaDias);
                        saldo.SaldoRestante = redondear(saldo.SaldoRestante - descuento);
                        deudaDias = redondear(deudaDias - descuento);
                        if (saldo.SaldoRestante <= 0) continue;
                    }

                    resultado.SaldoGanado = redondear(resultado.SaldoGanado + saldo.SaldoRestante);
                    saldosValidos.push(saldo);
                }

                // [6] Saldo suficiente
                if (resultado.SaldoGanado <= 0 || resultado.SaldoGanado < solicitud.TotalDiasSolicitados) {
                    resultado.Resultado = motivoDescarte + 'Saldo insuficiente';
                    resultados.push(resultado);
                    continue;
                }

                // [7] Descontar días del saldo (afecta solicitudes posteriores del mismo empleado)
                let pendientes = solicitud.TotalDiasSolicitados;
                for (const saldo of saldosValidos) {
                    if (pendientes > saldo.SaldoRestante) {
                        pendientes = redondear(pendientes - saldo.SaldoRestante);
                        saldo.SaldoRestante = 0;
                        continue;
                    }
                    saldo.SaldoRestante = redondear(saldo.SaldoRestante - pendientes);
                    break;
                }

                // [8] Aprobada
                resultado.Resultado = 'Aprobada';
                resultado.VacacionesAprobadas = true;
                resultados.push(resultado);
            }
        }

        return resultados;
    }

    // ── Calendarios por supervisor ──────────────────────────────────────────

    const SIN_SUPERVISOR = '(Sin supervisor asignado)';

    function construirCalendarios(resultados) {
        const aprobados = resultados.filter(r => r.VacacionesAprobadas
            && r.FechaInicioVacaciones !== null && r.FechaFinVacaciones !== null
            && r.FechaInicioVacaciones > F.DIA_MIN && r.FechaFinVacaciones >= r.FechaInicioVacaciones);

        const grupos = new Map();
        for (const r of aprobados) {
            const clave = r.Supervisor && r.Supervisor.trim() ? r.Supervisor : SIN_SUPERVISOR;
            if (!grupos.has(clave)) grupos.set(clave, []);
            grupos.get(clave).push(r);
        }

        const claves = [...grupos.keys()].sort((a, b) => a.localeCompare(b, 'es-MX'));

        return claves.map(supervisor => {
            const solicitudes = grupos.get(supervisor);

            // Todos los (año, mes) que tocan las solicitudes de este supervisor
            const meses = new Set();
            for (const r of solicitudes) {
                const ini = F.partes(r.FechaInicioVacaciones);
                const fin = F.partes(r.FechaFinVacaciones);
                for (let k = ini.anio * 12 + ini.mes - 1; k <= fin.anio * 12 + fin.mes - 1; k++) meses.add(k);
            }

            const listaMeses = [...meses].sort((a, b) => a - b)
                .map(k => construirMes(Math.floor(k / 12), (k % 12) + 1, solicitudes));

            const totalDiasEncimados = listaMeses
                .flatMap(m => m.dias)
                .filter(d => d && d.empleados.length > 1).length;

            return { supervisor, meses: listaMeses, totalDiasEncimados };
        });
    }

    function construirMes(anio, mes, solicitudes) {
        const totalDias = F.diasEnMes(anio, mes);
        const primerDia = F.crearDia(anio, mes, 1);
        const ultimoDia = F.crearDia(anio, mes, totalDias);

        const empleadosPorDia = new Map();
        for (const r of solicitudes) {
            const desde = Math.max(r.FechaInicioVacaciones, primerDia);
            const hasta = Math.min(r.FechaFinVacaciones, ultimoDia);
            for (let d = desde; d <= hasta; d++) {
                if (!empleadosPorDia.has(d)) empleadosPorDia.set(d, []);
                empleadosPorDia.get(d).push({
                    numeroDeEmpleado: r.NumeroDeEmpleado,
                    nombreCompleto: r.NombreCompleto
                });
            }
        }

        // Cuadrícula de semanas completas (lunes a domingo); null = celda de relleno
        const dias = [];
        for (let i = 0; i < F.diaSemanaLunesPrimero(primerDia); i++) dias.push(null);
        for (let n = 1; n <= totalDias; n++) {
            const fecha = primerDia + n - 1;
            dias.push({ fecha, numero: n, empleados: empleadosPorDia.get(fecha) || [] });
        }
        while (dias.length % 7 !== 0) dias.push(null);

        return { anio, mes, nombreMes: F.nombreMes(anio, mes), dias };
    }

    RRHH.Validador = { validar, construirCalendarios };
})(globalThis.RRHH = globalThis.RRHH || {});