// ─────────────────────────────────────────────────────────────────────────────
// Lectura de los 3 archivos Excel (equivalente a GestorExcel, GestorSolicitudes,
// GestorSaldoVacaciones y GestorAusentimos del proyecto MVC) y de la tabla de
// resultados modificada por el usuario.
//
// Recibe libros con la forma que entrega SheetJS: { SheetNames, Sheets }, donde
// cada celda es { t: 's'|'n'|'b'|'e'|'d'|'z', v: valor }. Filas y columnas se
// manejan base 1, igual que en ClosedXML, para poder comparar con el código C#.
// ─────────────────────────────────────────────────────────────────────────────
(function (RRHH) {
    'use strict';

    const F = RRHH.Fechas;

    // ── Acceso a celdas ─────────────────────────────────────────────────────

    function letraColumna(col) {
        let s = '';
        for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) {
            s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
        }
        return s;
    }

    function celda(hoja, fila, col) {
        return hoja[letraColumna(col) + fila];
    }

    function esVacia(c) {
        return !c || c.t === 'z' || c.v === undefined || c.v === null || c.v === '';
    }

    /** Equivalente a ws.LastRowUsed()?.RowNumber(): última fila con contenido, o null. */
    function ultimaFilaUsada(hoja) {
        let max = 0;
        for (const clave in hoja) {
            if (clave.charAt(0) === '!') continue;
            if (esVacia(hoja[clave])) continue;
            const m = /^[A-Z]+(\d+)$/.exec(clave);
            if (m && +m[1] > max) max = +m[1];
        }
        return max || null;
    }

    function hojaVacia(hoja) {
        return ultimaFilaUsada(hoja) === null;
    }

    /** Busca una hoja por nombre sin distinguir mayúsculas (igual que ClosedXML). */
    function hojaPorNombre(libro, nombre) {
        const buscado = nombre.trim().toLowerCase();
        const real = libro.SheetNames.find(n => n.trim().toLowerCase() === buscado);
        return real ? libro.Sheets[real] : null;
    }

    function primeraHoja(libro) {
        return libro.SheetNames.length ? libro.Sheets[libro.SheetNames[0]] : null;
    }

    // ── Helpers de parseo (equivalentes a GestorExcel) ──────────────────────

    /** Texto de la celda, sin recortar (equivalente a cell.GetString()). */
    function texto(c) {
        if (esVacia(c) || c.t === 'e') return '';
        if (c.t === 'b') return c.v ? 'TRUE' : 'FALSE';
        return String(c.v);
    }

    function textoRecortado(c) {
        return texto(c).trim();
    }

    /** Elimina acentos, colapsa espacios y pasa a minúsculas para comparar texto. */
    function normalizarTexto(s) {
        return String(s ?? '')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ')
            .trim()
            .toLowerCase();
    }

    /** Número en formato invariante ("1,234.5", "(3)", "2e3"); null si no es número. */
    function numeroInvariante(s) {
        let t = String(s).trim();
        let negativo = false;
        const par = /^\((.*)\)$/.exec(t);
        if (par) { t = par[1].trim(); negativo = true; }
        t = t.replace(/,/g, '');
        if (!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(t)) return null;
        const n = Number(t);
        return negativo ? -n : n;
    }

    /** Math.Round con MidpointRounding.AwayFromZero. */
    function redondearLejosDeCero(x) {
        return Math.sign(x) * Math.round(Math.abs(x));
    }

    /** Math.Round por omisión de .NET (redondeo bancario: .5 → par). */
    function redondearBancario(x) {
        const piso = Math.floor(x);
        const dif = x - piso;
        if (dif > 0.5) return piso + 1;
        if (dif < 0.5) return piso;
        return piso % 2 === 0 ? piso : piso + 1;
    }

    /** Equivalente a GestorExcel.TryGetInt. Regresa el entero o null. */
    function intentarEntero(c) {
        if (esVacia(c)) return null;
        if (c.t === 'n') return redondearBancario(c.v);
        const s = textoRecortado(c);
        return /^[+-]?\d+$/.test(s) ? parseInt(s, 10) : null;
    }

    /** Equivalente a GestorExcel.ReadInt. Regresa 0 si no se puede leer. */
    function leerEntero(c) {
        if (esVacia(c)) return 0;
        if (c.t === 'n') return redondearLejosDeCero(c.v);
        const n = numeroInvariante(textoRecortado(c));
        return n === null ? 0 : redondearLejosDeCero(n);
    }

    /** Equivalente a GestorExcel.ReadDecimal. Regresa 0 si no se puede leer. */
    function leerDecimal(c) {
        if (esVacia(c)) return 0;
        if (c.t === 'n') return c.v;
        const n = numeroInvariante(textoRecortado(c));
        return n === null ? 0 : n;
    }

    /**
     * Equivalente a GestorExcel.ReadDate: serial de Excel, fecha nativa, texto
     * numérico o texto con formato es-MX. Regresa una marca de tiempo; si no se
     * puede leer, regresa la de 0001-01-01 (DateTime.MinValue).
     */
    function leerMarca(c) {
        const minimo = F.DIA_MIN * F.MS_POR_DIA;
        if (esVacia(c)) return minimo;

        if (c.t === 'd' && c.v instanceof Date) {
            const d = c.v;
            return F.crearMarca(d.getFullYear(), d.getMonth() + 1, d.getDate(),
                d.getHours(), d.getMinutes(), d.getSeconds());
        }

        if (c.t === 'n') {
            const m = F.marcaDesdeSerialExcel(c.v);
            return m === null ? minimo : m;
        }

        const s = textoRecortado(c);
        const n = numeroInvariante(s);
        if (n !== null) {
            const m = F.marcaDesdeSerialExcel(n);
            return m === null ? minimo : m;
        }

        const m = F.interpretarTextoFecha(s);
        return m === null ? minimo : m;
    }

    /** Igual que leerMarca, pero regresa solo el día (DateOnly.FromDateTime). */
    function leerDia(c) {
        return F.diaDeMarca(leerMarca(c));
    }

    // ── Solicitudes de vacaciones ───────────────────────────────────────────

    function leerSolicitudes(libro) {
        const ws = primeraHoja(libro);
        const lista = [];
        const ultimaFila = Math.min(ultimaFilaUsada(ws) ?? 100000, 1000000);

        for (let f = 2; f <= ultimaFila; f++) {
            const id = leerEntero(celda(ws, f, 1));
            const numCtrl = leerEntero(celda(ws, f, 6));
            const nombre = textoRecortado(celda(ws, f, 7));

            // Omitir filas completamente vacías al final de la hoja
            if (id === 0 && numCtrl === 0 && !nombre) continue;

            lista.push({
                Id: id,
                TimeStampSolicitud: leerMarca(celda(ws, f, 3)),
                NumeroDeControl: numCtrl,
                Nombre: nombre,
                Supervisor: textoRecortado(celda(ws, f, 8)),
                Saldo: leerDecimal(celda(ws, f, 9)),
                // Acepta "Sí" o "Si" sin importar mayúsculas o espacios
                TieneDisciplinas: normalizarTexto(textoRecortado(celda(ws, f, 10))) === 'si',
                PeriodoVacacionesAceptado: normalizarTexto(textoRecortado(celda(ws, f, 11))) === 'acepto',
                InicioVacaciones: leerDia(celda(ws, f, 12)),
                FinVacaciones: leerDia(celda(ws, f, 13)),
                TotalDiasSolicitados: leerEntero(celda(ws, f, 14))
            });
        }
        return lista;
    }

    /**
     * Agrupa por número de control las solicitudes cuya fecha coincide con
     * la fecha de solicitud. Regresa un Map que conserva el orden de aparición.
     */
    function solicitudesPorEmpleado(libro, diaSolicitud) {
        const filtradas = leerSolicitudes(libro)
            .filter(s => F.diaDeMarca(s.TimeStampSolicitud) === diaSolicitud)
            .sort((a, b) => a.TimeStampSolicitud - b.TimeStampSolicitud);

        const mapa = new Map();
        for (const s of filtradas) {
            if (!mapa.has(s.NumeroDeControl)) mapa.set(s.NumeroDeControl, []);
            mapa.get(s.NumeroDeControl).push(s);
        }

        if (mapa.size === 0) {
            throw new Error('No se encontraron solicitudes para la fecha ' + F.formatearDia(diaSolicitud) + '.');
        }
        return mapa;
    }

    // ── Saldo de vacaciones ─────────────────────────────────────────────────

    function leerSaldos(libro) {
        const ws = primeraHoja(libro);
        const lista = [];
        const ultimaFila = ultimaFilaUsada(ws) ?? 100;

        // [1] Fila de encabezados: "Empleado" en C y "Nombre" en D
        let filaEncabezado = -1;
        for (let r = 1; r <= Math.min(ultimaFila, 50); r++) {
            if (normalizarTexto(texto(celda(ws, r, 3))) === 'empleado'
                && normalizarTexto(texto(celda(ws, r, 4))) === 'nombre') {
                filaEncabezado = r;
                break;
            }
        }
        if (filaEncabezado === -1) {
            throw new Error('Saldo de Vacaciones: no se encontró la fila de encabezados (Empleado/Nombre).');
        }

        for (let r = filaEncabezado + 1; r <= ultimaFila; r++) {
            // [2] Saltar filas sin datos en A..R
            let todasVacias = true;
            for (let c = 1; c <= 18; c++) {
                if (!esVacia(celda(ws, r, c))) { todasVacias = false; break; }
            }
            if (todasVacias) continue;

            // [3] Excluir títulos, grupos y totales
            const b = normalizarTexto(texto(celda(ws, r, 2)));
            if (b.startsWith('empleado:')) continue;
            if (b.startsWith('total empleado')) continue;
            if (b === 'saldo de vacaciones') continue;

            // [4] Número de empleado en C
            const empleadoId = intentarEntero(celda(ws, r, 3));
            if (empleadoId === null) continue;

            // [5] Nombre en D
            const nombre = textoRecortado(celda(ws, r, 4));
            if (!nombre || normalizarTexto(nombre) === 'nombre') continue;

            // Se leen con leerEntero para no descartar filas válidas si alguna columna viene con decimal o vacía
            const ejercicio = leerEntero(celda(ws, r, 7));
            const aniversario = leerEntero(celda(ws, r, 8));
            const diasPeriodo = leerEntero(celda(ws, r, 18));
            const saldo = leerDecimal(celda(ws, r, 17));

            lista.push({
                NumeroEmpleado: empleadoId,
                Nombre: nombre,
                FechaAntiguedad: leerDia(celda(ws, r, 5)),
                ClavePrestacion: textoRecortado(celda(ws, r, 6)),
                Ejercicio: ejercicio,
                Aniversario: aniversario,
                InicioEjercicio: leerDia(celda(ws, r, 9)),
                FinEjercicio: leerDia(celda(ws, r, 10)),
                InicioVencimiento: leerDia(celda(ws, r, 11)),
                FinVencimiento: leerDia(celda(ws, r, 12)),
                DiasPrestacion: leerDecimal(celda(ws, r, 13)),
                DiasGanados: leerDecimal(celda(ws, r, 14)),
                Aplicados: leerDecimal(celda(ws, r, 15)),
                Vencidos: leerDecimal(celda(ws, r, 16)),
                SaldoDias: saldo,
                SaldoRestante: saldo,
                DiasPeriodo: diasPeriodo
            });
        }
        return lista;
    }

    /** Saldos agrupados por empleado, ordenados por fin de ejercicio, con saldo > mínimo. */
    function saldosPorEmpleado(libro, saldoMinExclusivo = -Infinity) {
        const lista = leerSaldos(libro)
            .sort((a, b) => a.FinEjercicio - b.FinEjercicio)
            .filter(s => s.SaldoDias > saldoMinExclusivo);

        const mapa = new Map();
        for (const s of lista) {
            if (!mapa.has(s.NumeroEmpleado)) mapa.set(s.NumeroEmpleado, []);
            mapa.get(s.NumeroEmpleado).push(s);
        }
        return mapa;
    }

    // ── Reporte de ausentismos ──────────────────────────────────────────────

    const NOMBRE_HOJA_AUSENTISMOS = 'Reporte de Ausentismos';

    /**
     * CORRECCIÓN respecto al proyecto MVC:
     *  - Si la hoja o la fila de encabezados no existen, se lanza un error en
     *    lugar de regresar una lista vacía (antes todos quedaban "sin ausentismo"
     *    sin ningún aviso).
     *  - Las columnas se ubican por el texto del encabezado. El código original
     *    buscaba el encabezado en C/D pero leía los datos desde la columna A,
     *    por lo que con el reporte oficial nunca encontraba faltas.
     *  - Se omiten filas de resumen o subtotales con continue en lugar de break,
     *    para evitar cortar la lectura si hay agrupaciones intermedias.
     */
    function leerAusentismos(libro) {
        const ws = hojaPorNombre(libro, NOMBRE_HOJA_AUSENTISMOS);
        if (!ws) {
            throw new Error('Reporte de Ausentismos: el archivo no contiene la hoja "'
                + NOMBRE_HOJA_AUSENTISMOS + '". Hojas encontradas: ' + libro.SheetNames.join(', ') + '.');
        }

        const ultimaFila = ultimaFilaUsada(ws) ?? 100;

        // [1] Fila de encabezados: una celda "Empleado" seguida de "Nombre"
        let filaEncabezado = -1;
        let columnas = null;
        for (let f = 1; f <= ultimaFila && filaEncabezado === -1; f++) {
            for (let c = 1; c <= 50; c++) {
                if (normalizarTexto(texto(celda(ws, f, c))) === 'empleado'
                    && normalizarTexto(texto(celda(ws, f, c + 1))) === 'nombre') {
                    filaEncabezado = f;
                    columnas = {};
                    for (let k = 1; k <= 60; k++) {
                        const t = normalizarTexto(texto(celda(ws, f, k)));
                        if (t && !(t in columnas)) columnas[t] = k;
                    }
                    break;
                }
            }
        }
        if (filaEncabezado === -1) {
            throw new Error('Reporte de Ausentismos: no se encontró la fila de encabezados (Empleado/Nombre).');
        }

        // [2] Columnas requeridas. El texto "FALTA INJUSTIFICADA" está en
        //     "Concepto Desc"; si el reporte no la trae, se usa "Concepto".
        const col = {
            empleado: columnas['empleado'],
            nombre: columnas['nombre'],
            nomina: columnas['nomina'],
            planta: columnas['planta'],
            departamento: columnas['departamento'],
            fechaFalta: columnas['fecha falta'],
            fechaAplicacion: columnas['fecha aplicacion'],
            concepto: columnas['concepto desc'] ?? columnas['concepto'],
            descuento: columnas['descuento']
        };
        const faltantes = [];
        if (!col.fechaFalta) faltantes.push('Fecha Falta');
        if (!col.concepto) faltantes.push('Concepto Desc');
        if (faltantes.length) {
            throw new Error('Reporte de Ausentismos: faltan las columnas: ' + faltantes.join(', ') + '.');
        }

        const leer = (f, c, fn) => c ? fn(celda(ws, f, c)) : fn(undefined);

        // [3] Filas de datos
        const lista = [];
        for (let f = filaEncabezado + 1; f <= ultimaFila; f++) {
            const numero = leerEntero(celda(ws, f, col.empleado));
            const nombre = textoRecortado(celda(ws, f, col.nombre));

            // Saltar filas sin número de empleado válido o filas de resumen por concepto
            if (numero === 0) continue;
            if (normalizarTexto(nombre).includes('falta injustificada')) continue;

            lista.push({
                NumeroEmpleado: numero,
                Nombre: nombre,
                Nomina: leer(f, col.nomina, textoRecortado),
                Planta: leer(f, col.planta, textoRecortado),
                Departamento: leer(f, col.departamento, textoRecortado),
                FechaFalta: leerDia(celda(ws, f, col.fechaFalta)),
                FechaAplicacion: leer(f, col.fechaAplicacion, leerDia),
                Concepto: textoRecortado(celda(ws, f, col.concepto)),
                Descuento: leer(f, col.descuento, leerDecimal)
            });
        }
        return lista;
    }

    /** Todas las faltas injustificadas válidas agrupadas por número de empleado, ordenadas por fecha. */
    function ausentismosPorEmpleado(libro) {
        const porEmpleado = new Map();
        for (const a of leerAusentismos(libro)) {
            if (!normalizarTexto(a.Concepto).includes('falta injustificada')) continue;
            if (a.FechaFalta <= F.DIA_MIN) continue;
            if (!porEmpleado.has(a.NumeroEmpleado)) porEmpleado.set(a.NumeroEmpleado, []);
            porEmpleado.get(a.NumeroEmpleado).push(a);
        }
        for (const lista of porEmpleado.values()) {
            lista.sort((a, b) => a.FechaFalta - b.FechaFalta);
        }
        return porEmpleado;
    }

    /** Última falta injustificada de cada empleado (compatibilidad). */
    function ultimosAusentismos(libro) {
        const resultado = [];
        for (const lista of ausentismosPorEmpleado(libro).values()) {
            if (lista.length) resultado.push(lista[lista.length - 1]);
        }
        return resultado;
    }

    // ── Tabla de resultados modificada ──────────────────────────────────────

    /** Interpreta la columna VacacionesAprobadas tanto en formato booleano como texto ("Sí"/"No"). */
    function interpretarAprobacion(c) {
        if (esVacia(c)) return false;
        if (c.t === 'b') return Boolean(c.v);
        if (c.t === 'n') return c.v === 1;
        const val = normalizarTexto(textoRecortado(c));
        return val === 'si' || val === 'true' || val === '1' || val === 'aprobada' || val === 'aprobado';
    }

    /**
     * Lee un Excel de resultados exportado previamente y modificado por el usuario
     * para reconstruir la tabla y regenerar los calendarios por supervisor.
     */
    function leerResultadosModificados(libro) {
        const ws = hojaPorNombre(libro, 'Resultados') || primeraHoja(libro);
        if (!ws || hojaVacia(ws)) {
            throw new Error('El archivo de tabla modificada está vacío.');
        }

        const ultimaFila = ultimaFilaUsada(ws) ?? 1;

        // [1] Mapear encabezados de la fila 1 (tolerante a orden o variantes de nombre)
        const columnas = {};
        for (let k = 1; k <= 30; k++) {
            const t = normalizarTexto(texto(celda(ws, 1, k)));
            if (t && !(t in columnas)) columnas[t] = k;
        }

        const col = {
            id: columnas['idformulario'] ?? columnas['id'] ?? 1,
            hora: columnas['horadesolicitud'] ?? columnas['fecha solicitud'] ?? 2,
            numEmp: columnas['numerodeempleado'] ?? columnas['empleado'] ?? 3,
            nombre: columnas['nombrecompleto'] ?? columnas['nombre'] ?? 4,
            aprobadas: columnas['vacacionesaprobadas'] ?? columnas['aprobada'] ?? 5,
            resultado: columnas['resultado'] ?? 6,
            supervisor: columnas['supervisor'] ?? 7,
            saldo: columnas['saldoganado'] ?? columnas['saldo'] ?? 8,
            inicio: columnas['fechainiciovacaciones'] ?? columnas['inicio'] ?? 9,
            fin: columnas['fechafinvacaciones'] ?? columnas['fin'] ?? 10,
            dias: columnas['totaldiassolicitados'] ?? columnas['dias'] ?? 11
        };

        if (!columnas['numerodeempleado'] && !columnas['vacacionesaprobadas'] && !columnas['fechainiciovacaciones']) {
            throw new Error('El archivo no contiene las columnas esperadas de resultados (NumeroDeEmpleado, VacacionesAprobadas, FechaInicioVacaciones, etc.).');
        }

        // [2] Leer registros modificados respetando los ajustes manuales de RH
        const resultados = [];
        for (let f = 2; f <= ultimaFila; f++) {
            const numEmp = leerEntero(celda(ws, f, col.numEmp));
            const nombre = textoRecortado(celda(ws, f, col.nombre));
            if (numEmp === 0 && !nombre) continue;

            const inicio = leerDia(celda(ws, f, col.inicio));
            const fin = leerDia(celda(ws, f, col.fin));
            let dias = leerEntero(celda(ws, f, col.dias));
            if (dias <= 0 && inicio > F.DIA_MIN && fin >= inicio) {
                dias = fin - inicio + 1;
            }

            const aprobada = interpretarAprobacion(celda(ws, f, col.aprobadas));
            let resultadoTxt = textoRecortado(celda(ws, f, col.resultado));
            if (!resultadoTxt) {
                resultadoTxt = aprobada ? 'Aprobada (modificada)' : 'No aprobada';
            }

            resultados.push({
                IdFormulario: leerEntero(celda(ws, f, col.id)),
                HoraDeSolicitud: leerMarca(celda(ws, f, col.hora)),
                NumeroDeEmpleado: numEmp,
                NombreCompleto: nombre.toLocaleUpperCase('es-MX'),
                Supervisor: textoRecortado(celda(ws, f, col.supervisor)),
                VacacionesAprobadas: aprobada,
                Resultado: resultadoTxt,
                SaldoGanado: leerDecimal(celda(ws, f, col.saldo)),
                FechaInicioVacaciones: inicio > F.DIA_MIN ? inicio : null,
                FechaFinVacaciones: fin > F.DIA_MIN ? fin : null,
                TotalDiasSolicitados: dias,
                Ausentismo: null
            });
        }

        if (!resultados.length) {
            throw new Error('No se encontraron registros válidos en la tabla modificada.');
        }

        return resultados;
    }

    RRHH.LectorExcel = {
        celda, esVacia, ultimaFilaUsada, hojaVacia, primeraHoja, hojaPorNombre,
        texto, intentarEntero, leerEntero, leerDecimal, leerMarca, leerDia,
        leerSolicitudes, solicitudesPorEmpleado,
        leerSaldos, saldosPorEmpleado,
        leerAusentismos, ausentismosPorEmpleado, ultimosAusentismos,
        leerResultadosModificados,
        NOMBRE_HOJA_AUSENTISMOS
    };
})(globalThis.RRHH = globalThis.RRHH || {});