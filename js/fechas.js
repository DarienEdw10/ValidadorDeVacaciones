// ─────────────────────────────────────────────────────────────────────────────
// Utilidades de fechas.
//
// Para evitar desfases por zona horaria NO se usan objetos Date "locales".
// Se manejan dos representaciones simples:
//
//   • Día (equivalente a DateOnly de C#): número entero de días desde
//     1970-01-01. Se compara con <, >, === y se suma con +.
//
//   • Marca de tiempo (equivalente a DateTime de C#): milisegundos desde
//     1970-01-01 00:00 "sin zona horaria" (se calcula con métodos UTC, pero
//     representa la hora local tal cual viene en Excel).
// ─────────────────────────────────────────────────────────────────────────────
(function (RRHH) {
    'use strict';

    const MS_POR_DIA = 86400000;

    // Días entre 1899-12-30 (base de las fechas seriales de Excel) y 1970-01-01.
    const OFFSET_EXCEL = 25569;

    // DateOnly.MinValue (0001-01-01) y DateOnly.MaxValue (9999-12-31).
    const DIA_MIN = -719162;
    const DIA_MAX = 2932896;

    const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio',
        'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

    function crearDia(anio, mes, dia) {
        // setUTCFullYear evita que Date.UTC interprete años 0-99 como 19xx.
        const d = new Date(0);
        d.setUTCFullYear(anio, mes - 1, dia);
        return Math.floor(d.getTime() / MS_POR_DIA);
    }

    function crearMarca(anio, mes, dia, hora, minuto, segundo) {
        return crearDia(anio, mes, dia) * MS_POR_DIA
            + ((hora || 0) * 3600 + (minuto || 0) * 60 + (segundo || 0)) * 1000;
    }

    function partes(dia) {
        const d = new Date(dia * MS_POR_DIA);
        return { anio: d.getUTCFullYear(), mes: d.getUTCMonth() + 1, dia: d.getUTCDate() };
    }

    function diaDeMarca(marca) {
        return Math.floor(marca / MS_POR_DIA);
    }

    const DIAS_POR_MES = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

    function diasEnMes(anio, mes) {
        return mes === 2 && esBisiesto(anio) ? 29 : DIAS_POR_MES[mes - 1];
    }

    function esBisiesto(anio) {
        return (anio % 4 === 0 && anio % 100 !== 0) || anio % 400 === 0;
    }

    /** Equivalente a DateOnly.AddMonths: si el día no existe, se ajusta al último del mes. */
    function sumarMeses(dia, meses) {
        const p = partes(dia);
        const total = (p.anio * 12 + (p.mes - 1)) + meses;
        const anio = Math.floor(total / 12);
        const mes = (total % 12) + 1;
        return crearDia(anio, mes, Math.min(p.dia, diasEnMes(anio, mes)));
    }

    /** 0 = lunes ... 6 = domingo. */
    function diaSemanaLunesPrimero(dia) {
        const domingoPrimero = new Date(dia * MS_POR_DIA).getUTCDay();
        return (domingoPrimero + 6) % 7;
    }

    /** Equivalente a DateTime.FromOADate (fecha serial de Excel → marca de tiempo). */
    function marcaDesdeSerialExcel(serial) {
        if (!isFinite(serial) || serial <= -657435 || serial >= 2958466) return null;
        const ms = Math.trunc(serial * MS_POR_DIA + (serial >= 0 ? 0.5 : -0.5));
        // .NET trata la parte fraccionaria de seriales negativos como positiva.
        const ajustado = ms < 0 ? ms - (ms % MS_POR_DIA) * 2 : ms;
        return ajustado - OFFSET_EXCEL * MS_POR_DIA;
    }

    function serialExcelDesdeMarca(marca) {
        return marca / MS_POR_DIA + OFFSET_EXCEL;
    }

    function serialExcelDesdeDia(dia) {
        return dia + OFFSET_EXCEL;
    }

    /**
     * Interpreta texto de fecha con convenciones es-MX (día/mes/año), además de
     * ISO (año-mes-día) y formatos con nombre/abreviatura de mes separados por
     * espacios, guiones o diagonales. Acepta hora opcional (24 h o a. m./p. m.).
     * Regresa una marca de tiempo o null.
     */
    function interpretarTextoFecha(texto) {
        const s = String(texto).trim().toLowerCase().replace(/\s+/g, ' ');
        if (!s) return null;

        const reHora = '(?:[ t](\\d{1,2}):(\\d{2})(?::(\\d{2})(?:\\.\\d+)?)?\\s*(a\\.?\\s?m\\.?|p\\.?\\s?m\\.?)?)?';
        let m, anio, mes, dia;

        // ISO: 2026-08-05 [10:30[:00]]
        if ((m = s.match(new RegExp('^(\\d{4})[-/.](\\d{1,2})[-/.](\\d{1,2})' + reHora + 'z?$')))) {
            anio = +m[1]; mes = +m[2]; dia = +m[3];
        }
        // es-MX: 05/08/2026, 5-8-26, 05.08.2026 [10:30[:00] [p. m.]]
        else if ((m = s.match(new RegExp('^(\\d{1,2})[-/.](\\d{1,2})[-/.](\\d{2}|\\d{4})' + reHora + '$')))) {
            dia = +m[1]; mes = +m[2]; anio = +m[3];
            if (m[3].length === 2) anio += anio < 50 ? 2000 : 1900;
            // Si viene en formato estadounidense (MM/DD/AAAA) con día > 12, se invierte
            /* Porque si excel exporta una fecha en formato EUS ejemplo 08/25/2026, anteriormente mes quedaba 
             como 25, la validacion fallaba y devolvia null (01/01/0001)
            */
            if (mes > 12 && dia <= 12) {
                const tmp = dia;
                dia = mes;
                mes = tmp;
            }
        }
        // es-MX con nombre de mes: 5 de agosto de 2026 / 5 agosto 2026 / 05-ago-2026 / 05/ago/2026
        /*
        Aceptacion  de nombres / Abreviaturas de mes separados por guiones o diagonales y años de 2 digitos
        */
        else if ((m = s.match(new RegExp('^(\\d{1,2})(?:\\s+de\\s+|[-/.\\s]+)([a-záéíóú]+)\\.?(?:\\s+de\\s+|[-/.\\s]+)(\\d{2}|\\d{4})' + reHora + '$')))) {
            const mesTxt = m[2].normalize('NFD').replace(/[\u0300-\u036f]/g, '');
            const idx = MESES.findIndex(n => n === mesTxt || (n.slice(0, 3) === mesTxt.slice(0, 3) && mesTxt.length <= n.length));
            if (idx < 0) return null;
            dia = +m[1]; mes = idx + 1; anio = +m[3];
            if (m[3].length === 2) anio += anio < 50 ? 2000 : 1900;
        } else {
            return null;
        }

        if (mes < 1 || mes > 12 || dia < 1 || dia > diasEnMes(anio, mes)) return null;

        let hora = m[4] !== undefined ? +m[4] : 0;
        const minuto = m[5] !== undefined ? +m[5] : 0;
        const segundo = m[6] !== undefined ? +m[6] : 0;
        const ampm = m[7];
        if (ampm) {
            if (hora < 1 || hora > 12) return null;
            const esPm = ampm.charAt(0) === 'p';
            if (esPm && hora < 12) hora += 12;
            if (!esPm && hora === 12) hora = 0;
        }
        if (hora > 23 || minuto > 59 || segundo > 59) return null;

        return crearMarca(anio, mes, dia, hora, minuto, segundo);
    }

    /** Valor de un <input type="date"> ("yyyy-mm-dd") → día. */
    function diaDesdeInput(valor) {
        const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(valor || '');
        return m ? crearDia(+m[1], +m[2], +m[3]) : null;
    }

    function inputDesdeDia(dia) {
        const p = partes(dia);
        return p.anio + '-' + dos(p.mes) + '-' + dos(p.dia);
    }

    function hoy() {
        const d = new Date();
        return crearDia(d.getFullYear(), d.getMonth() + 1, d.getDate());
    }

    function dos(n) { return String(n).padStart(2, '0'); } //01/01/0001 // -
    //Aqui la funcion devuleve una - si la fecha viene vacia o invalida en la tabla modificada
    function formatearDia(dia) {
        if (dia === null || dia === undefined || dia <= DIA_MIN) return '-';
        const p = partes(dia);
        return dos(p.dia) + '/' + dos(p.mes) + '/' + String(p.anio).padStart(4, '0');
    }

    function formatearMarca(marca) {
        if (marca === null || marca === undefined || diaDeMarca(marca) <= DIA_MIN) return '-';
        const d = new Date(marca);
        return formatearDia(diaDeMarca(marca)) + ' ' + dos(d.getUTCHours()) + ':' + dos(d.getUTCMinutes());
    }

    /** "Agosto 2026" */
    function nombreMes(anio, mes) {
        const n = MESES[mes - 1];
        return n.charAt(0).toUpperCase() + n.slice(1) + ' ' + anio;
    }

    RRHH.Fechas = {
        MS_POR_DIA, DIA_MIN, DIA_MAX,
        crearDia, crearMarca, partes, diaDeMarca, diasEnMes, sumarMeses,
        diaSemanaLunesPrimero, marcaDesdeSerialExcel, serialExcelDesdeMarca,
        serialExcelDesdeDia, interpretarTextoFecha, diaDesdeInput, inputDesdeDia,
        hoy, formatearDia, formatearMarca, nombreMes
    };
})(globalThis.RRHH = globalThis.RRHH || {});