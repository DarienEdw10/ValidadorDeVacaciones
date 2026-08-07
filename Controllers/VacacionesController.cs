using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using SVacaciones.Models;
using ClosedXML.Excel;
using System;
using System.IO;

namespace SVacaciones.Controllers
{
    public class VacacionesController : Controller
    {
        public IActionResult Solicitar()
        {
            return View();
        }

        [HttpPost]
        public IActionResult Solicitar(SolicitudVacacionesModel model)
        {
            // 1. Validar que se hayan adjuntado los 3 archivos
            if (model.Archivo1 == null || model.Archivo2 == null || model.Archivo3 == null)
            {
                TempData["Error"] = "Es obligatorio adjuntar los 3 archivos requeridos.";
                return View(model);
            }

            // 2. Validar extensiones (.xlsx / .xls)
            string[] extensionesValidas = { ".xlsx", ".xls" };
            if (!EsExtensionValida(model.Archivo1, extensionesValidas) ||
                !EsExtensionValida(model.Archivo2, extensionesValidas) ||
                !EsExtensionValida(model.Archivo3, extensionesValidas))
            {
                TempData["Error"] = "Todos los archivos adjuntos deben ser hojas de cálculo de Excel (.xlsx o .xls).";
                return View(model);
            }

            // 3. Validar nombres de archivo esperados
            if (!ValidarNombreArchivo(model.Archivo1, "solicitud"))
            {
                TempData["Error"] = "El Archivo 1 debe llamarse exactamente 'Solicitud de vacaciones.xlsx'.";
                return View(model);
            }

            if (!ValidarNombreArchivo(model.Archivo2, "saldo"))
            {
                TempData["Error"] = "El Archivo 2 debe llamarse exactamente 'Saldo de Vacaciones.xlsx'.";
                return View(model);
            }

            if (!ValidarNombreArchivo(model.Archivo3, "ausentismos"))
            {
                TempData["Error"] = "El Archivo 3 debe llamarse exactamente 'Reporte de Ausentismos.xlsx'.";
                return View(model);
            }

            // -------------------------------------------------------------
            // 4. VALIDACIÓN DE FECHA DE SOLICITUD VS FECHA DE VACACIONES
            // -------------------------------------------------------------
            DateTime fechaSolicitud = model.FechaSolicitud.Date;

            // a) La fecha de inicio NO debe ser el mismo día de la solicitud ni días pasados
            if (model.FechaInicio <= fechaSolicitud)
            {
                TempData["Error"] = "El periodo vacacional NO puede iniciar el mismo día de la solicitud ni en fechas pasadas. Debe iniciar a partir del día siguiente.";
                return View(model);
            }

            // b) La fecha fin debe ser estrictamente mayor al día de la solicitud
            if (model.FechaFin <= fechaSolicitud)
            {
                TempData["Error"] = "La fecha fin debe ser estrictamente MAYOR al día de la solicitud.";
                return View(model);
            }

            // c) La fecha fin debe ser igual o posterior a la fecha de inicio
            if (model.FechaFin < model.FechaInicio)
            {
                TempData["Error"] = "La fecha fin debe ser mayor o igual a la fecha de inicio del periodo vacacional.";
                return View(model);
            }

            // d) Calcular el total de días solicitados
            int diasSolicitados = (model.FechaFin - model.FechaInicio).Days + 1;

            // e) Validar congruencia contra el saldo de días disponibles
            int diasDisponibles = ObtenerDiasDisponiblesExcel(model.Archivo2);

            if (diasDisponibles > 0 && diasSolicitados > diasDisponibles)
            {
                TempData["Error"] = $"Incongruencia de días: Está solicitando {diasSolicitados} días de vacaciones, pero el trabajador solo cuenta con {diasDisponibles} días disponibles según el reporte de Saldo de Vacaciones.";
                return View(model);
            }

            // 5. Validar que los archivos no estén vacíos
            if (!ValidarContenidoExcel(model.Archivo1) ||
                !ValidarContenidoExcel(model.Archivo2) ||
                !ValidarContenidoExcel(model.Archivo3))
            {
                TempData["Error"] = "Uno o más archivos Excel están vacíos o corruptos.";
                return View(model);
            }

            // -------------------------------------------------------------
            // 6. ESCRIBIR LA FECHA DE SOLICITUD Y DE VACACIONES EN EL EXCEL
            // -------------------------------------------------------------
            bool guardadoExitoso = RegistrarSolicitudEnExcel(
                model.Archivo1,
                fechaSolicitud,
                model.FechaInicio,
                model.FechaFin,
                diasSolicitados
            );

            if (!guardadoExitoso)
            {
                TempData["Error"] = "Ocurrió un error al intentar escribir la fecha de solicitud en el archivo Excel.";
                return View(model);
            }

            TempData["Exito"] = $"¡Solicitud procesada correctamente! Fecha de solicitud: {fechaSolicitud:dd/MM/yyyy}. Periodo: {model.FechaInicio:dd/MM/yyyy} al {model.FechaFin:dd/MM/yyyy} ({diasSolicitados} días).";
            return RedirectToAction("Solicitar");
        }

        public IActionResult DescargarPlantilla(string? tipo)
        {
            string? nombreArchivo = tipo switch
            {
                "solicitud" => "Solicitud de vacaciones.xlsx",
                "saldo" => "Saldo de Vacaciones.xlsx",
                "ausentismos" => "Reporte de Ausentismos.xlsx",
                _ => null
            };

            if (string.IsNullOrEmpty(nombreArchivo)) return NotFound();

            string rutaArchivo = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "Plantillas", nombreArchivo);

            if (!System.IO.File.Exists(rutaArchivo))
            {
                TempData["Error"] = $"El archivo '{nombreArchivo}' no se encuentra cargado en el servidor.";
                return RedirectToAction("Solicitar");
            }

            byte[] bytes = System.IO.File.ReadAllBytes(rutaArchivo);
            return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", nombreArchivo);
        }

        private bool EsExtensionValida(IFormFile archivo, string[] extensiones)
        {
            var ext = Path.GetExtension(archivo.FileName).ToLower();
            return Array.Exists(extensiones, e => e == ext);
        }

        private bool ValidarNombreArchivo(IFormFile archivo, string tipo)
        {
            string nombreSubido = Path.GetFileNameWithoutExtension(archivo.FileName).Trim().ToLower();

            return tipo switch
            {
                "solicitud" => nombreSubido.Contains("solicitud"),
                "saldo" => nombreSubido.Contains("saldo"),
                "ausentismos" => nombreSubido.Contains("ausentismos") || nombreSubido.Contains("reporte"),
                _ => false
            };
        }

        private bool ValidarContenidoExcel(IFormFile archivo)
        {
            try
            {
                using (var stream = archivo.OpenReadStream())
                using (var workbook = new XLWorkbook(stream))
                {
                    var worksheet = workbook.Worksheet(1);
                    return !worksheet.IsEmpty();
                }
            }
            catch
            {
                return false;
            }
        }

        private int ObtenerDiasDisponiblesExcel(IFormFile archivoSaldo)
        {
            try
            {
                using (var stream = archivoSaldo.OpenReadStream())
                using (var workbook = new XLWorkbook(stream))
                {
                    var worksheet = workbook.Worksheet(1);
                    var celdaSaldo = worksheet.Cell(2, 2); 
                    if (celdaSaldo.TryGetValue(out int dias))
                    {
                        return dias;
                    }
                }
            }
            catch
            {
            }
            return 0;
        }

        private bool RegistrarSolicitudEnExcel(IFormFile archivoSolicitud, DateTime fechaSolicitud, DateTime inicio, DateTime fin, int totalDias)
        {
            try
            {
                using (var stream = archivoSolicitud.OpenReadStream())
                using (var workbook = new XLWorkbook(stream))
                {
                    var worksheet = workbook.Worksheet(1);

                    // Escribe las fechas directamente dentro del Excel enviado
                    worksheet.Cell("A2").Value = "FECHA DE SOLICITUD:";
                    worksheet.Cell("B2").Value = fechaSolicitud.ToString("dd/MM/yyyy");

                    worksheet.Cell("A3").Value = "INICIO DE VACACIONES:";
                    worksheet.Cell("B3").Value = inicio.ToString("dd/MM/yyyy");

                    worksheet.Cell("A4").Value = "FIN DE VACACIONES:";
                    worksheet.Cell("B4").Value = fin.ToString("dd/MM/yyyy");

                    worksheet.Cell("A5").Value = "TOTAL DÍAS:";
                    worksheet.Cell("B5").Value = totalDias;

                    worksheet.Columns().AdjustToContents();

                    // Guarda el archivo procesado en wwwroot/ArchivosProcesados
                    string carpetaDestino = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "ArchivosProcesados");
                    if (!Directory.Exists(carpetaDestino))
                    {
                        Directory.CreateDirectory(carpetaDestino);
                    }

                    string nombreGuardado = $"Solicitud_{fechaSolicitud:yyyyMMdd_HHmmss}.xlsx";
                    string rutaGuardado = Path.Combine(carpetaDestino, nombreGuardado);

                    workbook.SaveAs(rutaGuardado);
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }
    }
}