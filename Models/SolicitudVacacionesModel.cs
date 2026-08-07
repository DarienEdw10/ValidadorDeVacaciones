using Microsoft.AspNetCore.Http;
using System;
using System.ComponentModel.DataAnnotations;

namespace SVacaciones.Models
{
    public class SolicitudVacacionesModel
    {
        [Required(ErrorMessage = "Indique la fecha de solicitud")]
        [DataType(DataType.Date)]
        public DateTime FechaSolicitud { get; set; } = DateTime.Today;

        [Required(ErrorMessage = "El Archivo 1 es obligatorio")]
        public IFormFile? Archivo1 { get; set; }

        [Required(ErrorMessage = "El Archivo 2 es obligatorio")]
        public IFormFile? Archivo2 { get; set; }

        [Required(ErrorMessage = "El Archivo 3 es obligatorio")]
        public IFormFile? Archivo3 { get; set; }

        [Required(ErrorMessage = "Seleccione la fecha de inicio")]
        [DataType(DataType.Date)]
        public DateTime FechaInicio { get; set; } = DateTime.Today.AddDays(1);

        [Required(ErrorMessage = "Seleccione la fecha de fin")]
        [DataType(DataType.Date)]
        public DateTime FechaFin { get; set; } = DateTime.Today.AddDays(1);
    }
}