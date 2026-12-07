# Validador de vacaciones: reglas de negocio y migración a versión portable

Este documento describe qué decide el validador y por qué, así como su migración de la aplicación web
ASP.NET MVC (`Autotek.RRHH.Web`) a una versión portable de solo HTML, CSS y JavaScript
(`Autotek.RRHH.Standalone`). Las instrucciones de uso para el usuario final están en
[LEEME.md](LEEME.md).

---

## 1. Propósito

Recursos Humanos recibe solicitudes de vacaciones capturadas en un formulario. El validador cruza esas
solicitudes con el saldo de vacaciones y con el reporte de ausentismos para decidir cuáles se aprueban.
También genera un calendario por supervisor para detectar días en que varios colaboradores de un mismo
equipo faltarían al mismo tiempo, y permite recargar una tabla de resultados modificada manualmente por
RH para regenerar los calendarios al instante.

## 2. Entradas

| Entrada | Descripción |
|---|---|
| **Fecha de inicio** y **Fecha fin** del periodo vacacional | Ventana de referencia que se está autorizando. La fecha fin debe ser mayor o igual a la de inicio. |
| **Fecha de solicitud** | Día en que los colaboradores llenaron el formulario. Solo se procesan las solicitudes de ese día. |
| Archivo 1: **Solicitud de vacaciones** | Exportación del formulario. Primera hoja; encabezados en la fila 1. |
| Archivo 2: **Saldo de Vacaciones** | Reporte de nómina. Primera hoja; tabla agrupada por empleado. |
| Archivo 3: **Reporte de Ausentismos** | Reporte de nómina. Hoja llamada `"Reporte de Ausentismos"`. |
| **Tabla de resultados modificada** *(opcional)* | Archivo `.xlsx` o `.xls` exportado previamente por el sistema y editado por RH para recalcular contadores y calendarios sin volver a aplicar los rechazos automáticos. |

Los archivos deben ser `.xlsx` o `.xls` y no pueden estar vacíos. Hay plantillas de cada reporte en
[Plantillas/](Plantillas/).

### 2.1 Columnas que se leen

**Solicitud de vacaciones** (posición fija, datos desde la fila 2; se omiten filas completamente vacías):

| Col. | Encabezado en la plantilla | Uso |
|---|---|---|
| A | Id | Folio de la solicitud |
| C | Hora de finalización | Fecha y hora de la solicitud: filtra por fecha de solicitud y define el orden |
| F | Número de control | Número de empleado |
| G | Nombre completo | Se muestra en mayúsculas (`es-MX`) |
| H | Supervisor(a) | Agrupa los calendarios |
| J | ¿Tiene disciplinas? | Si dice `Sí` (insensible a mayúsculas y acentos), rechaza la solicitud |
| K | He leído la imagen… | Debe decir `Acepto` (insensible a mayúsculas y espacios) |
| L | Fecha de inicio de vacaciones | Inicio del periodo solicitado |
| M | Fecha de fin de vacaciones | Fin del periodo solicitado (se extiende a domingo si es semana completa) |
| N | Total de días que desea solicitar | Días que se descuentan del saldo (excluye días festivos según lo capturado en Excel) |

La columna I (saldo que declara el empleado) se lee, pero **no interviene en ninguna regla**. El saldo
disponible y los ausentismos se toman siempre de los reportes oficiales de nómina.

**Saldo de Vacaciones** (posición fija). La fila de encabezados se busca en las primeras 50 filas:
debe tener `Empleado` en C y `Nombre` en D.

| Col. | Campo | Col. | Campo |
|---|---|---|---|
| C | Empleado | J | **Fin Ejercicio** |
| D | Nombre | K | Inicio Vencimiento |
| E | Fecha Antigüedad | L | **Fin Vencimiento** |
| F | Clave Prestación | M–P | Días prestación, ganados, aplicados, vencidos |
| G | Ejercicio | Q | **Saldo Días** |
| H | Aniversario | R | Días Periodo |
| I | Inicio Ejercicio | | |

Reglas de lectura de filas:
- Se descartan las filas de título o agrupador: columna B que empieza con `Empleado:` o `Total Empleado`, o que dice `Saldo de Vacaciones`.
- Se descartan las filas en que C (`Empleado`) no es un número entero, o en que D (`Nombre`) está vacío o dice `Nombre`.
- Las columnas G (`Ejercicio`), H (`Aniversario`) y R (`Días Periodo`) se leen de forma tolerante (`leerEntero`, asumiendo `0` si vienen vacías o con decimales) para evitar descartar registros válidos de saldo.
- **Se conservan los saldos negativos (`Saldo Días < 0`)** para descontar días adelantados o deudas previas antes de sumar los días disponibles del colaborador.

**Reporte de Ausentismos** (columnas ubicadas por el texto del encabezado, ver §6.4). La fila de
encabezados es la primera que tiene una celda `Empleado` seguida de una celda `Nombre`. Se usan las
columnas `Empleado`, `Nombre`, `Fecha Falta` y `Concepto Desc`. Si no existe `Concepto Desc`, se usa
`Concepto`. Se omiten filas sin número de empleado válido (`0`) o filas de resumen/subtotal cuyo nombre
contenga `FALTA INJUSTIFICADA`, continuando la lectura hasta el final de la hoja.

**Tabla de resultados modificada** (encabezados en la fila 1 de la hoja `Resultados` o primera hoja):
Lee `IdFormulario`, `HoraDeSolicitud`, `NumeroDeEmpleado`, `NombreCompleto`, `VacacionesAprobadas`
(acepta `TRUE`/`FALSE`, `1`/`0`, `Sí`/`No`, `Aprobada`), `Resultado`, `Supervisor`, `SaldoGanado`,
`FechaInicioVacaciones`, `FechaFinVacaciones` y `TotalDiasSolicitados`.

---

## 3. Reglas de negocio

### 3.1 Selección y orden de las solicitudes

1. Se toman solo las solicitudes cuya **Hora de finalización** cae en la **fecha de solicitud**
   indicada. Si no hay ninguna, el proceso se detiene con el mensaje
   *"No se encontraron solicitudes para la fecha dd/MM/yyyy."*
2. Las solicitudes se ordenan cronológicamente por hora y se agrupan por empleado. Los empleados se
   procesan en el orden de su primera solicitud.

Este orden importa, porque las solicitudes de un mismo empleado **compiten por el mismo saldo**: la
primera que se aprueba lo descuenta antes de evaluar la siguiente (§3.3, regla 8).

### 3.2 Ausentismo considerado

De cada empleado se recopilan todas sus faltas injustificadas válidas (filas donde `Concepto Desc` o
`Concepto` contiene `falta injustificada` y `Fecha Falta` es una fecha válida), ordenadas
cronológicamente. Al evaluar una solicitud, se toma su **última falta injustificada ocurrida en o
antes del inicio de vacaciones** (`FechaFalta <= InicioVacaciones`). Los demás conceptos (permisos sin
goce, incapacidades, suspensiones, etc.) no cuentan.

### 3.3 Evaluación de cada solicitud

Antes de evaluar las reglas, si las fechas de inicio y fin son válidas, el sistema aplica el **ajuste
de semana completa** (§3.4) para determinar la fecha fin que se reflejará en el calendario. Luego, las
reglas se aplican en este orden; la primera que se cumple define el resultado:

| # | Regla | Condición | Resultado |
|---|---|---|---|
| 1 | Aceptación del periodo | La columna K no dice `Acepto` | **No aceptó haber leído periodo de vacaciones** |
| 2 | Medidas disciplinarias | La columna J dice `Sí` / `Si` | **Tiene medidas disciplinarias** |
| 3 | Validez de fechas y días | Fechas inválidas (`Fin < Inicio`), `TotalDiasSolicitados <= 0` o mayor al rango natural | **Fechas de vacaciones inválidas** / **Total de días solicitados inválido** / **Días solicitados exceden el rango de fechas** |
| 4 | Ausentismo | Tiene falta injustificada previa (`FechaFalta <= InicioVacaciones`) y *Fecha Falta + 6 meses* es posterior a `InicioVacaciones` | **Tiene ausentismo** |
| 5 | Existencia de saldo | El empleado no aparece en el archivo de saldos | **No tiene saldo en archivo** |
| 6 | Saldos utilizables y deuda | Se descuentan saldos negativos previos y se suman los saldos vigentes y devengados | *(continúa)* |
| 7 | Suficiencia | `SaldoGanado <= 0` o `SaldoGanado < TotalDiasSolicitados` | **Saldo insuficiente**, precedido del último motivo de exclusión, si hubo |
| 8 | Descuento y aprobación | Se descuentan los días del saldo, del ejercicio más antiguo al más reciente | **Aprobada** |

**Detalle de la regla 4 (Ausentismo).** La penalización dura 6 meses naturales desde `FechaFalta` hasta
`InicioVacaciones`. Si el mes destino no tiene ese día, se ajusta al último día del mes: una falta del
31/08 penaliza hasta el 28/02 o el 29/02.

**Detalle de la regla 6 (Saldos utilizables y deuda).**
1. Si el colaborador tiene renglones con `SaldoRestante < 0`, se acumulan como deuda y se restan de sus
   saldos disponibles antes de aprobar días.
2. Los renglones con saldo positivo se revisan en orden ascendente de *Fin Ejercicio* y se excluyen en
   dos casos:
   - Ya venció antes de que empiecen las vacaciones del colaborador (*Fin Vencimiento* < `InicioVacaciones`).
     Motivo: `Saldo no vigente; `.
   - Corresponde a un ejercicio futuro que cierra después de `Math.max(diaFinPeriodo, FinVacaciones)` y
     aún no tiene días devengados (`DiasGanados <= 0`). Motivo: `Sin saldo ganado; `.
3. Si se excluyen varios renglones, el texto conserva solo el **último** motivo antes de `Saldo insuficiente`.

**Detalle de la regla 8 (Descuento).** El descuento se aplica sobre `SaldoRestante` y persiste durante
toda la corrida. Por ejemplo, si un empleado tiene 10 días y pide 2, luego 1 y luego 2, los saldos que
ven sus solicitudes son 10, 8 y 7. Las solicitudes rechazadas no descuentan nada.

### 3.4 Semana completa (7 días naturales / turno 24/7) y días festivos

- **Marcado de semana completa en calendario:** Cuando un colaborador solicita una semana laboral
  completa (inicia en lunes y termina en viernes o sábado, o solicita mas de 5$ días terminando en
  viernes o sábado), el sistema extiende automáticamente `FechaFinVacaciones` hasta el **domingo** de
  esa semana para marcar los **7 días naturales** en el calendario, dejando la operación preparada para
  esquemas de turno 24/7.
- **Días solicitados tomados del Excel (feriados):** `TotalDiasSolicitados` **no se recalcula** a partir
  de las fechas del calendario; se respeta el valor capturado en la columna N del Excel, ya que un
  operador puede solicitar un rango que cruce días festivos y estos no se descuentan de su saldo.
- **Lo que no revisa:** El validador no exige que las fechas de la solicitud caigan dentro de la
  ventana del formulario (`FechaInicio`–`FechaFin`) ni detecta solicitudes duplicadas del mismo
  empleado (dos solicitudes iguales se evalúan por separado y ambas descuentan saldo).

### 3.5 Calendarios por supervisor

- Solo incluyen solicitudes **aprobadas** con fechas válidas.
- Se agrupan por supervisor, en orden alfabético (`es-MX`). Las solicitudes sin supervisor van a
  *"(Sin supervisor asignado)"*.
- Para cada supervisor se dibujan todos los meses que tocan sus solicitudes, con semanas de lunes a
  domingo, reflejando los 7 días naturales cuando aplica semana completa.
- Un día con dos o más colaboradores del mismo supervisor se marca como **encimado** (en rojo). Cada
  supervisor muestra cuántos días encimados tiene.

### 3.6 Salidas y recarga de tabla modificada

| Acción / Salida | Contenido |
|---|---|
| **Tabla en pantalla** | Una fila por solicitud con folio, empleado, nombre, supervisor, hora de solicitud, inicio, fin (ajustado a 7 días si es semana completa), días solicitados, saldo ganado, resultado y si se aprobó. Incluye contadores de total, aprobadas y no aprobadas. |
| **Descargar Excel** | `Validación de solicitudes - yyyyMMdd_HHmmss.xlsx`, hoja `Resultados`, con las columnas `IdFormulario, HoraDeSolicitud, NumeroDeEmpleado, NombreCompleto, VacacionesAprobadas, Resultado, Supervisor, SaldoGanado, FechaInicioVacaciones, FechaFinVacaciones, TotalDiasSolicitados`. |
| **Cargar tabla modificada (.xlsx)** | Disponible tanto en la pantalla inicial como en la vista de resultados. Permite subir el Excel de resultados editado por RH (cambiando aprobaciones, fechas o supervisores) para actualizar la tabla, los contadores y los calendarios sin revertir los cambios manuales. |
| **Exportar reporte a PDF** | Una página por supervisor con su calendario completo y, al final, la tabla general de resultados paginada. |

---

## 4. Migración a la versión portable

### 4.1 Motivo

La aplicación MVC necesitaba un servidor con .NET 8 solo para tres cosas: leer los Excel, aplicar las
reglas y generar el Excel de salida. No tiene base de datos, autenticación ni estado entre peticiones,
y la exportación a PDF ya se hacía en el navegador. Todo eso se ejecuta ahora en el cliente como una
página estática.

| | Versión web (MVC) | Versión portable |
|---|---|---|
| Ejecución | Servidor ASP.NET Core 8 (IIS o Kestrel) | Doble clic en `index.html` |
| Instalación | Publicar y hospedar | Copiar la carpeta |
| Internet | Necesario para SweetAlert2, iconos, jsPDF y html2canvas (CDN) | No se necesita: todas las librerías están en `lib/` |
| Datos de los empleados | Se suben al servidor | **No salen del equipo** |
| Lectura de Excel | ClosedXML (solo `.xlsx`) | SheetJS (`.xlsx` y `.xls`) |
| Edición posterior | Requería editar manualmente fuera del sistema sin vista de calendario | **Recarga directa del Excel modificado** para regenerar calendarios |

### 4.2 Equivalencia de componentes

| MVC (C#) | Portable (JS) | Nota |
|---|---|---|
| `Utilidades/GestorExcel.cs` | [js/lector-excel.js](js/lector-excel.js) (helpers de celdas) | Reproduce `ReadInt`, `ReadDecimal`, `ReadDate` y `TryGetInt` |
| `Utilidades/GestorSolicitudes.cs` | [js/lector-excel.js](js/lector-excel.js) → `solicitudesPorEmpleado` | Lee además `TieneDisciplinas` y omite filas vacías |
| `Utilidades/GestorSaldoVacaciones.cs` | [js/lector-excel.js](js/lector-excel.js) → `saldosPorEmpleado` | Conserva saldos negativos y evita descartar filas por columnas opcionales |
| `Utilidades/GestorAusentimos.cs` | [js/lector-excel.js](js/lector-excel.js) → `ausentismosPorEmpleado` | **Corregido** (§4.4): ubica columnas por encabezado y recopila todas las faltas |
| `VacacionesController.Solicitar` | [js/validador.js](js/validador.js) → `validar` | **Corregido** (§4.4): disciplinas, semana completa de 7 días, vigencia por `InicioVacaciones` y deuda |
| `Utilidades/CalendarioVacacionesBuilder.cs` | [js/validador.js](js/validador.js) → `construirCalendarios` | Refleja bloques de 7 días naturales en semanas de lunes a domingo |
| — | [js/lector-excel.js](js/lector-excel.js) → `leerResultadosModificados` | Nuevo: permite recargar la tabla editada por RH |
| `VacacionesController.DescargarExcel` | [js/exportar-excel.js](js/exportar-excel.js) | Mismas columnas y nombre de archivo |
| `wwwroot/js/exportar-reporte-pdf.js` | [js/exportar-reporte-pdf.js](js/exportar-reporte-pdf.js) | Renderiza calendarios desplegados y tabla general en PDF |
| `Views/Vacaciones/*.cshtml`, `_Layout.cshtml` | [index.html](index.html) + [js/app.js](js/app.js) | Incluye carga de tabla modificada en inicio y resultados |
| `DescargarPlantilla` | Enlaces directos a [Plantillas/](Plantillas/) | |
| — | [js/fechas.js](js/fechas.js) | Nuevo: sustituye a `DateOnly` y `DateTime` |

Los scripts se cargan como `<script>` clásicos y comparten el objeto global `RRHH`. No se usan módulos
ES porque los navegadores los bloquean al abrir una página desde `file://`.

### 4.3 Decisiones técnicas para conservar el comportamiento

La regla fue **reproducir la semántica de .NET y ClosedXML**, corrigiendo al mismo tiempo las fallas
detectadas en operación por RH.

**Fechas sin zona horaria.** Un `Date` de JavaScript siempre carga una zona horaria, y una fecha de Excel
convertida sin cuidado puede recorrerse un día. Por eso [js/fechas.js](js/fechas.js) usa dos
representaciones numéricas:
- *Día*: entero de días desde 1970-01-01. Equivale a `DateOnly` y se compara con `<` y `>`.
- *Marca de tiempo*: milisegundos "sin zona", calculados con métodos UTC. Equivale a `DateTime`.

`DateOnly.MinValue` (01/01/0001) y `DateOnly.MaxValue` (31/12/9999) se conservan como valores
especiales. Una fecha ilegible vale `MinValue` (y se formatea como `-` en pantalla).

**Lectura de fechas (`ReadDate`).** Se aceptan, en este orden:
1. Serial de Excel, convertido como lo hace `DateTime.FromOADate`, con su mismo redondeo a milisegundos.
2. Texto numérico, que se trata como serial.
3. Texto en formato es-MX (`dd/MM/yyyy`, `d-M-yy`), ISO (`yyyy-MM-dd`), formato estadounidense cuando el
   día es mayor a 12 (`MM/dd/yyyy`), nombres o abreviaturas de mes en español separados por espacios,
   guiones o diagonales (`5 de agosto de 2026`, `05-ago-2026`, `05/ago/2026`), y hora opcional en 24 h o
   con *a. m.*/*p. m.*

**Números y decimales.** Se reproducen ambos redondeos de .NET (`TryGetInt` con redondeo bancario y
`ReadInt` con `AwayFromZero`) y cada suma/resta de saldos se redondea a 6 decimales (`Math.round(x * 1e6) / 1e6`)
para evitar imprecisiones de punto flotante.

**Detalles de ClosedXML que se replicaron:**
- La hoja se busca por nombre sin distinguir mayúsculas.
- La última fila es la última *con contenido* (`LastRowUsed`), no la última con formato.
- Una celda de texto vacía cuenta como vacía.

### 4.4 Errores corregidos y mejoras incorporadas

Durante la migración y auditoría con RH se corrigieron las siguientes fallas de la versión MVC:

1. **Solicitudes que desaparecían del reporte.** Cuando el empleado no estaba en el archivo de saldos,
   el controlador asignaba *"No tiene saldo en archivo"* pero hacía `continue` sin agregarlo a la lista.
   **Ahora** se agrega al reporte con ese resultado.
2. **Reporte de ausentismos inválido tratado como "sin faltas".** Si faltaba la hoja o la fila de
   encabezados, el `catch` devolvía una lista vacía sin aviso. **Ahora** se muestra un error explícito
   indicando la hoja o columnas faltantes.
3. **Faltas injustificadas no detectadas o lectura cortada prematuramente.** El código original buscaba
   el encabezado en C/D pero leía datos desde la columna A, y detenía la lectura (`break`) al topar con
   `FALTA INJUSTIFICADA`. **Ahora** ubica cada columna por el texto normalizado de su encabezado, omite
   filas de subtotal sin cortar la lectura y evalúa la última falta previa al inicio de vacaciones
   (`FechaFalta <= InicioVacaciones`).
4. **Medidas disciplinarias ignoradas.** La columna J (`TieneDisciplinas`) se leía pero no se evaluaba.
   **Ahora** rechaza automáticamente cualquier solicitud con `TieneDisciplinas === 'Sí'`.
5. **Validación de saldo disponible, caducidad y deudas previas.**
   - Antes la caducidad se comparaba contra el filtro del formulario en lugar de `InicioVacaciones`, se
     descartaban filas si alguna columna auxiliar tenía decimales o venía vacía, se ignoraban saldos
     negativos previos y se podían aprobar solicitudes con `TotalDiasSolicitados = 0` y `SaldoGanado = 0`.
   - **Ahora** se descuentan primero los saldos negativos (días adelantados), se valida la vigencia contra
     `InicioVacaciones`, se bloquean solicitudes con `TotalDiasSolicitados <= 0` o `SaldoGanado <= 0`, y
     se respeta el número de días capturado en Excel (para no cobrar días festivos).
6. **Marcado de semana completa (7 días naturales).** Cuando un colaborador pide una semana completa
   (lunes a viernes/sábado o mas de 5$ días hasta viernes/sábado), el calendario extiende `FechaFinVacaciones`
   hasta el domingo para cubrir los 7 días naturales (listo para turno 24/7).
7. **Recarga de tabla modificada.** RH puede descargar el Excel de resultados, editar manualmente
   aprobaciones o fechas y volver a subirlo para regenerar los calendarios por supervisor.

### 4.5 Verificación y casos de prueba

1. **Paridad con C#:** Se verificó que, replicando las reglas base sobre las plantillas oficiales, los
   seriales de Excel, redondeos (`TryGetInt` / `ReadInt`), sumas decimales y ordenamiento `es-MX`
   producen salidas idénticas a .NET.
2. **Pruebas funcionales de reglas actuales:**
   - Rechazo inmediato cuando `¿Tiene disciplinas?` = `Sí` / `Si`.
   - Penalización de 6 meses contados desde `FechaFalta` hasta `InicioVacaciones` (con ajuste de fin de
     mes y sin corte por filas de subtotal en ausentismos).
   - Expansión a 7 días naturales (lunes a domingo) en calendario cuando se solicita semana completa,
     descontando únicamente `TotalDiasSolicitados` del Excel (respetando días festivos).
   - Compensación de saldos negativos previos antes de aprobar días disponibles.
   - Carga de tabla modificada (`.xlsx`/`.xls`) tanto desde el formulario inicial como desde la vista
     de resultados, actualizando contadores, tabla, calendario y exportación a PDF.

### 4.6 Otras diferencias con la versión MVC

| Tema | MVC | Portable |
|---|---|---|
| Archivos `.xls` | Aceptados por el formulario, pero ClosedXML no los lee (error de "vacíos o corruptos") | Se leen correctamente |
| Excel de salida | Tabla de Excel con estilo (ClosedXML) | Rango con autofiltro, anchos de columna y formato de fecha |
| Recarga de resultados | No disponible | Carga de tabla modificada para reconstruir calendarios |
| Mensajes de error de lectura | Genéricos | Indican el archivo: *"Saldo de Vacaciones: …"*, *"Reporte de Ausentismos: …"* |
| Fechas vacías en el formulario | Las validaba el navegador | Mensaje propio |
| Volver al formulario | Menú superior | Menú superior o botón **Nueva validación**; los archivos elegidos se conservan |

### 4.7 Mantenimiento

- **Cambiar una regla de negocio:** [js/validador.js](js/validador.js). Cada regla está numerada igual que
  en §3.3.
- **Cambiar columnas o el formato de un reporte:** [js/lector-excel.js](js/lector-excel.js).
- **Cambiar el manejo de fechas:** [js/fechas.js](js/fechas.js). No use `new Date(texto)` ni métodos
  locales (`getDate`, `getMonth`) sobre fechas de negocio.
- **Actualizar una librería:** reemplace el archivo en `lib/` y ajuste la versión en [LEEME.md](LEEME.md).
  No las cargue desde un CDN, o la aplicación dejará de funcionar sin internet.
- La versión MVC (`Autotek.RRHH.Web`) **no incluye estas correcciones**. Si sigue en uso, conviene
  aplicarle las mismas reglas o retirarla para evitar discrepancias entre versiones.