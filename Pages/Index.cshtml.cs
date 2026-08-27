

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.AspNetCore.Http;
using ClosedXML.Excel;
using UglyToad.PdfPig;

namespace SACAR_INFO.Pages
{
    [RequestSizeLimit(524288000)]
    public class IndexModel : PageModel
    {
        [BindProperty]
        public List<IFormFile>? ArchivosPdf { get; set; } = new();

        public void OnGet() { }

        public class ResultadoPdfModel
        {
            public Dictionary<string, string> DatosGenerales { get; set; } = new();
            public List<Dictionary<string, string>> Componentes { get; set; } = new();
        }

        // ==========================================
        // CASO 1: 1 SOLO EXCEL CONSOLIDADO (3 HOJAS)
        // ==========================================
        public IActionResult OnPostConsolidado()
        {
            if (ArchivosPdf == null || ArchivosPdf.Count == 0) return Page();

            using (var workbook = new XLWorkbook())
            {
                var wsGenerales = workbook.Worksheets.Add("Datos generales");
                string[] cabecerasGenerales = {
                    "Asignación", "Contrato", "No. de Contrato", "Pozo", "Estado del pozo",
                    "Fecha de levantamiento", "Estado", "Municipio", "Estación de Recolección", "Campo",
                    "Coordenadas WGS84", "Telemetría", "Sistema de Inyección", "Colgador", "Válvula Motora", "Capacidad válvula motora [psi]",
                    "Marca de bomba","Equipo", "Presión LDD [psi]", "Libraje", "Personal responsable", "Cargo responsable",
                    "Personal validador", "Cargo validador"
                };
                for (int i = 0; i < cabecerasGenerales.Length; i++)
                    wsGenerales.Cell(1, i + 1).Value = cabecerasGenerales[i];

                var wsComponentes = workbook.Worksheets.Add("Componentes");
                string[] cabecerasComponentes = { "Pozo", "Componente", "Diámetro [in]", "Anillo", "Libraje [psi]" };
                for (int i = 0; i < cabecerasComponentes.Length; i++)
                    wsComponentes.Cell(1, i + 1).Value = cabecerasComponentes[i];

                

                int filaGen = 2;
                int filaComp = 2;
                int filaObs = 2;

                foreach (var archivo in ArchivosPdf)
                {
                    using (var stream = archivo.OpenReadStream())
                    {
                        var resultadoPdf = ExtraerDatosDelPdf(stream);
                        var datos = resultadoPdf.DatosGenerales;
                        string nombrePozo = datos.GetValueOrDefault("Pozo");

                        wsGenerales.Cell(filaGen, 1).Value = datos.GetValueOrDefault("Asignacion");
                        wsGenerales.Cell(filaGen, 2).Value = datos.GetValueOrDefault("Contrato");
                        wsGenerales.Cell(filaGen, 3).Value = datos.GetValueOrDefault("NoContrato");
                        wsGenerales.Cell(filaGen, 4).Value = nombrePozo;
                        wsGenerales.Cell(filaGen, 5).Value = datos.GetValueOrDefault("Estado del pozo");
                        wsGenerales.Cell(filaGen, 6).Value = datos.GetValueOrDefault("Fecha de levantamiento");
                        wsGenerales.Cell(filaGen, 7).Value = datos.GetValueOrDefault("Estado");
                        wsGenerales.Cell(filaGen, 8).Value = datos.GetValueOrDefault("Municipio");
                        wsGenerales.Cell(filaGen, 9).Value = datos.GetValueOrDefault("Estación de Recolección");
                        wsGenerales.Cell(filaGen, 10).Value = datos.GetValueOrDefault("Campo");
                        wsGenerales.Cell(filaGen, 11).Value = datos.GetValueOrDefault("Coordenadas WGS84");
                        wsGenerales.Cell(filaGen, 12).Value = datos.GetValueOrDefault("Telemetría");
                        wsGenerales.Cell(filaGen, 13).Value = datos.GetValueOrDefault("Sistema de Inyección");
                        wsGenerales.Cell(filaGen, 14).Value = datos.GetValueOrDefault("Colgador");
                        wsGenerales.Cell(filaGen, 15).Value = datos.GetValueOrDefault("Válvula Motora");
                        wsGenerales.Cell(filaGen, 16).Value = datos.GetValueOrDefault("Capacidad válvula motora [psi]");
                        wsGenerales.Cell(filaGen, 17).Value = datos.GetValueOrDefault("Marca de bomba");
                        wsGenerales.Cell(filaGen, 18).Value = datos.GetValueOrDefault("Equipo");
                        wsGenerales.Cell(filaGen, 19).Value = datos.GetValueOrDefault("Presión LDD [psi]");
                        wsGenerales.Cell(filaGen, 20).Value = datos.GetValueOrDefault("Libraje");
                        wsGenerales.Cell(filaGen, 21).Value = datos.GetValueOrDefault("Personal responsable");
                        wsGenerales.Cell(filaGen, 22).Value = datos.GetValueOrDefault("Cargo responsable");
                        wsGenerales.Cell(filaGen, 23).Value = datos.GetValueOrDefault("Personal validador");
                        wsGenerales.Cell(filaGen, 24).Value = datos.GetValueOrDefault("Cargo validador");
                        filaGen++;

                        foreach (var comp in resultadoPdf.Componentes)
                        {
                            wsComponentes.Cell(filaComp, 1).Value = nombrePozo;
                            wsComponentes.Cell(filaComp, 2).Value = comp.GetValueOrDefault("Componente");
                            wsComponentes.Cell(filaComp, 3).Value = comp.GetValueOrDefault("Diametro");
                            wsComponentes.Cell(filaComp, 4).Value = comp.GetValueOrDefault("Anillo");
                            wsComponentes.Cell(filaComp, 5).Value = comp.GetValueOrDefault("Libraje");
                            filaComp++;
                        }

                       
                    }
                }

                if (filaGen > 2) wsGenerales.Range(1, 1, filaGen - 1, cabecerasGenerales.Length).CreateTable();
                if (filaComp > 2) wsComponentes.Range(1, 1, filaComp - 1, 5).CreateTable();

                wsGenerales.Columns().AdjustToContents();
                wsComponentes.Columns().AdjustToContents();

                using (var streamMemory = new MemoryStream())
                {
                    workbook.SaveAs(streamMemory);
                    streamMemory.Position = 0;
                    return File(streamMemory.ToArray(),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "ReporteConsolidado.xlsx");
                }
            }
        }

        // ==========================================
        // CASO 2: EXCELS SEPARADOS EN UN ARCHIVO ZIP
        // ==========================================
        public IActionResult OnPostSeparadosPorTitulo()
        {
            if (ArchivosPdf == null || ArchivosPdf.Count == 0) return Page();

            using (var memoryStreamZip = new MemoryStream())
            {
                using (var archive = new ZipArchive(memoryStreamZip, ZipArchiveMode.Create, true))
                {
                    foreach (var archivo in ArchivosPdf)
                    {
                        string tituloDocumento = Path.GetFileNameWithoutExtension(archivo.FileName);

                        using (var workbook = new XLWorkbook())
                        {
                            using (var streamPdf = archivo.OpenReadStream())
                            {
                                var resultadoPdf = ExtraerDatosDelPdf(streamPdf);
                                var datos = resultadoPdf.DatosGenerales;
                                string nombrePozo = datos.GetValueOrDefault("Pozo");

                                var wsGen = workbook.Worksheets.Add("Datos generales");
                                string[] camposIndividuales = {
                                    "Asignación", "Contrato", "No. de Contrato", "Pozo", "Estado del pozo",
                                    "Fecha de levantamiento", "Estado", "Municipio", "Estación de Recolección", "Campo",
                                    "Coordenadas WGS84", "Telemetría", "Sistema de Inyección", "Colgador", "Válvula Motora",
                                    "Capacidad válvula motora [psi]",
                                    "Marca de bomba",  "Equipo", "Presión LDD [psi]", "Libraje", "Personal responsable", "Cargo responsable",
                                    "Personal validador", "Cargo validador"
                                };

                                string[] llaves = {
                                    "Asignacion", "Contrato", "NoContrato", "Pozo", "Estado del pozo",
                                    "Fecha de levantamiento", "Estado", "Municipio", "Estación de Recolección", "Campo",
                                    "Coordenadas WGS84", "Telemetría", "Sistema de Inyección", "Colgador", "Válvula Motora", "Capacidad válvula motora [psi]",
                                    "Marca de bomba", "Equipo", "Presión LDD [psi]", "Libraje", "Personal responsable", "Cargo responsable",
                                    "Personal validador", "Cargo validador"
                                };

                                for (int i = 0; i < camposIndividuales.Length; i++)
                                {
                                    wsGen.Cell(1, i + 1).Value = camposIndividuales[i];
                                    wsGen.Cell(2, i + 1).Value = datos.GetValueOrDefault(llaves[i]);
                                }
                                wsGen.Range(1, 1, 2, camposIndividuales.Length).CreateTable();

                                var wsComp = workbook.Worksheets.Add("Componentes");
                                string[] cabCompInd = { "Componente", "Diámetro [in]", "Anillo", "Libraje [psi]" };
                                for (int i = 0; i < cabCompInd.Length; i++)
                                    wsComp.Cell(1, i + 1).Value = cabCompInd[i];

                                int cIdx = 2;
                                foreach (var comp in resultadoPdf.Componentes)
                                {
                                    wsComp.Cell(cIdx, 1).Value = comp.GetValueOrDefault("Componente");
                                    wsComp.Cell(cIdx, 2).Value = comp.GetValueOrDefault("Diametro");
                                    wsComp.Cell(cIdx, 3).Value = comp.GetValueOrDefault("Anillo");
                                    wsComp.Cell(cIdx, 4).Value = comp.GetValueOrDefault("Libraje1");
                                    cIdx++;
                                }
                                wsComp.Range(1, 1, cIdx - 1, 4).CreateTable();

                               

                                wsGen.Columns().AdjustToContents();
                                wsComp.Columns().AdjustToContents();
                            }

                            var zipEntry = archive.CreateEntry($"{tituloDocumento}_Reporte.xlsx");
                            using (var entryStream = zipEntry.Open())
                            {
                                workbook.SaveAs(entryStream);
                            }
                        }
                    }
                }

                memoryStreamZip.Position = 0;
                return File(memoryStreamZip.ToArray(), "application/zip", "ReportesIndividuales.zip");
            }
        }

        // ==========================================
        // EXTRACCIÓN DE TEXTO DESDE EL PDF
        // ==========================================
        private ResultadoPdfModel ExtraerDatosDelPdf(Stream stream)
        {
            var resultado = new ResultadoPdfModel();
            var dict = resultado.DatosGenerales;

            string[] llaves = {
                "Asignacion", "Contrato", "NoContrato", "Pozo", "Estado del pozo",
                "Fecha de levantamiento", "Estado", "Municipio", "Estación de Recolección", "Campo",
                "Coordenadas WGS84", "Telemetría", "Sistema de Inyección", "Colgador", "Válvula Motora", "Capacidad válvula motora [psi]",
                "Marca de bomba", "Equipo", "Presión LDD [psi]", "Libraje", "Personal responsable", "Cargo responsable",
                "Personal validador", "Cargo validador",
            };

            foreach (var k in llaves)
            {
                dict[k] = "";
            }

            try
            {
                using (var document = UglyToad.PdfPig.PdfDocument.Open(stream))
                {
                    var page = document.GetPages().FirstOrDefault();

                    if (page != null)
                    {
                        var words = page.GetWords()?.ToList() ?? new List<UglyToad.PdfPig.Content.Word>();

                        // 1. Asignación
                        string asignacionCompleta = "";
                        var palabraAdm = words.FirstOrDefault(w => w.Text.Contains("ADM-"));
                        if (palabraAdm != null)
                        {
                            double lineaY = palabraAdm.BoundingBox.Bottom;
                            var palabrasEnRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= palabraAdm.BoundingBox.Left)
                                .OrderBy(w => w.BoundingBox.Left);

                            string textoCrudo = string.Join(" ", palabrasEnRenglon.Select(w => w.Text)).Trim();
                            if (textoCrudo.Contains("Estado:"))
                            {
                                int indexEstado = textoCrudo.IndexOf("Estado:");
                                asignacionCompleta = textoCrudo.Substring(0, indexEstado).Trim();
                            }
                            else
                            {
                                asignacionCompleta = textoCrudo;
                            }
                        }
                        dict["Asignacion"] = asignacionCompleta;

                        // 2. Contrato
                        string contratoCompleta = "";
                        var palabraContrato = words.FirstOrDefault(w => w.Text.Contains("Contrato"));
                        if (palabraContrato != null)
                        {
                            double lineaContratoY = palabraContrato.BoundingBox.Bottom;
                            var palabrasRenglonContrato = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaContratoY) <= 3 && w.BoundingBox.Left >= palabraContrato.BoundingBox.Left)
                                .OrderBy(w => w.BoundingBox.Left);

                            string textoCrudoContrato = string.Join(" ", palabrasRenglonContrato.Select(w => w.Text)).Trim();
                            contratoCompleta = textoCrudoContrato.Replace("Contrato:", "").Trim();
                        }
                        dict["Contrato"] = contratoCompleta;

                        // 3. No. de Contrato
                        string contratoNumeroCompleta = "";
                        foreach (var w in words)
                        {
                            if (w?.Text != null)
                            {
                                string textoLimpio = w.Text.Trim();
                                if (textoLimpio.Length == 9 && textoLimpio.All(char.IsDigit))
                                {
                                    contratoNumeroCompleta = textoLimpio;
                                    break;
                                }
                            }
                        }
                        dict["NoContrato"] = contratoNumeroCompleta;

                        // 4. Estado
                        string estadoUbicacionCompleta = "";
                        var palabraEstadoUbicacion = words.FirstOrDefault(w => w.Text == "Estado:" && w.BoundingBox.Bottom > 700);
                        if (palabraEstadoUbicacion != null)
                        {
                            double lineaY = palabraEstadoUbicacion.BoundingBox.Bottom;
                            double inicioX = palabraEstadoUbicacion.BoundingBox.Right;
                            var palabraTope = words.FirstOrDefault(w => w.Text.Contains("Municipio") && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left > inicioX);
                            double finX = palabraTope != null ? palabraTope.BoundingBox.Left : double.MaxValue;

                            var palabrasRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                                .OrderBy(w => w.BoundingBox.Left);

                            estadoUbicacionCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Trim();
                        }
                        dict["Estado"] = estadoUbicacionCompleta;

                        // 5. Municipio
                        string municipioCompleta = "";
                        var palabraMunicipio = words.FirstOrDefault(w => w.Text.Contains("Municipio"));
                        if (palabraMunicipio != null)
                        {
                            double lineaY = palabraMunicipio.BoundingBox.Bottom;
                            double inicioX = palabraMunicipio.BoundingBox.Right;
                            var palabrasRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < inicioX + 150)
                                .OrderBy(w => w.BoundingBox.Left);

                            municipioCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Trim();
                        }
                        dict["Municipio"] = municipioCompleta;

                        // 6. Campo
                        string campoCompleta = "";
                        var palabraCampo = words.FirstOrDefault(w => w.Text.Contains("Campo"));
                        if (palabraCampo != null)
                        {
                            double lineaY = palabraCampo.BoundingBox.Bottom;
                            double inicioX = palabraCampo.BoundingBox.Right;
                            var palabraTope = words.FirstOrDefault(w => (w.Text.Contains("Fecha") || w.Text.Contains("Coordenadas")) && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left > inicioX);
                            double finX = palabraTope != null ? palabraTope.BoundingBox.Left : double.MaxValue;

                            var palabrasRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                                .OrderBy(w => w.BoundingBox.Left);

                            campoCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Trim();
                        }
                        dict["Campo"] = campoCompleta;

                        
                        // 7. Pozo
                        string PozoCompleta = "";
                        var palabraAdmi = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Pozo"));
                        if (palabraAdmi != null)
                        {
                            double LineaY = palabraAdmi.BoundingBox.Bottom;
                            double inicioX = palabraAdmi.BoundingBox.Right;
                            var palabraEstado = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Estado") && Math.Abs(w.BoundingBox.Bottom - LineaY) <= 3 && w.BoundingBox.Left > inicioX);
                            double finX = palabraEstado != null ? palabraEstado.BoundingBox.Left : double.MaxValue;
                            

                            var palabrasEnRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - LineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                                .OrderBy(w => w.BoundingBox.Left);

                            PozoCompleta = string.Join(" ", palabrasEnRenglon.Select(w => w.Text)).Trim();
                        }
                        dict["Pozo"] = PozoCompleta;

                        // 8. Estación de Recolección
                        string estacionCompleta = "";
                        var palabraEstacion = words.FirstOrDefault(w => w.Text.Contains("Estación de Recolección") || w.Text.Contains("Recolección"));
                        if (palabraEstacion != null)
                        {
                            double lineaY = palabraEstacion.BoundingBox.Bottom;
                            double inicioX = palabraEstacion.BoundingBox.Right;
                            var palabraTope = words.FirstOrDefault(w => w.Text.Contains("Fecha") && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 5 && w.BoundingBox.Left > inicioX);
                            double finX = palabraTope != null ? palabraTope.BoundingBox.Left : double.MaxValue;

                            var palabrasRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 5 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                                .OrderBy(w => w.BoundingBox.Left);

                            estacionCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Trim();
                        }
                        dict["Estación de Recolección"] = estacionCompleta;

                        // 9. Estado del pozo (Blindado contra desbordamientos)
                        string estadoPozoCompleta = "";
                        var palabraPozoEncontrada = words.FirstOrDefault(w => w.Text.Contains("Pozo:"));
                      if (palabraPozoEncontrada != null)
                       {
                          double lineaY = palabraPozoEncontrada.BoundingBox.Bottom;
                          var palabraEstadoInferior = words.FirstOrDefault(w => (w.Text == "Estado:" || w.Text == "Estado") && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 5);

                     if (palabraEstadoInferior != null)
                       {
                           double inicioX = palabraEstadoInferior.BoundingBox.Right;
        
                       // Buscamos el tope si existe, pero si es null, le damos un ancho máximo estricto de 120 píxeles
                        var palabraTope = words.FirstOrDefault(w => (w.Text.Contains("Estación") || w.Text.Contains("Fecha")) && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 5 && w.BoundingBox.Left > inicioX);
                       double finX = palabraTope != null ? palabraTope.BoundingBox.Left : (inicioX + 120); 
             
                     var palabrasRenglon = words
                     .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 5 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                      .OrderBy(w => w.BoundingBox.Left);

                    estadoPozoCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Trim();
                     }
                   }
                   dict["Estado del pozo"] = estadoPozoCompleta;

                        // 10. Fecha de levantamiento
                        string fechaLevantamientoCompleta = "";
                        var palabraFecha = words.FirstOrDefault(w => w.Text.Contains("Fecha:"));
                        if (palabraFecha != null)
                        {
                            double lineaY = palabraFecha.BoundingBox.Bottom;
                            double inicioX = palabraFecha.BoundingBox.Right;
                            var palabrasRenglonFecha = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < inicioX + 100)
                                .OrderBy(w => w.BoundingBox.Left);

                            fechaLevantamientoCompleta = string.Join(" ", palabrasRenglonFecha.Select(w => w.Text)).Trim();
                        }
                        dict["Fecha de levantamiento"] = fechaLevantamientoCompleta;

                        // 11. Coordenadas WGS84
                        string coordenadasCompleta = "";
                        var palabraCoord = words.FirstOrDefault(w => w.Text.Contains("Coordenadas"));
                        if (palabraCoord != null)
                        {
                            double lineaY = palabraCoord.BoundingBox.Bottom;
                            double inicioX = palabraCoord.BoundingBox.Right;
                            var palabraTope = words.FirstOrDefault(w => w.Text.Contains("Campo") && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left > inicioX);
                            double finX = palabraTope != null ? palabraTope.BoundingBox.Left : double.MaxValue;

                            var palabrasRenglon = words
                                .Where(w => Math.Abs(w.BoundingBox.Bottom - lineaY) <= 3 && w.BoundingBox.Left >= inicioX && w.BoundingBox.Left < finX)
                                .OrderBy(w => w.BoundingBox.Left);

                            coordenadasCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Replace("WGS84", "").Replace("WGS 84", "").Trim();
                        }
                        dict["Coordenadas WGS84"] = coordenadasCompleta;

                        // 12. Telemetría
                        string telemetriaCompleta = "";
                        var palabraTelemetria = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Telemetría"));
                        if (palabraTelemetria != null)
                        {
                            double minX = palabraTelemetria.BoundingBox.Left - 10;
                            double maxX = palabraTelemetria.BoundingBox.Right + 40;
                            double etiquetaY = palabraTelemetria.BoundingBox.Bottom;

                            var palabraAbajo = words
                                .Where(w => w?.Text != null && w.BoundingBox.Left >= minX && w.BoundingBox.Left <= maxX && w.BoundingBox.Bottom < etiquetaY && w.BoundingBox.Bottom >= etiquetaY - 25)
                                .OrderByDescending(w => w.BoundingBox.Bottom)
                                .FirstOrDefault();

                            if (palabraAbajo != null)
                            {
                                telemetriaCompleta = palabraAbajo.Text.Replace("(", "").Replace(")", "").Replace(":", "").Trim();
                            }
                        }
                        dict["Telemetría"] = telemetriaCompleta;

                        // 13. Sistema de Inyección
                        string sistemaInyeccionCompleta = "";
                        var palabraInyeccion = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Inyección"));
                        if (palabraInyeccion != null)
                        {
                            double lineaY = palabraInyeccion.BoundingBox.Bottom;
                            double inicioX = palabraInyeccion.BoundingBox.Right;
                            var palabrasRenglon = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 4 && w.BoundingBox.Left > inicioX)
                                .OrderBy(w => w.BoundingBox.Left)
                                .Take(2);

                            sistemaInyeccionCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Replace("(", "").Replace(")", "").Replace("SI/NO", "").Replace(":", "").Trim();
                        }
                        dict["Sistema de Inyección"] = sistemaInyeccionCompleta;

                        // 14. Colgador
                        string colgadorCompleta = "";
                        var palabraColgador = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Colgador"));
                        if (palabraColgador != null)
                        {
                            double lineaY = palabraColgador.BoundingBox.Bottom;
                            double inicioX = palabraColgador.BoundingBox.Right;
                            var palabrasRenglon = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 4 && w.BoundingBox.Left > inicioX)
                                .OrderBy(w => w.BoundingBox.Left)
                                .Take(2);

                            colgadorCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Replace("(", "").Replace(")", "").Replace("SI/NO", "").Replace(":", "").Trim();
                        }
                        dict["Colgador"] = colgadorCompleta;

                        // 15. Válvula Motora
                        string valvulaMotoraCompleta = "";
                        var palabraMotora = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Motora") && w.BoundingBox.Top > 300 && w.BoundingBox.Top < 600);
                        if (palabraMotora != null)
                        {
                            double lineaY = palabraMotora.BoundingBox.Bottom;
                            double inicioX = palabraMotora.BoundingBox.Right;
                            var palabrasRenglon = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 6 && w.BoundingBox.Left > inicioX && w.BoundingBox.Left < inicioX + 100)
                                .OrderBy(w => w.BoundingBox.Left);

                            valvulaMotoraCompleta = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Replace("(", "").Replace(")", "").Replace("SI/NO", "").Replace(":", "").Trim();
                        }
                        dict["Válvula Motora"] = valvulaMotoraCompleta;

                       


                        // 17. Capacidad válvula motora [psi]
                        string capacidadValvulaMotora = "";
                        var palabraCapacidadVM = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Capacidad") && w.BoundingBox.Top > 350 && w.BoundingBox.Top < 650);
                        if (palabraCapacidadVM != null)
                        {
                            double lineaY = palabraCapacidadVM.BoundingBox.Bottom;
                            double inicioX = palabraCapacidadVM.BoundingBox.Right;
                            var palabrasRenglon = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 6 && w.BoundingBox.Left > inicioX && w.BoundingBox.Left < inicioX + 55)
                                .OrderBy(w => w.BoundingBox.Left);

                            string textoExtraido = string.Join(" ", palabrasRenglon.Select(w => w.Text)).Replace("[psi]", "").Replace("psi", "").Replace(":", "").Trim();
                            if (textoExtraido.Contains("Instrumentación") || textoExtraido.Contains("SI")) textoExtraido = "";
                            capacidadValvulaMotora = textoExtraido;
                        }
                        dict["Capacidad válvula motora [psi]"] = capacidadValvulaMotora;

                        

                      



                        // 20. Marca de Bomba
                        string marcaBombaCompleta = "";
                        var palabraBombaEncontrada = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Bomba"));
                        if (palabraBombaEncontrada != null)
                        {
                            double lineaY = palabraBombaEncontrada.BoundingBox.Bottom;
                            double inicioX = palabraBombaEncontrada.BoundingBox.Right;
                            var palabrasRenglonBomba = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 6 && w.BoundingBox.Left > inicioX && w.BoundingBox.Left < inicioX + 150)
                                .OrderBy(w => w.BoundingBox.Left);

                            marcaBombaCompleta = string.Join(" ", palabrasRenglonBomba.Select(w => w.Text)).Replace("(", "").Replace(")", "").Replace(":", "").Trim();
                        }
                        dict["Marca de bomba"] = marcaBombaCompleta;

                        // 21. Equipo
                        string equipoCompleta = "";
                        var palabraEquipo = words.FirstOrDefault(w => w?.Text != null && (w.Text.Equals("Equipo:", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Equipo", StringComparison.OrdinalIgnoreCase)));
                        if (palabraEquipo != null)
                        {
                            double lineaY = palabraEquipo.BoundingBox.Bottom;
                            double inicioX = palabraEquipo.BoundingBox.Right;
                            var palabrasRenglonEquipo = words
                                .Where(w => w?.Text != null && Math.Abs(w.BoundingBox.Bottom - lineaY) <= 8 && w.BoundingBox.Left > inicioX && w.BoundingBox.Left < inicioX + 290)
                                .OrderBy(w => w.BoundingBox.Left);

                            equipoCompleta = string.Join(" ", palabrasRenglonEquipo.Select(w => w.Text)).Replace(":", "").Trim();
                        }
                        dict["Equipo"] = equipoCompleta;

                        // 22. Presión LDD [psi]
                        string presionLddCompleta = "";
                        var palabraLdd = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("LDD", StringComparison.OrdinalIgnoreCase));
                        if (palabraLdd != null)
                        {
                            double xMin = palabraLdd.BoundingBox.Left - 20;
                            double xMax = palabraLdd.BoundingBox.Right + 40;
                            double yEtiqueta = palabraLdd.BoundingBox.Bottom;

                            var candidato = words
                                .Where(w => w?.Text != null && w.BoundingBox.Left >= xMin && w.BoundingBox.Left <= xMax && w.BoundingBox.Top < yEtiqueta && (yEtiqueta - w.BoundingBox.Bottom) <= 40)
                                .OrderBy(w => yEtiqueta - w.BoundingBox.Bottom)
                                .FirstOrDefault();

                            if (candidato != null && Regex.IsMatch(candidato.Text.Trim(), @"^(\d+(\.\d+)?|N/A|NA)$", RegexOptions.IgnoreCase))
                            {
                                presionLddCompleta = candidato.Text.Trim();
                            }
                        }
                        dict["Presión LDD [psi]"] = presionLddCompleta;

                        // 23. Libraje
                        string librajeCompleto = "";
                        var palabraLibraje = words.FirstOrDefault(w => w?.Text != null && w.Text.Contains("Libraje", StringComparison.OrdinalIgnoreCase));
                        if (palabraLibraje != null)
                        {
                            double yCentroEtiqueta = (palabraLibraje.BoundingBox.Top + palabraLibraje.BoundingBox.Bottom) / 2.0;
                            var palabrasEnRenglon = words.Where(w => w?.Text != null && Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - yCentroEtiqueta) <= 10).OrderBy(w => w.BoundingBox.Left).ToList();

                            if (palabrasEnRenglon.Any())
                            {
                                string textoRenglon = string.Join(" ", palabrasEnRenglon.Select(f => f.Text
                                 .Replace("Árbol:", "").Trim()));
                                var match = Regex.Match(textoRenglon, @"Libraje[:\s]*(.*)", RegexOptions.IgnoreCase);
                                if (match.Success)
                                {
                                    string extraido = match.Groups[1].Value.Trim();
                                    int indexSistema = extraido.IndexOf("Sistema", StringComparison.OrdinalIgnoreCase);
                                    if (indexSistema >= 0) extraido = extraido.Substring(0, indexSistema).Trim();
                                    extraido = Regex.Replace(extraido, @"^Medio(\s+Árbol)?[:\s]*", "", RegexOptions.IgnoreCase).Trim();
                                    librajeCompleto = extraido;
                                }
                            }
                        }
                        dict["Libraje"] = librajeCompleto;

                       

                        // EXTRACCIÓN DINÁMICA DE LOS 24 COMPONENTES REALES DESDE EL PDF
                        string[] listaComponentesNombres = {
                            "1.-Válvula de Sondeo", "2.-Válvula maestra superior", "3.-Válvula maestra inferior",
                            "4.-Válvula lateral izquierda interna del árbol de producción (TP2)", "5.-Válvula lateral izquierda externa del árbol de producción (TP2)",
                            "6.-Cruz de Flujo (Medida Vertical)", "6.-Cruz de Flujo (Medida Horizontal)",
                            "7.-Válvula lateral derecha interna del árbol de producción (TP1)", "8.-Válvula lateral derecha externa del árbol de producción (TP1)",
                            "9.-Brida Adaptadora de Sello (Bonete)", "10.-Válvula lateral izquierda externa del cabezal de producción Sección B (TR2)",
                            "11.-Válvula lateral izquierda interna del cabezal de producción Sección B (TR2)", "12.-Cabezal de producción",
                            "13.-Válvula lateral derecha interna del cabezal de producción Sección B (TR1)", "14.-Válvula lateral derecha externa del cabezal de producción Sección B (TR1)",
                            "15.-Válvula lateral izquierda externa del cabezal de producción Sección A", "16.-Válvula lateral izquierda interna del cabezal de producción Sección A",
                            "17.-Válvula lateral derecha interna del cabezal de producción Sección A", "18.-Válvula lateral derecha externa del cabezal de producción Sección A",
                            "19.-Adaptador de Prueba de Fondo (Cachucha)", "20.-Porta Estrangulador (Izquierdo)", "21.-Porta Estrangulador (Derecho)",
                            "22.-Brida Compañera Lateral Izquierdo del árbol de producción", "23.-Brida Compañera Lateral Derecho del árbol de producción",
                            "24.-Bajante de producción"
                        };

                        // Recorremos cada componente de nuestra lista predefinida (del 1 al 24)
                        foreach (var nombreComponente in listaComponentesNombres)
                        {
                            var datosComponente = new Dictionary<string, string>();
                            datosComponente["Componente"] = nombreComponente;

                            // 1. Identificamos la palabra clave única para buscar el renglón
                            string palabraBusqueda = "";
                            if (nombreComponente.Contains("Vertical"))
                            {
                                palabraBusqueda = "Vertical";
                            }
                            else if (nombreComponente.Contains("Horizontal"))
                            {
                                palabraBusqueda = "Horizontal";
                            }
                            else
                            {
                                palabraBusqueda = nombreComponente.Split('.')[0] + ".-";
                            }

                            // 2. Buscamos el texto ancla en la hoja
                            var palabraClave = words.FirstOrDefault(w => w?.Text != null &&
                                w.Text.Contains(palabraBusqueda, StringComparison.OrdinalIgnoreCase));

                            if (palabraClave != null)
                            {
                                // 3. Trazamos la línea horizontal (Y) del renglón encontrado con tolerancia de 10 píxeles
                                double lineaY = (palabraClave.BoundingBox.Top + palabraClave.BoundingBox.Bottom) / 2.0;

                                // ==========================================
                                // COORDENADAS EXACTAS
                                // ==========================================
                                double xDiametroMin = 230;
                                double xDiametroMax = 290;

                                double xAnilloMin = 305;
                                double xAnilloMax = 340;

                                double xLibrajeMin = 340;
                                double xLibrajeMax = 390;

                                // --- EXTRACCIÓN DE DIÁMETRO (Permite números, fracciones y "N/A" impresos) ---
                                var tokensDiametro = words.Where(w => w?.Text != null &&
                                    Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - lineaY) <= 5 &&
                                    w.BoundingBox.Left >= xDiametroMin && w.BoundingBox.Left <= xDiametroMax &&
                                    !w.Text.Contains(":") &&
                                    !w.Text.Contains("B") && !w.Text.Contains("Sección"))
                                    .OrderBy(w => w.BoundingBox.Left).ToList();

                                datosComponente["Diametro"] = tokensDiametro.Any() ? string.Join(" ", tokensDiametro.Select(w => w.Text.Trim())) : string.Empty;

                                // --- EXTRACCIÓN DE ANILLO (Ya funciona perfecto y captura fielmente el PDF) ---
                                var tokensAnillo = words.Where(w => w.Text != null &&
                                    Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - lineaY) <= 5 &&
                                    w.BoundingBox.Left >= xAnilloMin && w.BoundingBox.Left <= xAnilloMax).OrderBy(w => w.BoundingBox.Left).ToList();

                                string textoAnillo = tokensAnillo.Any() ? string.Join(" ", tokensAnillo.Select(w => w.Text.Trim())) : string.Empty;

                                // Si contiene "acceso" pero NO dice ya "sin acceso", lo cambia a "sin acceso". 
                                // Si ya dice "sin acceso", lo deja exactamente así como viene.
                                if (textoAnillo.Contains("acceso", StringComparison.OrdinalIgnoreCase) &&
                                    !textoAnillo.Contains("sin acceso", StringComparison.OrdinalIgnoreCase))
                                {
                                    textoAnillo = "sin acceso";
                                }

                                datosComponente["Anillo"] = textoAnillo;

                                // --- EXTRACCIÓN DE LIBRAJE (Captura los números de presión o "N/A") ---
                                var tokensLibraje = words.Where(w => w?.Text != null &&
                                    Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - lineaY) <= 5 &&
                                    w.BoundingBox.Left >= xLibrajeMin && w.BoundingBox.Left <= xLibrajeMax)
                                    .OrderBy(w => w.BoundingBox.Left).ToList();

                                datosComponente["Libraje"] = tokensLibraje.Any() ? string.Join(" ", tokensLibraje.Select(w => w.Text.Trim())) : string.Empty;
                            }
                            else
                            {
                                datosComponente["Diametro"] = string.Empty;
                                datosComponente["Anillo"] = string.Empty;
                                datosComponente["Libraje"] = string.Empty;
                            }

                            resultado.Componentes.Add(datosComponente);
                        }

                        // ==========================================
                        // Extraer Nombre del Personal Responsable 
                        // ==========================================
                        string nombreResponsable = "";

                        // Buscamos la etiqueta "Nombre:" o "Nombre" de manera más abierta en la mitad inferior de la página
                        var lblNombre = words.FirstOrDefault(w => w?.Text != null && (w.Text.Equals("Nombre:", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Nombre")) && w.BoundingBox.Top > 50 && w.BoundingBox.Top < 800 && w.BoundingBox.Left < 400);

                        if (lblNombre != null)
                        {
                            double xInicioN = lblNombre.BoundingBox.Right;
                            double yFilaN = (lblNombre.BoundingBox.Top + lblNombre.BoundingBox.Bottom) / 2.0;

                            var tokensNombre = words
                                .Where(w => w?.Text != null && Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - yFilaN) <= 15 && w.BoundingBox.Left > xInicioN && w.BoundingBox.Left < (xInicioN + 150))
                                .OrderBy(w => w.BoundingBox.Left)
                                .Select(w => w.Text.Trim())
                                .ToList();

                            if (tokensNombre.Any())
                            {
                                nombreResponsable = string.Join(" ", tokensNombre) //Esconder palabras
                                    .Replace(":", "")
                                    .Replace("Responsable", "")
                                    .Replace("Levantamiento", "")
                                    .Replace("de Activos", "")
                                    .Replace("Nombre Cargo", "")
                                    .Replace("encargado", "")
                                    .Replace("del área de (Consorcio) Activos Personal", "")
                                    .Replace("de Áctivos", "")

                                    .Replace("del levantamiento", "")
                                    .Replace("del área de (Consorcio) Activos", "")


                                    .Replace("del área (Consorcio)", "")
                                    .Replace("del área de (Consorcio) Áctivos", "")


                                    .Replace(" del área", "")
                                    .Trim();
                            }
                        }

                        dict["Personal responsable"] = nombreResponsable;

                        // ==========================================
                        // Extraer Cargo Responsable 
                        // ==========================================
                        string cargoResponsable = "";

                        // Buscamos la etiqueta "Cargo:" o "Cargo" de manera abierta en la hoja
                        var lblCargo = words.FirstOrDefault(w => w?.Text != null && (w.Text.Equals("Cargo:", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Cargo")) && w.BoundingBox.Top > 10 && w.BoundingBox.Top < 600 && w.BoundingBox.Left < 400);

                        if (lblCargo != null)
                        {
                            double xInicioC = lblCargo.BoundingBox.Right;
                            double yFilaC = (lblCargo.BoundingBox.Top + lblCargo.BoundingBox.Bottom) / 2.0;

                            var tokensCargo = words
                                .Where(w => w?.Text != null && Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - yFilaC) <= 5 && w.BoundingBox.Left > xInicioC && w.BoundingBox.Left < (xInicioC + 150))
                                .OrderBy(w => w.BoundingBox.Left)
                                .Select(w => w.Text.Trim())
                                .ToList();

                            if (tokensCargo.Any())
                            {
                                cargoResponsable = string.Join(" ", tokensCargo)
                                    .Replace(":", "")
                                   

                                    .Trim();
                            }
                        }

                        dict["Cargo responsable"] = cargoResponsable;



                        // ==========================================
                        // Extraer Nombre del Personal Validador 
                        // ==========================================
                        string nombreValidador = "";

                        // Buscamos la etiqueta "Nombre:" exclusivamente en el bloque inferior derecho de firmas
                        var lblNombreValidador = words.FirstOrDefault(w => w?.Text != null && (w.Text.Equals("Nombre:", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Nombre")) && w.BoundingBox.Top > 10 && w.BoundingBox.Top < 600 && w.BoundingBox.Left > 250);

                        if (lblNombreValidador != null)
                        {
                            double xInicioV = lblNombreValidador.BoundingBox.Right;
                            double yFilaV = (lblNombreValidador.BoundingBox.Top + lblNombreValidador.BoundingBox.Bottom) / 2.0;

                            var tokensValidador = words
                                .Where(w => w?.Text != null && Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - yFilaV) <= 15 && w.BoundingBox.Left > xInicioV && w.BoundingBox.Left < (xInicioV + 180))
                                .OrderBy(w => w.BoundingBox.Left)
                                .Select(w => w.Text.Trim())
                                .ToList();

                            if (tokensValidador.Any())
                            {
                                nombreValidador = string.Join(" ", tokensValidador) //Mas palabras que ocultar
                                    .Replace(":", "")
                                    .Replace("que valida", "")

                                    .Replace("Especialista", "")

                                    .Replace("levantamiento", "")
                                    .Replace("Especialista levantamiento", "")
                                    .Replace("Técnico", "")
                                    .Replace("Cargo", "")
                                    .Replace("Tecnico", "")
                                    .Replace(" C ", "")
                                    .Replace(" C", "")
                                    .Replace("C ", "")
                                    .Replace("\"C\"", "")
                                    .Replace("LópezCastellanos", "López Castellanos")
                                    .Replace("LopezCastellanos", "Lopez Castellanos")
                                    .Replace("astellanos", "Castellanos")
                                    .Replace("CCastellanos", "Castellanos")


                                    .Trim();
                            }
                        }

                        dict["Personal validador"] = nombreValidador;


                        // ==========================================
                        // Extraer Cargo Validador
                        // ==========================================
                        string cargoValidador = "";

                        // Buscamos la etiqueta "Cargo:" o "Cargo" exclusivamente en el bloque inferior derecho
                        var lblCargoValidador = words.FirstOrDefault(w => w?.Text != null && (w.Text.Equals("Cargo:", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Cargo")) && w.BoundingBox.Top > 10 && w.BoundingBox.Top < 600 && w.BoundingBox.Left > 250);

                        if (lblCargoValidador != null)
                        {
                            double xInicioCV = lblCargoValidador.BoundingBox.Right;
                            double yFilaCV = (lblCargoValidador.BoundingBox.Top + lblCargoValidador.BoundingBox.Bottom) / 2.0;

                            var tokensCargoValidador = words
                                .Where(w => w?.Text != null && Math.Abs(((w.BoundingBox.Top + w.BoundingBox.Bottom) / 2.0) - yFilaCV) <= 2 && w.BoundingBox.Left > xInicioCV && w.BoundingBox.Left < (xInicioCV + 180))
                                .OrderBy(w => w.BoundingBox.Left)
                                .Select(w => w.Text.Trim())
                                .ToList();

                            if (tokensCargoValidador.Any())
                            {
                                cargoValidador = string.Join(" ", tokensCargoValidador)
                                    .Replace(":", "")
                                    .Replace("Nombre", "")
                                     .Replace("\"C\"", "C")
                                    .Trim();
                            }
                        }

                        dict["Cargo validador"] = cargoValidador;


                        
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("Error al procesar el PDF: " + ex.Message);
            }

            return resultado;
        }
    }
}
