using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Globalization;
using ClosedXML.Excel;

class Program
{
    class FichadaEmpleado
    {
        public DateTime? PrimeraEntrada { get; set; }
        public DateTime? UltimaSalida { get; set; }
    }

    static void Main(string[] args)
    {
        Console.WriteLine("=== SISTEMA DE CONCILIACIÓN V3 (SOPORTE DNI + SIN COLOR) ===");

        // 1. RUTAS
        string rutaCSV = @"C:\Users\Compumar\Downloads\Custom Report_15-DEC-2025.csv";
        string rutaExcel = @"C:\Users\Compumar\Downloads\PARTE.xlsx";

        // 2. COLUMNAS EXCEL
        int colCuilExcel = 2;    // B
        int colEntradaExcel = 4; // D
        int colSalidaExcel = 5;  // E

        // 3. LEER CSV
        var reporteDiario = new Dictionary<string, FichadaEmpleado>();
        DateTime fechaDelReporte = DateTime.MinValue;

        if (!File.Exists(rutaCSV)) { Console.WriteLine("ERROR: No existe el CSV."); return; }

        var lineas = File.ReadAllLines(rutaCSV);
        Console.WriteLine($"Procesando {lineas.Length} líneas del CSV...");

        for (int i = 1; i < lineas.Length; i++)
        {
            var celdas = lineas[i].Split(',');

            if (celdas.Length < 5) continue;

            // Corrección de coma final y limpieza
            string cuilRaw = celdas[celdas.Length - 1];
            if (string.IsNullOrWhiteSpace(cuilRaw) && celdas.Length > 1)
                cuilRaw = celdas[celdas.Length - 2];

            // AQUÍ GUARDAMOS LO QUE VENGA: SEA CUIL (11) O DNI (7-8)
            string documentoClave = cuilRaw.Replace("\"", "").Replace("-", "").Replace(" ", "").Trim();

            // Datos de Fecha y Evento
            string fechaString = celdas[1].Replace("\"", "").Trim();
            string evento = celdas[4].Replace("\"", "").ToUpper();

            if (!DateTime.TryParse(fechaString, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime fechaHora))
                if (!DateTime.TryParse(fechaString, out fechaHora)) continue;

            if (fechaDelReporte == DateTime.MinValue) fechaDelReporte = fechaHora.Date;

            if (!reporteDiario.ContainsKey(documentoClave))
                reporteDiario[documentoClave] = new FichadaEmpleado();

            // Lógica Min/Max
            if (evento.Contains("INGRESO"))
            {
                if (reporteDiario[documentoClave].PrimeraEntrada == null || fechaHora < reporteDiario[documentoClave].PrimeraEntrada)
                    reporteDiario[documentoClave].PrimeraEntrada = fechaHora;
            }
            else if (evento.Contains("SALIDA"))
            {
                if (reporteDiario[documentoClave].UltimaSalida == null || fechaHora > reporteDiario[documentoClave].UltimaSalida)
                    reporteDiario[documentoClave].UltimaSalida = fechaHora;
            }
        }

        Console.WriteLine($"Diccionario cargado con {reporteDiario.Count} personas (mezcla de CUILs y DNIs).");

        // 4. ESCRIBIR EXCEL
        if (!File.Exists(rutaExcel)) { Console.WriteLine("ERROR: No existe el Excel."); return; }

        using (var workbook = new XLWorkbook(rutaExcel))
        {
            string diaBuscado = fechaDelReporte.Day.ToString();
            IXLWorksheet hoja = null;

            foreach (var w in workbook.Worksheets)
            {
                if (w.Name.Trim().StartsWith(diaBuscado + " ") || w.Name.Trim() == diaBuscado)
                {
                    hoja = w;
                    break;
                }
            }

            if (hoja == null) { Console.WriteLine($"ERROR: No hoja para día {diaBuscado}"); return; }

            var ultimaFila = hoja.LastRowUsed().RowNumber();
            int contDirectos = 0;
            int contRescatados = 0;

            for (int r = 2; r <= ultimaFila; r++)
            {
                string cuilExcel = hoja.Cell(r, colCuilExcel).GetValue<string>();
                string cuilLimpio = cuilExcel.Replace("-", "").Replace(" ", "").Trim();

                FichadaEmpleado datosEncontrados = null;

                // A. INTENTO 1: MATCH DIRECTO (CUIL vs CUIL)
                if (reporteDiario.ContainsKey(cuilLimpio))
                {
                    datosEncontrados = reporteDiario[cuilLimpio];
                    contDirectos++;
                }
                // B. INTENTO 2: RESCATE DE DNI (Si falló el directo)
                // Si el CUIL tiene longitud lógica (10 u 11), intentamos extraer el DNI del medio
                else if (cuilLimpio.Length >= 10)
                {
                    // Lógica: Quitamos los primeros 2 (Prefijo) y el último 1 (Verificador)
                    // Ej: 20-16114872-9 -> 16114872
                    try
                    {
                        // Substring(inicio, longitud). Longitud = Total - 3 (2 prefijo + 1 sufijo)
                        string dniExtraido = cuilLimpio.Substring(2, cuilLimpio.Length - 3);

                        if (reporteDiario.ContainsKey(dniExtraido))
                        {
                            datosEncontrados = reporteDiario[dniExtraido];
                            contRescatados++;
                            // Opcional: Escribir en consola para verificar
                            // Console.WriteLine($"[RESCATE] CUIL {cuilLimpio} macheado con DNI {dniExtraido}");
                        }
                    }
                    catch { /* Ignorar errores de substring si el formato es muy raro */ }
                }

                // SI ENCONTRAMOS DATOS (Ya sea por A o por B) -> ESCRIBIMOS
                if (datosEncontrados != null)
                {
                    if (datosEncontrados.PrimeraEntrada.HasValue)
                        hoja.Cell(r, colEntradaExcel).Value = datosEncontrados.PrimeraEntrada.Value.ToString("HH:mm");

                    if (datosEncontrados.UltimaSalida.HasValue)
                        hoja.Cell(r, colSalidaExcel).Value = datosEncontrados.UltimaSalida.Value.ToString("HH:mm");

                    // NOTA: Se eliminó la línea que pintaba de verde (.Style.Fill...)
                }
            }

            workbook.Save();
            Console.WriteLine($"\n¡PROCESO FINALIZADO!");
            Console.WriteLine($"Match Directo (CUIL exacto): {contDirectos}");
            Console.WriteLine($"Match por DNI (Recuperados): {contRescatados}");
            Console.WriteLine($"TOTAL ACTUALIZADOS: {contDirectos + contRescatados}");
        }
    }
}