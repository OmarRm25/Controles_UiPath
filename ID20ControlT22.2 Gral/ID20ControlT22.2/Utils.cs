using System;
using System.Text.RegularExpressions;
using System.Net.Mail;
using System.Data;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
namespace UtilCustom
{
	public class Utils
	{
        // Cómo calcular el lunes de una semana dada
        public static DateTime RangoSemana(int year, int semana)
        {
            // El 4 de enero siempre está en la semana 1 ISO
            var jan4 = new DateTime(year, 1, 4);
            // Encuentra el lunes de esa semana
            int daysOffset = DayOfWeek.Monday - jan4.DayOfWeek;
            var primerLunes = jan4.AddDays(daysOffset);
            // Calcular el lunes de la semana requerida
            var lunesSemana = primerLunes.AddDays((semana - 1) * 7);
 
            return lunesSemana;
        }
        
    public static DataTable ProcesarNomina(DataTable dt, string correoBody)
        {
            // 1. Extraer tipos de nómina y periodos del correo con nombres largos
            var tiposNominaCorreo = new Dictionary<string, string>(); // TipoNomina LARGO -> Periodo
            var matches = Regex.Matches(
                correoBody,
                @"(SINDICATO|CONFIANZA|CONTRATO_NUEVO)\s*\((\d+)\)",
                RegexOptions.IgnoreCase);
            foreach (Match m in matches)
            {
                tiposNominaCorreo[m.Groups[1].Value.ToUpper()] = m.Groups[2].Value;
            }
        
            // 2. Mapeo de abreviaturas a nombres largos
            var abreviaturas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "SIND", "SINDICATO" },
                { "CONF", "CONFIANZA" },
                { "CN", "CONTRATO_NUEVO" },
            };
        
            // 3. Asegurar columnas
            string[] nuevasColumnas = {
                "Fecha Cargo", "Fecha Abono", "Fecha BBVA Abono",
                "Fecha Periodo Inicio", "Fecha Periodo Fin", "PERIODO_CORREO"
            };
            foreach (var col in nuevasColumnas)
            {
                if (!dt.Columns.Contains(col))
                    dt.Columns.Add(col, typeof(string));
            }
            if (!dt.Columns.Contains("Activo"))
                dt.Columns.Add("Activo", typeof(bool));
        
            // 4. Procesar filas usando abreviaturas
            foreach (DataRow row in dt.Rows)
            {
                var abreviado = row["TIPO_NOMINA"].ToString().ToUpper();
                if (abreviaturas.ContainsKey(abreviado) && tiposNominaCorreo.ContainsKey(abreviaturas[abreviado]))
                {
                    string largo = abreviaturas[abreviado];
                    row["Activo"] = true;
                    row["Fecha Cargo"] = ExtraerFecha(correoBody, abreviado, "Fecha Cargo");
                    row["Fecha Abono"] = ExtraerFecha(correoBody, abreviado, "Fecha Abono");
                    row["Fecha BBVA Abono"] = ExtraerFecha(correoBody, abreviado, "Fecha BBVA Abono");
                    row["Fecha Periodo Inicio"] = ExtraerFecha(correoBody, abreviado, "Fecha Periodo Inicio");
                    row["Fecha Periodo Fin"] = ExtraerFecha(correoBody, abreviado, "Fecha Periodo Fin");
                    row["PERIODO_CORREO"] = tiposNominaCorreo[largo];
                }
                else
                {
                    row["Activo"] = false;
                    foreach (var col in nuevasColumnas)
                        row[col] = "";
                }
            }
            return dt;
        }
        
        // Ajustar ExtraerFecha para abreviatura
        private static string ExtraerFecha(string cuerpo, string tipoAbreviado, string campo)
        {
            string clave = tipoAbreviado switch
            {
                "SIND" => "SIND",
                "CONF" => "CONF",
                "CN" => "CN",
                _ => ""
            };
            if (string.IsNullOrEmpty(clave)) return "";
        
            string patron = $"{campo}\\s{clave}:\\s*([\\d\\.]+)";
            var match = Regex.Match(cuerpo, patron, RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value : "";
        }
    }
}