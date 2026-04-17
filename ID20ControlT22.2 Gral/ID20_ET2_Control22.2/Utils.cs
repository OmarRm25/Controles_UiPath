using System;
using System.Data;
using System.Text;

namespace ID20_ET2
{
    public class Utils
    {

        // Retorna el lunes y domingo de la semana ISO dada
        public static Tuple<DateTime, DateTime> RangoSemana(string yearStr, string semanaStr)
        {
            int year = int.Parse(yearStr);
            int semana = int.Parse(semanaStr);

            if (semana < 1 || semana > 53)
            {
                throw new ArgumentOutOfRangeException("Semana " + semana + " fuera de rango.");
            }

            var jan4 = new DateTime(year, 1, 4);
            int daysOffset = DayOfWeek.Monday - jan4.DayOfWeek;
            var primerLunes = jan4.AddDays(daysOffset);

            var lunesSemana = primerLunes.AddDays((semana - 1) * 7);
            var domingoSemana = lunesSemana.AddDays(6);

            return Tuple.Create(lunesSemana, domingoSemana);
        }

        // Devuelve el rango de fechas de una quincena
        public static Tuple<DateTime, DateTime> RangoQuincena(string quincenaStr, string yearStr)
        {
            int quincena = int.Parse(quincenaStr);
            int year = int.Parse(yearStr);

            if (quincena < 1 || quincena > 24)
            {
                throw new ArgumentOutOfRangeException("Quincena " + quincena + " fuera de rango.");
            }

            int mes = (int)Math.Ceiling(quincena / 2.0);
            bool esImpar = quincena % 2 != 0;
            DateTime inicio, fin;

            if (esImpar)
            {
                inicio = new DateTime(year, mes, 1);
                fin = new DateTime(year, mes, 15);
            }
            else
            {
                inicio = new DateTime(year, mes, 16);
                fin = new DateTime(year, mes, DateTime.DaysInMonth(year, mes));
            }
            return Tuple.Create(inicio, fin);
        }

        // Retorna solo los valores de una columna específica, SIN encabezado, con salto de línea por fila
        public static string DTColumnToString(DataTable dt, string columnName)
        {
            if (dt == null || dt.Columns.Count == 0 || !dt.Columns.Contains(columnName)) return string.Empty;
            if (!dt.Columns.Contains("Activo")) return string.Empty;

            StringBuilder sb = new StringBuilder();

            foreach (DataRow row in dt.Rows)
            {
                if (Convert.ToBoolean(row["Activo"]?.ToString()))
                {
                    sb.AppendLine(row[columnName]?.ToString() ?? "");   
                }
            }

            return sb.ToString();
        }

        // Retorna los valores de una columna, separados por saltos de línea, usando como filas los elementos separados por un delimitador
        public static string DTColumnToString(DataTable dt, string columnName, char separator = ',')
        {
            if (dt == null || dt.Columns.Count == 0 || !dt.Columns.Contains(columnName)) return string.Empty;
            if (!dt.Columns.Contains("Activo")) return string.Empty;

            StringBuilder sb = new StringBuilder();

            foreach (DataRow row in dt.Rows)
            {
                if (Convert.ToBoolean(row["Activo"]?.ToString()))
                {
                    var value = row[columnName]?.ToString() ?? "";
                    if (!string.IsNullOrWhiteSpace(value))
                    {
                        // Divide los valores por el separador y agrega cada uno como una fila
                        foreach (var part in value.Split(new[] { separator }, StringSplitOptions.RemoveEmptyEntries))
                        {
                            sb.AppendLine(part.Trim());
                        }
                    }
                }
            }

            return sb.ToString();
        }
        
        // Retorna solo los valores de una columna específica, SIN encabezado, con salto de línea por fila
        public static string DTColumnToStringSPOOL(DataTable dt, string columnName)
        {
            if (dt == null || dt.Columns.Count == 0 || !dt.Columns.Contains(columnName)) return string.Empty;

            StringBuilder sb = new StringBuilder();

            foreach (DataRow row in dt.Rows)
            {
                sb.AppendLine(row[columnName]?.ToString().PadLeft(10, Convert.ToChar("0")) ?? "");   
            }

            return sb.ToString();
        }

    }
}