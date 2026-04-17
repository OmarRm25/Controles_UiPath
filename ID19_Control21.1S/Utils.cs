using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.IO;
using System.Text;
using System.Globalization;

namespace UtilCustom
{
	public class Utils
	{
        
        public static DataTable ParsePayrollFile(string filePath)
        {
            // Lee el archivo como UTF-8
            string fileContent = File.ReadAllText(filePath, Encoding.GetEncoding("ISO-8859-1"));
    
            // Filtra líneas útiles: que tengan "|" y no sean separadores
            var lines = fileContent
                .Split(new[] { Environment.NewLine }, StringSplitOptions.RemoveEmptyEntries)
                .Where(l => !string.IsNullOrWhiteSpace(l) && l.Contains("|") && !l.Trim().StartsWith("-"))
                .ToArray();
    
            if (lines.Length < 2)
                throw new Exception("El contenido no tiene suficientes líneas de datos.");
    
            // Extrae encabezados (ignorando la primera y última columna)
            var headers = lines[0].Split('|')
                .Skip(1)
                .TakeWhile((h, i) => i < lines[0].Split('|').Length - 2)
                .Select(h => h.Trim())
                .ToArray();
    
            // Crea el DataTable
            var dt = new DataTable();
            foreach (var col in headers)
                dt.Columns.Add(col);
    
            // Agrega cada fila de datos (ignorando primer y último campo)
            foreach (var line in lines.Skip(1))
            {
                var fields = line.Split('|').Skip(1).Take(headers.Length).Select(f => f.Trim()).ToArray();
                dt.Rows.Add(fields);
            }
            return dt;
        }
        
        public static string BuscarFechaContab(DataTable dt, string fechaObjetivo)
        {
           DateTime objetivo = DateTime.ParseExact(fechaObjetivo, "dd.MM.yyyy", CultureInfo.InvariantCulture);
   
           // Convertir las fechas de la columna "Fe.contab." a DateTime (ignorar vacías, nulas, etc.)
           var fechas = dt.AsEnumerable()
               .Select(row => row.Field<string>("Fe.contab."))
               .Where(val => !string.IsNullOrWhiteSpace(val))
               .Select(val => DateTime.ParseExact(val, "dd.MM.yyyy", CultureInfo.InvariantCulture))
               .ToList();
   
           // Buscar la fecha exacta
            
           if (fechas.Contains(objetivo))
               return objetivo.ToString("dd.MM.yyyy");
   
           
            // Filtrar por mismo mes y año, y mayor a la buscada
            var mayoresMismoMes = fechas
                .Where(f => f.Year == objetivo.Year && f.Month == objetivo.Month && f > objetivo)
                .ToList();

            if (mayoresMismoMes.Count > 0)
            {
            // Tomar la fecha más cercana hacia arriba
            DateTime fechaProxima = mayoresMismoMes.Min();
            return fechaProxima.ToString("dd.MM.yyyy");
            }

           // Filtrar por mismo mes y año, y menor a la buscada
          /* var menoresMismoMes = fechas
               .Where(f => f.Year == objetivo.Year && f.Month == objetivo.Month && f < objetivo)
               .ToList();
   
           if (menoresMismoMes.Count > 0)
           {
               // Tomar la fecha más cercana hacia abajo
               DateTime fechaProxima = menoresMismoMes.Max();
               return fechaProxima.ToString("dd.MM.yyyy");
           }*/
   
           // Si no hay ninguna, puedes devolver vacío, la original, o lo que requieras
           return "";
        }
        
        public static DataTable FiltrarPorFecha(DataTable dt, string fechaEncontrada)
         {
            // Crear una copia de la estructura del DataTable original
            DataTable dtFiltrado = dt.Clone();
            
            foreach (DataRow row in dt.Rows)
            {
              // Compara la columna "Fe.contab." con la fecha encontrada (exacto)
              if (row.Field<string>("Fe.contab.") == fechaEncontrada)
              {
                  dtFiltrado.ImportRow(row);
              }
            }
            return dtFiltrado;
         }
        
	}
}