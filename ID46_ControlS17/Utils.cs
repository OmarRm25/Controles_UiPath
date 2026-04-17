using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.IO;
using System.Text;
using System.Globalization;
using System.Collections.Generic;

namespace UtilCustom
{
	public class Utils
	{
      public static bool CopiarPortapapeles(DataTable dt)
      {
         if (dt == null || !dt.Columns.Contains("CC-NOMINAS")) return false;
      
         var valores = dt.AsEnumerable()
                         .Select(row => row.Field<string>("CC-NOMINAS"))
                         .Where(val => !string.IsNullOrEmpty(val));
      
         string texto = string.Join(Environment.NewLine, valores);
      
         bool copiado = false;
         var thread = new System.Threading.Thread(() => {
             try
             {
                 Clipboard.SetText(texto);
                 copiado = true;
             }
             catch
             {
                 copiado = false;
             }
         });
         thread.SetApartmentState(System.Threading.ApartmentState.STA);
         thread.Start();
         thread.Join();
      
         return copiado;
      }
        
      public static DataTable ParsePayrollFile(string filePath1, string filePath2)
      {
         // Función interna para procesar un archivo y devolver líneas útiles
         string[] GetUsefulLines(string path)
         {
            string fileContent = File.ReadAllText(path, Encoding.GetEncoding("ISO-8859-1"));
            return fileContent
               .Split(new[] { Environment.NewLine }, StringSplitOptions.RemoveEmptyEntries)
               .Where(l => !string.IsNullOrWhiteSpace(l) && l.Contains("|") && !l.Trim().StartsWith("-"))
               .ToArray();
         }
      
         // Procesa el primer archivo
         var lines1 = GetUsefulLines(filePath1);
         if (lines1.Length < 2)
            throw new Exception("El primer archivo no tiene suficientes líneas de datos.");
      
         // Extrae encabezados del primer archivo
         var rawHeaders = lines1[0].Split('|')
            .Skip(1)
            .TakeWhile((h, i) => i < lines1[0].Split('|').Length - 2)
            .Select(h => h.Trim())
            .ToArray();
      
         // Corrige encabezados duplicados
         var headers = new List<string>();
         var headerCount = new Dictionary<string, int>();
         foreach (var h in rawHeaders)
         {
            var headerName = h;
            if (headers.Contains(headerName))
            {
               if (!headerCount.ContainsKey(headerName))
                  headerCount[headerName] = 1;
                  headerCount[headerName]++;
                  headerName = $"{headerName}{headerCount[headerName]}";
            }
            headers.Add(headerName);
         }
      
         // Crea el DataTable con encabezados
         var dt = new DataTable();
         foreach (var col in headers)
            dt.Columns.Add(col);
      
         // Agrega filas del primer archivo
         foreach (var line in lines1.Skip(1))
         {
            var fields = line.Split('|').Skip(1).Take(headers.Count).Select(f => f.Trim()).ToArray();
            dt.Rows.Add(fields);
         }
      
         // Procesa el segundo archivo y agrega las filas al DataTable (omitiendo encabezado)
         var lines2 = GetUsefulLines(filePath2);
         if (lines2.Length < 2)
            throw new Exception("El segundo archivo no tiene suficientes líneas de datos.");
      
         foreach (var line in lines2.Skip(1)) // Omitir encabezado
         {
            var fields = line.Split('|').Skip(1).Take(headers.Count).Select(f => f.Trim()).ToArray();
            dt.Rows.Add(fields);
         }
      
         return dt;
      }
        
      /// <summary>
      /// Genera un DataTable con el total de importes agrupados por CC-n. y Texto expl.CC-n�mina
      /// </summary>
      /// <param name="dtOriginal">DataTable original con los datos</param>
      /// <returns>DataTable con columnas: CC-n., Texto expl.CC-nómina, Total Importe</returns>
      public static DataTable GetTotalsByConcept(DataTable dtOriginal)
      {
          // Crear DataTable de resumen
          DataTable dtResumen = new DataTable();
          dtResumen.Columns.Add("Período En", typeof(string));
          dtResumen.Columns.Add("CC-n.", typeof(string));
          dtResumen.Columns.Add("Texto expl.CC-nómina", typeof(string));
          dtResumen.Columns.Add("Total Importe", typeof(decimal));
          // Agrupar y sumar
          var query = dtOriginal.AsEnumerable()
              .GroupBy(row => new
              {
                  Periodo = row.Field<string>("Período En"),
                  CC = row.Field<string>("CC-n."),
                  Concepto = row.Field<string>("Texto expl.CC-nómina")
              })
              .Select(g =>
              {
                  // Suma de importes usando formato adaptado
                  decimal suma = g.Sum(r =>
                  {
                      var val = r.Field<string>("Importe");
                      decimal d;
                      if (!string.IsNullOrWhiteSpace(val))
                      {
                          int idxPunto = val.IndexOf('.');
                          int idxComa = val.IndexOf(',');
                          if (idxPunto != -1 && idxComa != -1)
                          {
                              if (idxPunto < idxComa)
                              {
                                  // Europeo: punto primero, luego coma ("55.236,15")
                                  val = val.Replace(".", "");
                                  val = val.Replace(",", ".");
                              }
                              else if (idxComa < idxPunto)
                              {
                                  // Americano: coma primero, luego punto ("55,236.15")
                                  val = val.Replace(",", "");
                                  // Punto ya es separador decimal
                              }
                          }
                          else if (idxComa != -1)
                          {
                              // Solo coma (puede ser decimal)
                              val = val.Replace(",", ".");
                          }
                          // Si solo tiene punto como separador decimal, no hay que modificar
                          if (decimal.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                              return d;
                      }
                      return 0;
                  });
                  return new
                  {
                      Periodo = g.Key.Periodo,
                      CC = g.Key.CC,
                      Concepto = g.Key.Concepto,
                      Total = suma
                  };
              });
          // Agrega filas al DataTable resumen
          foreach (var item in query)
          {
              dtResumen.Rows.Add(item.Periodo, item.CC, item.Concepto, item.Total);
          }
          return dtResumen;
      }
      
        
      public static string GetColLetter(int colIndex)
      {
         colIndex++; // Convertir de base 0 a base 1
         string colLetter = "";
         while (colIndex > 0)
         {
            int modulo = (colIndex - 1) % 26;
            colLetter = Convert.ToChar(65 + modulo) + colLetter;
            colIndex = (colIndex - modulo) / 26;
         }
         return colLetter;
      }
	}
}