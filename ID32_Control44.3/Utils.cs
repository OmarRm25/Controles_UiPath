using System;
using System.Data;
using System.Text;

namespace UtilCustom
{
	public class Utils
	{
      public static DataTable ProcesarLineasTexto(string texto)
      {
         DataTable dt = new DataTable();
         dt.Columns.Add("Descripcion", typeof(string));
         dt.Columns.Add("Valor", typeof(string));
         
         if (string.IsNullOrWhiteSpace(texto))
            return dt;
         
         var lineas = texto.Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries);
         
         foreach (var l in lineas)
         {
            string linea = l.Trim();
            if (string.IsNullOrWhiteSpace(linea)) continue;
            
            int idx = linea.LastIndexOf(' ');
            if (idx != -1 && idx < linea.Length - 1)
            {
               string descripcion = linea.Substring(0, idx).Trim();
               string valor = linea.Substring(idx + 1).Trim();
               if (valor.EndsWith("-"))
                   valor = "-" + valor.Substring(0, valor.Length - 1);
            
               dt.Rows.Add(descripcion, valor);
            }
            else
            {
               dt.Rows.Add(linea, "");
            }
         }
         return dt;
      }
      
      public static string DataTableToPlainText(DataTable dt)
      {
         if (dt == null || dt.Columns.Count == 0) return "";

         StringBuilder sb = new StringBuilder();
         
         string encabezado = "Saldo Banco (Ultimo Extracto Bancario) " + dt.Columns[dt.Columns.Count - 1].ColumnName;
         sb.Append(encabezado);
         sb.Append("|");
         
         foreach (DataRow row in dt.Rows)
         {
            var campos = new string[dt.Columns.Count];
            for (int i = 0; i < dt.Columns.Count; i++)
              campos[i] = row[i].ToString();
            sb.Append(string.Join(" ", campos));
            sb.Append("|");
         }
         
         return sb.ToString();
      }
      
	}
}