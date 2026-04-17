
using System;
using System.Data;
using System;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;
using System.Linq;


namespace UtilCustom
{
	public class Utils
	{   
        
         /// <summary>
        /// Copia el contenido de un DataTable al portapapeles en formato texto (tabulado).
        /// Retorna true si la operación fue exitosa, false en caso de error.
        /// </summary>
        /// <param name="dt">El DataTable de entrada</param>
        /// <returns>True si se copió exitosamente, false si hubo error</returns>
        public static bool CopyDataTableToClipboard(DataTable dt)
        {
            if (dt == null) return false;
            try
            {
                StringBuilder sb = new StringBuilder();
    
                // Encabezados
                for (int i = 0; i < dt.Columns.Count; i++)
                {
                    sb.Append(dt.Columns[i].ColumnName);
                    if (i < dt.Columns.Count - 1)
                        sb.Append('\t');
                }
                sb.AppendLine();
    
                // Filas
                foreach (DataRow row in dt.Rows)
                {
                    for (int i = 0; i < dt.Columns.Count; i++)
                    {
                        sb.Append(row[i]?.ToString());
                        if (i < dt.Columns.Count - 1)
                            sb.Append('\t');
                    }
                    sb.AppendLine();
                }
    
                Clipboard.SetText(sb.ToString());
                return true;
            }
            catch
            {
                return false;
            }
        }
        public static DataTable HomologarDataTable(DataTable inputTable)
        {
            if (inputTable == null || inputTable.Rows.Count < 2)
                throw new ArgumentException("La tabla no tiene suficientes registros para homologar.");
    
            // 1. Omitir el primer registro (índice 0)
            // 2. Obtener la cabecera del segundo registro (índice 1)
            string headerRow = inputTable.Rows[1]["Column1"].ToString();
            string[] headers = headerRow.Split('\t', StringSplitOptions.RemoveEmptyEntries);
    
            // Crear el DataTable de salida con las columnas de la cabecera
            DataTable homologado = new DataTable();
            foreach (var column in headers)
            {
                homologado.Columns.Add(column.Trim());
            }
    
            // 3. Procesar los registros de datos (a partir del índice 2)
            for (int i = 2; i < inputTable.Rows.Count; i++)
            {
                string rowString = inputTable.Rows[i]["Column1"].ToString();
                string[] rowValues = rowString.Split('\t', StringSplitOptions.None);
    
                // Saltar los elementos vacíos al inicio si existen
                int offset = rowValues.Length - headers.Length;
                if (offset > 0)
                {
                    rowValues = rowValues[offset..];
                }
    
                DataRow newRow = homologado.NewRow();
                for (int j = 0; j < headers.Length && j < rowValues.Length; j++)
                {
                    newRow[j] = rowValues[j].Trim();
                }
                homologado.Rows.Add(newRow);
            }
            var replacements = new Dictionary<string, string>
            {
                { "Env�o", "Envío" },
                { "Informaci�n", "Información" }
                // Agrega más reemplazos si lo necesitas
            };
            return CleanDataTable(homologado,replacements);
        }
        
            /// <summary>
            /// Corrige caracteres erróneos en nombres de columnas y celdas de un DataTable.
            /// </summary>
            /// <param name="dt">El DataTable a limpiar.</param>
            /// <param name="replacements">Diccionario de reemplazos (clave: incorrecto, valor: correcto).</param>
            /// <returns>El DataTable corregido.</returns>
            public static DataTable CleanDataTable(DataTable dt, Dictionary<string, string> replacements)
            {
                // Renombrar columnas
                foreach (DataColumn col in dt.Columns)
                {
                    string newColName = col.ColumnName;
                    foreach (var kvp in replacements)
                    {
                        if (newColName.Contains(kvp.Key))
                            newColName = newColName.Replace(kvp.Key, kvp.Value);
                    }
                    col.ColumnName = newColName;
                }
        
                // Corregir celdas
                foreach (DataRow row in dt.Rows)
                {
                    foreach (DataColumn col in dt.Columns)
                    {
                        if (row[col] != DBNull.Value && row[col] is string)
                        {
                            string cellValue = (string)row[col];
                            foreach (var kvp in replacements)
                            {
                                if (cellValue.Contains(kvp.Key))
                                    cellValue = cellValue.Replace(kvp.Key, kvp.Value);
                            }
                            row[col] = cellValue;
                        }
                    }
                }
                return dt;
            }
            
            /// <summary>
            /// Filtra el DataTable para dejar solo las columnas y filas requeridas.
            /// </summary>
            /// <param name="originalTable">DataTable de entrada</param>
            /// <returns>Un nuevo DataTable filtrado</returns>
            public static DataTable FiltrarContenidoSap(DataTable originalTable)
            {
                // Crear nuevo DataTable con las columnas requeridas
                DataTable filteredTable = new DataTable();
                filteredTable.Columns.Add("Material", typeof(string));
                filteredTable.Columns.Add("Fecha de Envío", typeof(string));
                filteredTable.Columns.Add("Observaciones", typeof(string));
            
                // Calcular el mes y año anterior al actual
                DateTime now = DateTime.Now;
                int mesAnterior = now.Month -1;
                int anio = now.Year;
                if (mesAnterior == 0)
                {
                    mesAnterior = 12;
                    anio -= 1;
                }
            
                // Filtrar filas y agregar a la nueva tabla
                foreach (DataRow row in originalTable.Rows)
                {
                    string infoDistribuida = row["Información Distribuida"]?.ToString();
                    string fechaEnvioStr = row["Fecha de Envío"]?.ToString();
            
                    // Validar "Información Distribuida"
                    if (infoDistribuida == "Maestro Material")
                    {
                        // Validar "Fecha de Envío" (mes y año)
                        if (DateTime.TryParseExact(fechaEnvioStr, "dd.MM.yyyy", null, System.Globalization.DateTimeStyles.None, out DateTime fechaEnvio))
                        {
                            if (fechaEnvio.Month == mesAnterior && fechaEnvio.Year == anio)
                            {
                                DataRow newRow = filteredTable.NewRow();
                                newRow["Material"] = row["Material"];
                                newRow["Fecha de Envío"] = fechaEnvioStr;
                                newRow["Observaciones"] = row["Observaciones"];
                                filteredTable.Rows.Add(newRow);
                            }
                        }
                    }
                }
                if(filteredTable.Rows.Count > 0){
                    return AgruparPorMaterial(filteredTable);
                }else{
                    return filteredTable;
                }
            }
            
            public static DataTable AgruparPorMaterial(DataTable tableFiltrado)
            {
                DataTable groupedTable = tableFiltrado.Clone(); // Copia la estructura (columnas)
            
                var materialesAgrupados = tableFiltrado.AsEnumerable().GroupBy(row => row.Field<string>("Material"));
            
                foreach (var grupo in materialesAgrupados)
                {
                    // Puedes cambiar esta lógica si prefieres sumar, contar, etc.
                    DataRow primeraFila = grupo.First();
                    groupedTable.ImportRow(primeraFila);
                }
            
                return groupedTable;
            }
            
            public static string VerificarConciliacionMaterial(DataTable tableAgrupado, string material)
            {
                // Busca si existe alguna fila donde el campo "Material" sea igual al string recibido.
                bool existe = tableAgrupado.AsEnumerable()
                                           .Any(row => row.Field<string>("Material") == material);
            
                if (existe)
                    return null;
                else
                    return $"No se encontró el material: {material}";
            }
	}
}