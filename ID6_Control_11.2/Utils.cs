using System;
using System.Text.RegularExpressions;
using System.Net.Mail;
using System.Data;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace UtilCustom
{
	public class Utils
	{
            /// <summary>
            /// Agrupa los registros del DataTable por el campo "Referencia" y suma los valores del campo "Impte.moneda local".
            /// Retorna también el campo "Nº doc." como entero. Omite los registros cuyo campo "Referencia" es null.
            /// </summary>
            /// <param name="dt">DataTable de entrada.</param>
            /// <returns>DataTable agrupado por "Referencia", suma de "Impte.moneda local" y "Nº doc." como entero.</returns>
            public static DataTable AgruparYSumarPorReferencia(DataTable dt)
            {
                // Crear el DataTable resultado con columnas correspondientes
                DataTable resultado = new DataTable();
                resultado.Columns.Add("Referencia", typeof(string));
                resultado.Columns.Add("Nº doc.", typeof(long));
                resultado.Columns.Add("Suma Impte.moneda local", typeof(decimal));
        
                // Filtrar filas donde Referencia es null o vacía
                var filasValidas = dt.AsEnumerable()
                    .Where(row => !row.IsNull("Referencia") && !string.IsNullOrWhiteSpace(row.Field<string>("Referencia")));
        
                // Agrupar por Referencia
                var agrupado = filasValidas
                    .GroupBy(row => new {
                        Referencia = row.Field<string>("Referencia"),
                        NumeroDoc = row.Field<string>("Nº doc.")
                    })
                    .Select(grupo =>
                    {
                        // Convertir Nº doc. a long
                        long numeroDoc = 0;
                        var numeroDocStr = grupo.Key.NumeroDoc;
                        if (!string.IsNullOrWhiteSpace(numeroDocStr))
                        {
                            // Si viene en notación científica tipo "4.01E+11", intenta parseo
                            if (double.TryParse(numeroDocStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double d))
                            {
                                numeroDoc = Convert.ToInt64(d);
                            }
                            else
                            {
                                // Si ya es numérico en string
                                long.TryParse(numeroDocStr, out numeroDoc);
                            }
                        }
        
                        // Sumar considerando formato de número con coma como miles y punto como decimal
                        decimal suma = 0;
                        foreach (var r in grupo)
                        {
                            var valorString = r["Impte.moneda local"]?.ToString();
                            if (!string.IsNullOrWhiteSpace(valorString))
                            {
                                // Quitar comas de miles y cambiar punto decimal si es necesario
                                if (decimal.TryParse(
                                        valorString.Replace(",", "").Replace(" ", ""), 
                                        NumberStyles.Any, 
                                        CultureInfo.InvariantCulture, 
                                        out decimal valor))
                                {
                                    suma += valor;
                                }
                                else if (decimal.TryParse(
                                        valorString.Replace(".", "").Replace(",", "."),
                                        NumberStyles.Any,
                                        CultureInfo.InvariantCulture,
                                        out valor))
                                {
                                    suma += valor;
                                }
                                // Si no se puede convertir, se ignora el valor
                            }
                        }
                        return new
                        {
                            Referencia = grupo.Key.Referencia,
                            NumeroDoc = numeroDoc,
                            Suma = suma
                        };
                    });
        
                // Agregar los resultados al DataTable de salida
                foreach (var item in agrupado)
                {
                    resultado.Rows.Add(item.Referencia, item.NumeroDoc, item.Suma);
                }
        
                return resultado;
            }
        public static string Subtract(int value, String _original)
		{
			// Extraer el prefijo (letras)
			string prefix = Regex.Match(_original, @"[A-Za-z]+").Value;
			// Extraer la parte numérica
			string numberPart = Regex.Match(_original, @"\d+").Value;

			// Validar que la parte numérica exista
			if (string.IsNullOrEmpty(numberPart))
				throw new ArgumentException("La cadena no contiene una parte numérica.");

			// Restar el valor y devolver el resultado
			int newNumber = int.Parse(numberPart) - value;
			if (newNumber < 0)
				throw new ArgumentException("El resultado de la resta es negativo.");

			return prefix + newNumber;
		}

        public static string QuitarExtensionXls(string nombreArchivo)
        {
            if (string.IsNullOrEmpty(nombreArchivo))
                return nombreArchivo;
        
            if (nombreArchivo.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                return nombreArchivo.Substring(0, nombreArchivo.Length - 4);
            
            return nombreArchivo;
        }        

        public static Dictionary<string, DataTable> GroupDataTableByMonth(DataTable sourceTable)
        {
            // Dictionary to store the grouped DataTables
            Dictionary<string, DataTable> groupedTables = new Dictionary<string, DataTable>();
            
            // Create a copy of the source table structure
            DataTable templateTable = sourceTable.Clone();
            
            // Group the rows by month
            var groups = sourceTable.AsEnumerable()
                .GroupBy(row => {
                    string fechaStr = row.Field<string>("FECHA");
                    DateTime date;
    
                    // Intentar varios formatos de fecha
                    string[] formats = { "MM/dd/yyyy", "M/d/yyyy", "MM/d/yyyy", "M/dd/yyyy" };
                    if (!DateTime.TryParseExact(fechaStr, 
                        formats, 
                        CultureInfo.InvariantCulture, 
                        DateTimeStyles.None, 
                        out date))
                    {
                        throw new FormatException($"La fecha '{fechaStr}' no tiene un formato válido. " +
                            "Los formatos aceptados son: MM/dd/yyyy, M/d/yyyy, MM/d/yyyy, M/dd/yyyy");
                    }
    
                    // Return the month number as string without leading zero
                    return date.Month.ToString();
                });
                
            // Process each group
            foreach (var group in groups)
            {
                // Create a new DataTable for this month
                DataTable monthTable = templateTable.Clone();
                
                // Add all rows for this month to the new table
                foreach (DataRow row in group)
                {
                    monthTable.ImportRow(row);
                }
                
                // Add the table to the dictionary with the month number as key
                groupedTables.Add(group.Key, monthTable);
            }
            
            return groupedTables;
        }
        public static string ConvertirFecha(string fecha)
        {
            string[] formatos = { "M/d/yyyy", "MM/dd/yyyy", "M/dd/yyyy", "MM/d/yyyy" };
            DateTime fechaConvertida = DateTime.ParseExact(fecha, formatos, CultureInfo.InvariantCulture, DateTimeStyles.None);
            return fechaConvertida.ToString("dd.MM.yyyy");
        }
        
        public static string AddToAlphanumeric(string input, int valueToAdd)
        {
            // Validar que el input no sea nulo o vacío
            if (string.IsNullOrEmpty(input))
                throw new ArgumentException("El input no puede ser nulo o vacío.");
        
            // Extraer el prefijo (letras) usando expresión regular
            string prefix = Regex.Match(input, @"[A-Za-z]+").Value;
            
            // Extraer la parte numérica usando expresión regular
            string numberPart = Regex.Match(input, @"\d+").Value;
        
            // Validar que la parte numérica exista
            if (string.IsNullOrEmpty(numberPart))
                throw new ArgumentException("La cadena debe contener una parte numérica.");
        
            // Convertir la parte numérica a entero y sumar el valor
            int newNumber = int.Parse(numberPart) + valueToAdd;
        
            // Retornar el prefijo concatenado con el nuevo número
            return prefix + newNumber;
        }
        
        public static string GetNumericPart(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;
    
            var match = Regex.Match(input, @"\d+");
            return match.Success ? match.Value : string.Empty;
        }
        
        public static string GetNameFileImail(AttachmentCollection imail, string txt_contain)
        {   
            var cadena = string.Empty;
            foreach (Attachment adjunto in imail)
            {
                if(adjunto.Name.Contains(txt_contain))
                {
                    cadena = adjunto.Name;
                }
            }
            return cadena;
        }
        
        public static string FormaterNumberDoc(string input)
        {
            // Validar que el input no sea nulo o vacío
            if (string.IsNullOrEmpty(input))
                throw new ArgumentException("El input no puede ser nulo o vacío.");
        
            // Dividir el string por el separador "/"
            string[] parts = input.Split('/');
            
            // Validar que tengamos exactamente dos partes
            if (parts.Length != 2)
                throw new ArgumentException("El formato debe ser 'numero/numero'.");
        
            // Obtener las partes
            string firstPart = parts[0];
            string secondPart = parts[1];
        
            // Validar que ambas partes sean números
            if (!int.TryParse(firstPart, out _) || !int.TryParse(secondPart, out _))
                throw new ArgumentException("Ambas partes deben ser números.");
        
            // Dar formato a la segunda parte (padding con ceros hasta 9 dígitos)
            string formattedSecondPart = secondPart.PadLeft(8, '0');
        
            // Concatenar las partes
            return firstPart + formattedSecondPart;
        }
        
        public static Dictionary<string, DataTable> GroupDataTablesByAccount(string agrupador, DataTable dtInput)
        {
            // Crear el diccionario para almacenar los DataTables por cuenta
            var dataTables = new Dictionary<string, DataTable>();
    
            try
            {
                // Obtener las cuentas únicas
                var uniqueAccounts = dtInput.AsEnumerable()
                                          .Select(row => row.Field<string>(agrupador))
                                          .Distinct();
    
                // Para cada cuenta única, crear un DataTable
                foreach (var account in uniqueAccounts)
                {
                    // Crear nuevo DataTable con la misma estructura que el original
                    var newDt = dtInput.Clone();
                    
                    // Filtrar las filas para esta cuenta y copiarlas al nuevo DataTable
                    var rows = dtInput.AsEnumerable().Where(row => row.Field<string>(agrupador) == account);
                    foreach (var row in rows)
                    {
                        newDt.ImportRow(row);
                    }
                    
                    // Agregar el DataTable al Dictionary
                    dataTables.Add(account, newDt);
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Error al agrupar DataTable por cuenta: {ex.Message}", ex);
            }
    
            return dataTables;
        }
        
        public static string RemoveTrailingDash(string input)
        {
            if (string.IsNullOrEmpty(input))
                return input;
            // Quita el guion medio solo si está al final
            return input.EndsWith("-") ? input.Substring(0, input.Length - 1) : input;
        }
        public static string OnlyNumeroCuenta(string entrada)
        {   
            Console.WriteLine(entrada.Where(char.IsDigit).ToArray());
            return new string(entrada.Where(char.IsDigit).ToArray());
        }
        public static DataTable RemoveEmptyRows(DataTable inputTable)
        {
            // Crear una copia de la estructura
            DataTable resultTable = inputTable.Clone();
    
            foreach (DataRow row in inputTable.Rows)
            {
                bool isEmpty = true;
                foreach (var item in row.ItemArray)
                {
                    // Si encuentra algún valor NO nulo y NO vacío, la fila no está vacía
                    if (item != null && !string.IsNullOrWhiteSpace(item.ToString()))
                    {
                        isEmpty = false;
                        break;
                    }
                }
    
                if (!isEmpty)
                {
                    resultTable.ImportRow(row);
                }
            }
    
            return resultTable;
        }
        
        public static Dictionary<string, DataTable> agrupadorCuenta(DataTable dataTable)
        {
            DataTable dt = RemoveEmptyRows(dataTable);
            if (dt == null)
                throw new ArgumentNullException(nameof(dt));
            if (!dt.Columns.Contains("Cuenta"))
                throw new ArgumentException("El DataTable debe contener una columna llamada 'Cuenta'.");
    
            var resultado = new Dictionary<string, DataTable>();
    
            // Quitar filas nulas o donde "Cuenta" es nulo o vacío
            var rowsFiltradas = dt.AsEnumerable()
                .Where(row => row["Cuenta"] != null && !string.IsNullOrWhiteSpace(row["Cuenta"].ToString()))
                .ToList();
    
            // Agrupar por "Cuenta"
            var grupos = rowsFiltradas.GroupBy(row => row["Cuenta"].ToString().Trim());
    
            foreach (var grupo in grupos)
            {
                // Crear nuevo DataTable con la misma estructura
                DataTable dtGrupo = dt.Clone();
                
                foreach (var row in grupo)
                {
                    dtGrupo.ImportRow(row);
                }
                
                resultado.Add(grupo.Key, eliminarColumnas(dtGrupo));
            }
    
            return resultado;
        }
        
        public static string BuscarCuentaBancaria(string cuenta, string soc, DataTable dataTableCat)
        {
            if (dataTableCat == null || string.IsNullOrWhiteSpace(cuenta) || string.IsNullOrWhiteSpace(soc))
                return string.Empty;
    
            foreach (DataRow row in dataTableCat.Rows)
            {
                if (row["CUENTA"].ToString() == cuenta && row["SOC"].ToString() == soc)
                {
                    return row["CUENTA BANCARIA"].ToString();
                }
            }
    
            return string.Empty; // Retorna vacío si no encuentra coincidencia
        }
        
        public static DataTable eliminarColumnas(DataTable dt)
        {
            // Copia la estructura y los datos del DataTable original
            DataTable copia = dt.Copy();
    
            string[] columnasAEliminar = { "Cuenta", "T", "Mon.", "Plaza" };
    
            foreach (var col in columnasAEliminar)
            {
                if (copia.Columns.Contains(col))
                {
                    copia.Columns.Remove(col);
                }
            }
    
            return FiltrarPorImporteMinimo(copia);
        }
        
        public static DataTable FiltrarPorImporteMinimo(DataTable dt)
        {
            // Crear una copia de la estructura del DataTable original
            DataTable filtrado = dt.Clone();
    
            foreach (DataRow row in dt.Rows)
            {
                // Validar que la columna exista y no esté vacía
                if (dt.Columns.Contains("Importe"))
                {
                    string importeStr = row["Importe"]?.ToString()?.Trim() ?? "0";
    
                    // Limpiar posibles comas y espacios
                    importeStr = importeStr.Replace(",", "").Replace(" ", "");
    
                    // Intentar convertir a decimal, si falla se toma como 0
                    decimal importe = 0;
                    decimal.TryParse(importeStr, NumberStyles.Any, CultureInfo.InvariantCulture, out importe);
    
                    if (importe >= 0.99m)
                    {
                        filtrado.ImportRow(row);
                    }
                }
                else
                {
                    // Si no existe la columna "Importe", importar todo
                    filtrado.ImportRow(row);
                }
            }
            return FormatearImporteConCeros(filtrado);
        }
        /// <summary>
        /// Crea un nuevo DataTable en donde el campo "Importe" es formateado a 16 caracteres,
        /// completando a la izquierda con ceros. Ejemplo: "0000000076979.36"
        /// Los valores nulos o inválidos se formatean como "0000000000000.00".
        /// </summary>
        /// <param name="dt">El DataTable de entrada.</param>
        /// <returns>Un nuevo DataTable con el campo "Importe" formateado.</returns>
        public static DataTable FormatearImporteConCeros(DataTable dt)
        {
            DataTable resultado = dt.Clone();
    
            foreach (DataRow row in dt.Rows)
            {
                DataRow nuevaRow = resultado.NewRow();
                foreach (DataColumn col in dt.Columns)
                {
                    if (col.ColumnName == "Importe")
                    {
                        string importeStr = row["Importe"]?.ToString()?.Trim() ?? "0";
                        importeStr = importeStr.Replace(",", "").Replace(" ", "");
    
                        decimal importeDecimal = 0;
                        decimal.TryParse(importeStr, NumberStyles.Any, CultureInfo.InvariantCulture, out importeDecimal);
    
                        // Formato fijo: 13 enteros, 2 decimales + punto = 16 caracteres
                        // Ejemplo: "0000000076979.36"
                        string importeFormateado = importeDecimal.ToString("0000000000000.00", CultureInfo.InvariantCulture);
    
                        nuevaRow["Importe"] = importeFormateado;
                    }
                    else
                    {
                        nuevaRow[col.ColumnName] = row[col];
                    }
                }
                resultado.Rows.Add(nuevaRow);
            }
    
            return resultado;
        }
        public static DataRow BuscarCampo(DataTable dt, string docFInversion, string campo_busqueda)
        {
            // Asegúrate de que la columna existe
            if (!dt.Columns.Contains(campo_busqueda))
                throw new ArgumentException("El DataTable no contiene la columna '"+campo_busqueda+"'.");
    
            // Busca la fila que coincida exactamente
            foreach (DataRow row in dt.Rows)
            {
                if (row[campo_busqueda].ToString() == docFInversion)
                {
                    return row;
                }
            }
    
            // Si no encontró nada, regresa null
            return null;
        }
        
        /// <summary>
        /// Realiza conciliación entre dos DataRow con base en el mapeo de campos indicado.
        /// Si todos los campos coinciden regresa el valor de "Importe Inversion" de dr1.
        /// Si hay alguna diferencia, regresa una cadena con el nombre del campo y el detalle del incidente.
        /// </summary>
        public static string ConciliarDataRows(DataRow dr1, DataRow dr2)
        {
            var campos = new (string campo1, string campo2, string tipo)[]
            {   
                ("Intermediario financiero", "INTERMEDIARIO FINANCIERO", "string"),
                ("F. Inicio", "F. INICIO", "fecha"),
                ("F. Vencimiento", "F. VTO", "fecha"),
                ("Plazo", "PLAZO", "int"),
                ("T.R. %", "T.R.%", "decimal"),
                ("Importe Inversion", "IMPORTE \nINVERSIÓN", "decimal"),
                ("Interes_1", "INTERÉS", "decimal"),
                ("No. Operacion", "No. Registro", "string")
            };
    
            var errores = new List<string>();
    
            foreach (var (campo1, campo2, tipo) in campos)
            {
                var valor1 = dr1[campo1]?.ToString()?.Trim();
                var valor2 = dr2[campo2]?.ToString()?.Trim();
    
                switch (tipo)
                {
                    case "fecha":
                        DateTime date1, date2;
                        if (!TryParseFecha(valor1, out date1) || !TryParseFecha(valor2, out date2) || date1.Date != date2.Date)
                            errores.Add($"Incidente en {campo1}: '{valor1}' != '{valor2}'");
                        break;
                    case "int":
                        int int1, int2;
                        if (!int.TryParse(valor1, out int1) || !int.TryParse(valor2, out int2) || int1 != int2)
                            errores.Add($"Incidente en {campo1}: '{valor1}' != '{valor2}'");
                        break;
                    case "decimal":
                        decimal dec1, dec2;
                        valor1 = decimal.Parse(valor1).ToString("F2");
                        valor2 = decimal.Parse(valor2).ToString("F2");
                        if (!TryParseDecimal(valor1, out dec1) || !TryParseDecimal(valor2, out dec2) || dec1 != dec2)
                            errores.Add($"Incidente en {campo1}: '{valor1}' != '{valor2}'");
                        break;
                    case "string":
                    default:
                        if (!string.Equals(valor1, valor2, StringComparison.OrdinalIgnoreCase))
                            errores.Add($"Incidente en {campo1}: '{valor1}' != '{valor2}'");
                        break;
                }
    
                if (errores.Count > 1)
                    return errores[0];
            }
    
            if (errores.Count == 1)
                return errores[0];
    
            return dr1["Importe Inversion"]?.ToString() ?? string.Empty;
        }
    
        private static bool TryParseFecha(string valor, out DateTime fecha)
        {
            return DateTime.TryParseExact(
                valor,
                new[] {
                        "dd.MM.yyyy",
                        "dd/MM/yyyy",
                        "d/M/yyyy",
                        "dd-MM-yyyy",
                        "MM/dd/yyyy", 
                        "MM/dd/yyyy HH:mm:ss"
                },
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out fecha
            );
        }
    
        private static bool TryParseDecimal(string valor, out decimal result)
        {
            if (string.IsNullOrWhiteSpace(valor))
            {
                result = 0;
                return false;
            }
            string limpio = valor.Replace(" ", "").Replace(",", "").Replace("$", "");
            return decimal.TryParse(limpio, NumberStyles.Any, CultureInfo.InvariantCulture, out result)
                || decimal.TryParse(valor, NumberStyles.Any, new CultureInfo("es-MX"), out result)
                || decimal.TryParse(valor, NumberStyles.Any, CultureInfo.CurrentCulture, out result);
        }
        
        public static DataTable ObtenerSemanasMesAnterior()
        {
            // Obtener el primer y último día del mes anterior
            DateTime hoy = DateTime.Now;
            DateTime primerDiaMesAnterior = new DateTime((hoy.Year), hoy.Month, 1).AddMonths(-1);
            DateTime ultimoDiaMesAnterior = primerDiaMesAnterior.AddMonths(1).AddDays(-1);
    
            DataTable dt = new DataTable();
            dt.Columns.Add("fecha_init", typeof(string));
            dt.Columns.Add("fecha_end", typeof(string));
            dt.Columns.Add("contenido_sap", typeof(DataTable));
    
            // Helper para crear el DataTable de contenido_sap (vacío)
            Func<DataTable> crearContenidoSAP = () =>
            {
                DataTable sap = new DataTable();
                // Puedes definir aquí la estructura de columnas de contenido_sap si ya la conoces.
                // Ejemplo: sap.Columns.Add("campo1", typeof(string));
                return sap;
            };
    
            // Semana 1: 1 al 7
            DateTime s1_init = primerDiaMesAnterior;
            DateTime s1_end = primerDiaMesAnterior.AddDays(6) > ultimoDiaMesAnterior ? ultimoDiaMesAnterior : primerDiaMesAnterior.AddDays(6);
            dt.Rows.Add(s1_init.ToString("dd.MM.yyyy"), s1_end.ToString("dd.MM.yyyy"), crearContenidoSAP());
    
            // Semana 2: 8 al 14
            DateTime s2_init = primerDiaMesAnterior.AddDays(7);
            if (s2_init <= ultimoDiaMesAnterior)
            {
                DateTime s2_end = s2_init.AddDays(6) > ultimoDiaMesAnterior ? ultimoDiaMesAnterior : s2_init.AddDays(6);
                dt.Rows.Add(s2_init.ToString("dd.MM.yyyy"), s2_end.ToString("dd.MM.yyyy"), crearContenidoSAP());
            }
    
            // Semana 3: 15 al 21
            DateTime s3_init = primerDiaMesAnterior.AddDays(14);
            if (s3_init <= ultimoDiaMesAnterior)
            {
                DateTime s3_end = s3_init.AddDays(6) > ultimoDiaMesAnterior ? ultimoDiaMesAnterior : s3_init.AddDays(6);
                dt.Rows.Add(s3_init.ToString("dd.MM.yyyy"), s3_end.ToString("dd.MM.yyyy"), crearContenidoSAP());
            }
    
            // Semana 4: 22 al último día
            DateTime s4_init = primerDiaMesAnterior.AddDays(21);
            if (s4_init <= ultimoDiaMesAnterior)
            {
                DateTime s4_end = ultimoDiaMesAnterior;
                dt.Rows.Add(s4_init.ToString("dd.MM.yyyy"), s4_end.ToString("dd.MM.yyyy"), crearContenidoSAP());
            }
    
            return dt;
        }
        /// <summary>
        /// Unifica todos los DataTable de la columna 'contenido_sap' del DataTable principal en un solo DataTable.
        /// </summary>
        public static DataTable UnificarContenidoSAP(DataTable dtSemanas)
        {
            // Validar que haya al menos una fila y que la columna exista
            if (dtSemanas.Rows.Count == 0 || !dtSemanas.Columns.Contains("contenido_sap"))
                return null;
    
            // Tomamos la estructura del primer contenido_sap
            DataTable dtUnificado = null;
            foreach (DataRow row in dtSemanas.Rows)
            {
                if (row["contenido_sap"] is DataTable dtTemp)
                {
                    dtUnificado = dtTemp.Clone(); // Copiamos estructura
                    break;
                }
            }
            if (dtUnificado == null) return null;
    
            // Unificamos todos los registros
            foreach (DataRow row in dtSemanas.Rows)
            {
                if (row["contenido_sap"] is DataTable dtTemp)
                {
                    foreach (DataRow dr in dtTemp.Rows)
                    {
                        dtUnificado.ImportRow(dr);
                    }
                }
            }
            return dtUnificado;
        }
	}
}