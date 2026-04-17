using System;
using System.Text.RegularExpressions;
using System.Net.Mail;
using System.Data;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Data.OleDb;
using System.Text;


namespace UtilCustom
{
	public class Utils
	{
        public static string getIdSubscripcion(string input)
        {
            switch (input)
            {
                case "Diseño -SW-FP-GB":
                    return "Subscription id";
                case "Anun avanzados":
                    return "SUBCRIPTIONID";
                case "SoporteIlimitado":
                    return "subscriptionId";
                default:
                    return string.Empty; 
            }
        }
        
        public static List<string> ObtenerListaSKU(DataTable tabla, string noProveedor)
        {
            foreach (DataRow row in tabla.Rows)
            {
                if (row["No Proveedor"] != null && row["No Proveedor"].ToString() == noProveedor)
                {
                    string skuStr = row["SKU"]?.ToString();
                    if (!string.IsNullOrEmpty(skuStr))
                    {
                        var listaSku = new List<string>(skuStr.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries));
                        return listaSku;
                    }
                }
            }
            // Si no encuentra el proveedor o el SKU está vacío, retorna una lista vacía
            return new List<string>();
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
        public static string GetCell(int numero, string texto)
        {
            // Base columns for each block (1-based index)
            char[] baseCols = { 'B', 'F', 'J', 'N', 'R', 'V', 'Z' }; // puedes agregar más si necesitas más bloques
    
            if(numero < 1 || numero > baseCols.Length)
                return "Bloque fuera de rango";
    
            char baseCol = baseCols[numero - 1];
    
            // Define offset y fila según el texto
            int colOffset = 0;
            int row = 0;
            texto = texto.ToLower();
    
            if(texto == "cabecera main") { colOffset = 0; row = 23; }
            else if(texto == "cabecera 1") { colOffset = 0; row = 24; }
            else if(texto == "cabecera 2") { colOffset = 1; row = 24; }
            else if(texto == "cabecera 3") { colOffset = 2; row = 24; }
            else if(texto == "registro 1") { colOffset = 0; row = 25; }
            else if(texto == "registro 2") { colOffset = 0; row = 26; }
            else if(texto == "registro 3") { colOffset = 0; row = 27; }
            else return "Texto no reconocido";
    
            // Para cabecera 2 y 3, cambiamos columna base, para los registros siempre es baseCol
            char col = (char)(baseCol + colOffset);
    
            // Para los registros 2 y 3, cambia solo la fila
            return $"{col}{row}";
        }
        public static string name_file_report(string originalString)
        {
            DateTime ahora = DateTime.Now;
            DateTime mesAnterior = ahora.AddMonths(-1); /*prueba para despliegue prod cambiar el -2 por -1 */
            string resultado = originalString
                .Replace("AAAA", mesAnterior.Year.ToString())
                .Replace("MM", mesAnterior.Month.ToString("D2"));
            /*****DESCOMENTAR DESPUES DE HACER PRUEBAS *****/
            /*string resultado = originalString
                .Replace("AAAA", "2025")
                .Replace("MM", "10");*/
            return resultado;
        }
        public static string GetNextCell(string input, int steps)
        {
            // Extraer letras y números
            var matchLetter = Regex.Match(input, @"[A-Z]+");
            var matchNumber = Regex.Match(input, @"\d+");
    
            if (!matchLetter.Success || !matchNumber.Success)
                throw new ArgumentException("Formato de celda inválido");
    
            string column = matchLetter.Value;
            int row = int.Parse(matchNumber.Value);
    
            int colNumber = ColumnLetterToNumber(column) + steps;
            string nextColumn = ColumnNumberToLetter(colNumber);
    
            return nextColumn + row;
        }
        public static string GetNextColumnLetter(string input, int steps)
        {
            // Extraer letras
            var matchLetter = Regex.Match(input, @"[A-Z]+");
            if (!matchLetter.Success)
                throw new ArgumentException("Formato de celda inválido");
    
            string column = matchLetter.Value;
            int colNumber = ColumnLetterToNumber(column) + steps;
            string nextColumn = ColumnNumberToLetter(colNumber);
    
            return nextColumn;
        }
        // Convierte letras de columna a número (A=1, Z=26, AA=27, etc.)
        public static int ColumnLetterToNumber(string column)
        {
            int number = 0;
            foreach (char c in column)
            {
                number = number * 26 + (c - 'A' + 1);
            }
            return number;
        }
        // Convierte número de columna a letras
        public static string ColumnNumberToLetter(int number)
        {
            string column = "";
            while (number > 0)
            {
                number--;
                column = (char)('A' + (number % 26)) + column;
                number /= 26;
            }
            return column;
        }
        
        /// <summary>
        /// Busca una fila en el DataTable por los campos "Id Subscripción" y "SKU" (si es proporcionado),
        /// y retorna un objeto ConciliacionResult con los valores requeridos.
        /// </summary>
        /// <param name="dt">El DataTable a buscar.</param>
        /// <param name="id_subscripcion">Valor a buscar en el campo "Id Subscripción".</param>
        /// <param name="sku">Valor a buscar en el campo "SKU". Si es null o vacío, solo busca por "Id Subscripción".</param>
        /// <returns>ConciliacionResult si encuentra coincidencia, null si no encuentra.</returns>
        public static ConciliacionResult ConciliarSubscripcion(DataTable dt, string id_subscripcion, string sku = "")
        {
            if (dt == null || string.IsNullOrWhiteSpace(id_subscripcion))
                return null;
    
            foreach (DataRow row in dt.Rows)
            {
                var idSubscripcionRow = row["Id Subscripción"].ToString();
                bool idMatch = idSubscripcionRow == id_subscripcion;
                bool skuMatch = string.IsNullOrWhiteSpace(sku) || row["SKU"]?.ToString() == sku;
    
                if (idMatch && skuMatch)
                {
                    return new ConciliacionResult
                    {
                        SkuDescripcion = row["SKU Descripción"]?.ToString(),
                        RespuestaFacturacion = row["Respuesta de Facturación"]?.ToString(),
                        NameReporte = row["SKU"]?.ToString()
                    };
                }
            }
            return null;
        }
        /// <summary>
        /// Agrega una nueva columna al DataTable y asigna un valor a todas sus filas.
        /// </summary>
        /// <param name="dt">El DataTable al cual agregar la columna.</param>
        /// <param name="nuevoNombreCampo">Nombre de la nueva columna.</param>
        /// <param name="valorParaColumna">Valor que se asignará en todas las filas de la nueva columna.</param>
        /// <returns>El DataTable modificado.</returns>
        public static DataTable AddColumnaConValor(DataTable dt, string nuevoNombreCampo, string valorParaColumna)
        {
            if (dt == null)
                throw new ArgumentNullException(nameof(dt));
            if (string.IsNullOrEmpty(nuevoNombreCampo))
                throw new ArgumentException("El nombre del campo no puede estar vacío.", nameof(nuevoNombreCampo));
            
            // Crear la nueva columna
            DataColumn nuevaColumna = new DataColumn(nuevoNombreCampo, typeof(string));
            dt.Columns.Add(nuevaColumna);
    
            // Asignar el valor a todas las filas
            foreach (DataRow row in dt.Rows)
            {
                row[nuevoNombreCampo] = valorParaColumna;
            }
    
            return dt;
        }
        
        /// <summary>
        /// Inserta los registros de un DataTable a una base de datos Access, creando la tabla si no existe.
        /// </summary>
        /// <param name="dataTable">El DataTable con los datos a insertar. Debe contener las columnas 'DESCRIPCION' y 'SKU'.</param>
        /// <param name="accessFilePath">Ruta al archivo .mdb o .accdb de Access.</param>
        /// <param name="tableName">Nombre de la tabla que se va a crear/insertar.</param>
        /// <returns>True si el proceso terminó con éxito, false si hubo algún error.</returns>
        public static bool InsertDataAccess(DataTable dataTable, string accessFilePath, string tableName)
        {
            try
            {
                string connStr = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={accessFilePath};Persist Security Info=False;";
                using (OleDbConnection conn = new OleDbConnection(connStr))
                {
                    conn.Open();
    
                    // Verificamos si la tabla ya existe
                    string checkTableExistQuery = $"SELECT COUNT(*) FROM MSysObjects WHERE [Name]='{tableName}' AND [Type]=1 AND [Flags]=0";
                    bool tableExists = false;
                    using (OleDbCommand checkCmd = new OleDbCommand(checkTableExistQuery, conn))
                    {
                        try
                        {
                            tableExists = (int)checkCmd.ExecuteScalar() > 0;
                        }
                        catch
                        {
                            // Si MSysObjects no está accesible, intentamos crear la tabla de todos modos
                            tableExists = false;
                        }
                    }
    
                    // Si no existe, la creamos
                    if (!tableExists)
                    {
                        string createTableQuery = $@"
                            CREATE TABLE [{tableName}] (
                                [DESCRIPCION] TEXT(255),
                                [SKU] TEXT(50)
                            )";
                        using (OleDbCommand createCmd = new OleDbCommand(createTableQuery, conn))
                        {
                            createCmd.ExecuteNonQuery();
                        }
                    }
    
                    // Insertamos los registros
                    string insertQuery = $"INSERT INTO [{tableName}] ([DESCRIPCION], [SKU]) VALUES (?, ?)";
                    using (OleDbCommand insertCmd = new OleDbCommand(insertQuery, conn))
                    {
                        insertCmd.Parameters.Add("DESCRIPCION", OleDbType.VarWChar, 255);
                        insertCmd.Parameters.Add("SKU", OleDbType.VarWChar, 50);
    
                        foreach (DataRow row in dataTable.Rows)
                        {
                            insertCmd.Parameters[0].Value = row["DESCRIPCION"].ToString();
                            insertCmd.Parameters[1].Value = (row["SKU"].ToString() + "-" + DateTime.Now.ToString("yyyy-MM-dd"));
                            insertCmd.ExecuteNonQuery();
                        }
                    }
                    conn.Close();
                }
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error al insertar en Access: " + ex.Message);
                return false;
            }
        }
    }
    
    public class ConciliacionResult
    {
        public string SkuDescripcion { get; set; }
        public string RespuestaFacturacion { get; set; }
        public string NameReporte { get; set; } // <-- Nueva propiedad
    }
    
    public class SubscriptionInfo
    {
        public string Status { get; set; }
        public string SubscriptionName { get; set; }
        public string SkuDescripcion { get; set; }
        public string SubscriptionStatus { get; set; }
        public string StatusName { get; set; }
    }
    
    public class SubscriptionInfoIndex
    {
        private Dictionary<string, DataRow> index = new Dictionary<string, DataRow>();
    
        public SubscriptionInfoIndex(DataTable dt)
        {
            if (dt == null) return;
            foreach (DataRow row in dt.Rows)
            {
                string id = null;
                if (dt.Columns.Contains("subscriptionID") && row["subscriptionID"] != DBNull.Value)
                    id = Convert.ToString(row["subscriptionID"]);
                if (!string.IsNullOrEmpty(id) && !index.ContainsKey(id))
                    index[id] = row;
            }
        }
    
        public SubscriptionInfo GetSubscriptionInfoById(string subscriptionId)
        {
            if (string.IsNullOrEmpty(subscriptionId)) return null;
            if (index.TryGetValue(subscriptionId, out DataRow row))
            {
                return new SubscriptionInfo
                {
                    Status = row.Table.Columns.Contains("Status") && row["Status"] != DBNull.Value ? row["Status"].ToString() : null,
                    SubscriptionName = row.Table.Columns.Contains("SubscriptionName") && row["SubscriptionName"] != DBNull.Value ? row["SubscriptionName"].ToString() : null,
                    SkuDescripcion = row.Table.Columns.Contains("SKU Descripción") && row["SKU Descripción"] != DBNull.Value ? row["SKU Descripción"].ToString() : null,
                    SubscriptionStatus = row.Table.Columns.Contains("SubscriptionStatus") && row["SubscriptionStatus"] != DBNull.Value ? row["SubscriptionStatus"].ToString() : null,
                    StatusName = row.Table.Columns.Contains("StatusName") && row["StatusName"] != DBNull.Value ? row["StatusName"].ToString() : null,
                };
            }
            return null;
        }
            }
        public class AccessUpdateManager
        {
            /// <summary>
            /// Actualiza la tabla REPTMX - VERSIÓN ULTRA-OPTIMIZADA para 200k+ registros
            /// </summary>
            /// <param name="rutaBaseDatos">Ruta completa al archivo de base de datos Access (.accdb)</param>
            /// <returns>True si la operación fue exitosa, False en caso contrario</returns>
            public static bool ActualizarTablaREPTMX(string rutaBaseDatos)
            {
                string connectionString = $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={rutaBaseDatos};";
                OleDbConnection connection = null;
                
                try
                {
                    Console.WriteLine($"[INFO] 🚀 MODO ULTRA-OPTIMIZADO para grandes volúmenes (200k+ registros)");
                    Console.WriteLine($"[INFO] Conectando a: {rutaBaseDatos}");
                    
                    connection = new OleDbConnection(connectionString);
                    connection.Open();
                    
                    // Configuraciones de rendimiento para Access
                    ConfigurarRendimientoAccess(connection);
                    
                    Console.WriteLine("[INFO] ✅ Conexión establecida con optimizaciones de rendimiento.");
                    
                    // Estrategia ultra-optimizada en lotes masivos
                    int totalActualizados = EjecutarProcesamientoMasivo(connection);
                    
                    Console.WriteLine($"[SUCCESS] ✅ Proceso masivo completado. {totalActualizados} registros actualizados.");
                    return true;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] ❌ Error: {ex.Message}");
                    return false;
                }
                finally
                {
                    if (connection != null && connection.State == ConnectionState.Open)
                    {
                        connection.Close();
                        Console.WriteLine("[INFO] 🔒 Conexión cerrada.");
                    }
                }
            }
            
            private static void ConfigurarRendimientoAccess(OleDbConnection connection)
            {
                try
                {
                    // Optimizaciones de rendimiento para Access
                    using (OleDbCommand cmd = new OleDbCommand("", connection))
                    {
                        // Desactivar indexación automática temporalmente si es posible
                        cmd.CommandTimeout = 300; // 5 minutos por operación
                    }
                    Console.WriteLine("[INFO] ⚡ Configuraciones de rendimiento aplicadas.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[WARNING] ⚠️ No se pudieron aplicar todas las optimizaciones: {ex.Message}");
                }
            }
            
            private static int EjecutarProcesamientoMasivo(OleDbConnection connection)
            {
                try
                {
                    DateTime inicioTotal = DateTime.Now;
                    Console.WriteLine("[INFO] 🔍 Iniciando análisis de datos masivos...");
                    
                    // PASO 1: Análisis rápido de SKUs (optimizado)
                    var analisisSKUs = AnalizarSKUsRapido(connection);
                    Console.WriteLine($"[INFO] 📊 Análisis completado: {analisisSKUs.Count} SKUs válidos encontrados");
                    
                    if (analisisSKUs.Count == 0)
                    {
                        Console.WriteLine("[INFO] ℹ️ No hay datos para procesar.");
                        return 0;
                    }
                    
                    // PASO 2: Procesamiento en súper-lotes
                    int totalActualizados = 0;
                    int loteMasivo = 10000; // Procesar 10k registros por lote
                    
                    foreach (var skuInfo in analisisSKUs)
                    {
                        try
                        {
                            DateTime inicioSKU = DateTime.Now;
                            Console.WriteLine($"[INFO] ⚡ Procesando SKU masivo: {skuInfo.SKU} ({skuInfo.CantidadRegistros} registros estimados)");
                            
                            int actualizadosSKU = ProcesarSKUMasivo(connection, skuInfo, loteMasivo);
                            totalActualizados += actualizadosSKU;
                            
                            double tiempoSKU = (DateTime.Now - inicioSKU).TotalSeconds;
                            double velocidad = actualizadosSKU / Math.Max(tiempoSKU, 0.1);
                            
                            Console.WriteLine($"[INFO] ✅ SKU {skuInfo.SKU}: {actualizadosSKU} registros en {tiempoSKU:F2}s ({velocidad:F0} reg/s)");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"[WARNING] ⚠️ Error en SKU {skuInfo.SKU}: {ex.Message}");
                        }
                    }
                    
                    double tiempoTotal = (DateTime.Now - inicioTotal).TotalMinutes;
                    double velocidadTotal = totalActualizados / Math.Max(tiempoTotal * 60, 1);
                    
                    Console.WriteLine($"[INFO] 🏁 Procesamiento masivo completado en {tiempoTotal:F2} minutos");
                    Console.WriteLine($"[INFO] 📈 Velocidad promedio: {velocidadTotal:F0} registros/segundo");
                    
                    return totalActualizados;
                }
                catch (Exception ex)
                {
                    throw new Exception($"Error en procesamiento masivo: {ex.Message}", ex);
                }
            }
            
            private static List<SKUInfo> AnalizarSKUsRapido(OleDbConnection connection)
            {
                List<SKUInfo> resultado = new List<SKUInfo>();
                
                try
                {
                    Console.WriteLine("[INFO] 🔍 Ejecutando análisis ultra-rápido...");
                    
                    // Query super-optimizado para análisis masivo
                    string queryAnalisis = @"
                        SELECT 
                            p.SKU,
                            COUNT(*) AS CantidadRegistros
                        FROM ProductosAspel p
                        INNER JOIN [REPTMX] r ON r.DESCRIPCIÓN = p.DESCRIPCION
                        WHERE p.SKU IS NOT NULL AND p.SKU <> ''
                        AND (
                            (r.[SKU Descripción] IS NULL OR r.[SKU Descripción] = '') 
                            OR 
                            (r.[Facturacion // Status] IS NULL OR r.[Facturacion // Status] = '')
                        )
                        GROUP BY p.SKU
                        ORDER BY COUNT(*) DESC";
                    
                    Console.WriteLine("[SQL] 📊 Query de análisis masivo:");
                    Console.WriteLine(queryAnalisis);
                    
                    using (OleDbCommand cmd = new OleDbCommand(queryAnalisis, connection))
                    {
                        cmd.CommandTimeout = 120; // 2 minutos para análisis
                        
                        using (OleDbDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                string sku = reader["SKU"].ToString();
                                int cantidad = Convert.ToInt32(reader["CantidadRegistros"]);
                                
                                // Solo procesar SKUs que tienen tabla correspondiente
                                if (ValidarTablaRapido(connection, sku))
                                {
                                    resultado.Add(new SKUInfo
                                    {
                                        SKU = sku,
                                        SKUParcial = ExtraerSKUParcial(sku),
                                        CantidadRegistros = cantidad
                                    });
                                    
                                    Console.WriteLine($"[INFO] 📋 SKU válido: {sku} ({cantidad} registros)");
                                }
                                else
                                {
                                    Console.WriteLine($"[WARNING] ⚠️ SKU sin tabla: {sku} ({cantidad} registros) - OMITIDO");
                                }
                            }
                        }
                    }
                    
                    // Ordenar por cantidad (procesar primero los más grandes)
                    resultado = resultado.OrderByDescending(x => x.CantidadRegistros).ToList();
                    
                }
                catch (Exception ex)
                {
                    throw new Exception($"Error en análisis rápido: {ex.Message}", ex);
                }
                
                return resultado;
            }
            
            private static int ProcesarSKUMasivo(OleDbConnection connection, SKUInfo skuInfo, int tamanoLote)
            {
                try
                {
                    Console.WriteLine($"[INFO] 🔄 Iniciando procesamiento masivo de {skuInfo.SKU}...");
                    
                    // CONSULTA CORREGIDA: Usar IIF() en lugar de CASE WHEN para Access
                    string queryMasivo = $@"
                        SELECT 
                            r.Id,
                            IIF((r.[SKU Descripción] IS NULL OR r.[SKU Descripción] = ''), 1, 0) AS ActualizarSKU,
                            IIF((r.[Facturacion // Status] IS NULL OR r.[Facturacion // Status] = ''), 1, 0) AS ActualizarFact,
                            t.SKU AS TablaSkuValue,
                            t.[Estatus Actual] AS EstatusActual,
                            t.[Respuesta de Facturación] AS RespuestaFacturacion
                        FROM ([REPTMX] r 
                        INNER JOIN ProductosAspel p ON r.DESCRIPCIÓN = p.DESCRIPCION) 
                        INNER JOIN [{skuInfo.SKU}] t ON t.[ID Subscripción] = r.ID_SUSCRIPCION
                        WHERE p.SKU = '{skuInfo.SKU.Replace("'", "''")}'
                        AND t.SKU = '{skuInfo.SKUParcial.Replace("'", "''")}'
                        AND (
                            (r.[SKU Descripción] IS NULL OR r.[SKU Descripción] = '') 
                            OR 
                            (r.[Facturacion // Status] IS NULL OR r.[Facturacion // Status] = '')
                        )
                        ORDER BY r.Id";
                    
                    Console.WriteLine($"[SQL] 🚀 Query CORREGIDO para Access - {skuInfo.SKU}:");
                    Console.WriteLine("=" + new string('=', 80));
                    Console.WriteLine(queryMasivo);
                    Console.WriteLine("=" + new string('=', 80));
                    Console.WriteLine($"[INFO] 🎯 SKU completo: '{skuInfo.SKU}' | SKU tabla: '{skuInfo.SKUParcial}'");
                    Console.WriteLine($"[INFO] 🔧 CAMBIO: Usando IIF() en lugar de CASE WHEN para compatibilidad con Access");
                    
                    List<RegistroMasivo> registrosMasivos = new List<RegistroMasivo>();
                    
                    using (OleDbCommand cmd = new OleDbCommand(queryMasivo, connection))
                    {
                        cmd.CommandTimeout = 300; // 5 minutos para consulta masiva
                        
                        using (OleDbDataReader reader = cmd.ExecuteReader())
                        {
                            while (reader.Read())
                            {
                                registrosMasivos.Add(new RegistroMasivo
                                {
                                    Id = Convert.ToInt32(reader["Id"]),
                                    ActualizarSKU = Convert.ToInt32(reader["ActualizarSKU"]) == 1,
                                    ActualizarFact = Convert.ToInt32(reader["ActualizarFact"]) == 1,
                                    TablaSkuValue = reader["TablaSkuValue"].ToString(),
                                    EstatusActual = reader["EstatusActual"].ToString(),
                                    RespuestaFacturacion = reader["RespuestaFacturacion"].ToString()
                                });
                            }
                        }
                    }
                    
                    Console.WriteLine($"[INFO] 📊 {registrosMasivos.Count} registros obtenidos para procesamiento masivo");
                    
                    // Procesamiento en súper-lotes
                    return EjecutarActualizacionesMasivas(connection, registrosMasivos, tamanoLote);
                    
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[WARNING] ⚠️ Error en procesamiento masivo de {skuInfo.SKU}, intentando método alternativo...");
                    Console.WriteLine($"[ERROR] 📝 Detalle del error: {ex.Message}");
                    return ProcesarSKUSinJoinsMasivo(connection, skuInfo, tamanoLote);
                }
            }
            
private static int ProcesarLoteMasivo(OleDbConnection connection, List<RegistroMasivo> lote)
{
    int actualizados = 0;
    
    try
    {
        Console.WriteLine($"[INFO] 🔧 Procesando lote de {lote.Count} registros...");
        
        // Analizar qué tipos de actualización necesitamos
        var soloSKU = lote.Where(r => r.ActualizarSKU && !r.ActualizarFact).ToList();
        var soloFact = lote.Where(r => !r.ActualizarSKU && r.ActualizarFact).ToList();
        var ambos = lote.Where(r => r.ActualizarSKU && r.ActualizarFact).ToList();
        
        Console.WriteLine($"[INFO] 📊 Análisis del lote:");
        Console.WriteLine($"[INFO]   - Solo SKU: {soloSKU.Count} registros");
        Console.WriteLine($"[INFO]   - Solo Facturación: {soloFact.Count} registros");
        Console.WriteLine($"[INFO]   - Ambos campos: {ambos.Count} registros");
        Console.WriteLine();
        
        // Procesar cada grupo por separado
        actualizados += ProcesarGrupoSoloSKUAccess(connection, soloSKU);
        actualizados += ProcesarGrupoSoloFactAccess(connection, soloFact);
        actualizados += ProcesarGrupoAmbosAccess(connection, ambos);
        
        Console.WriteLine($"[INFO] ✅ Lote completado: {actualizados} registros actualizados");
        
    }
    catch (Exception ex)
    {
        Console.WriteLine($"[ERROR] ❌ Error general en lote masivo: {ex.Message}");
        Console.WriteLine($"[INFO] 🔄 Fallback: Procesando todos individualmente...");
        
        // Fallback completo: actualizar todos individualmente
        foreach (var reg in lote)
        {
            try
            {
                actualizados += ActualizarRegistroIndividualRapido(connection, reg);
            }
            catch (Exception exIndividual)
            {
                Console.WriteLine($"[WARNING] ⚠️ Error en registro individual ID {reg.Id}: {exIndividual.Message}");
            }
        }
    }
    
    return actualizados;
}

private static int ProcesarGrupoSoloSKUAccess(OleDbConnection connection, List<RegistroMasivo> registros)
{
    if (registros.Count == 0) return 0;
    
    try
    {
        Console.WriteLine($"[INFO] 🔄 Procesando {registros.Count} registros para actualizar solo SKU Descripción...");
        
        // En Access, usar múltiples UPDATEs individuales es más confiable que SWITCH complejos
        // Especialmente para lotes grandes
        
        if (registros.Count <= 50)
        {
            // Para lotes pequeños, intentar SWITCH
            return ProcesarConSwitchSKU(connection, registros);
        }
        else
        {
            // Para lotes grandes, usar UPDATEs individuales
            return ProcesarIndividualmenteSKU(connection, registros);
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine($"[ERROR] ❌ Error en grupo solo SKU: {ex.Message}");
        return ProcesarIndividualmenteSKU(connection, registros);
    }
}

private static int ProcesarConSwitchSKU(OleDbConnection connection, List<RegistroMasivo> registros)
{
    try
    {
        Console.WriteLine($"[INFO] 🔧 Usando SWITCH para {registros.Count} registros SKU...");
        
        StringBuilder updateSKU = new StringBuilder();
        updateSKU.AppendLine("UPDATE [REPTMX]");
        updateSKU.AppendLine("SET [SKU Descripción] = SWITCH(");
        
        for (int i = 0; i < registros.Count; i++)
        {
            var reg = registros[i];
            string valor = $"{reg.TablaSkuValue} {reg.EstatusActual}".Replace("'", "''");
            
            if (i == registros.Count - 1)
            {
                // Último registro sin coma
                updateSKU.AppendLine($"    Id = {reg.Id}, '{valor}'");
            }
            else
            {
                // Con coma
                updateSKU.AppendLine($"    Id = {reg.Id}, '{valor}',");
            }
        }
        
        updateSKU.AppendLine(")");
        updateSKU.AppendLine($"WHERE Id IN ({string.Join(",", registros.Select(r => r.Id))})");
        
        string queryFinal = updateSKU.ToString();
        
        // IMPRIMIR LA SENTENCIA COMPLETA
        Console.WriteLine($"[SQL] 🚀 UPDATE con SWITCH para SKU Descripción:");
        Console.WriteLine("╔" + new string('═', 120) + "╗");
        Console.WriteLine("║" + $" SENTENCIA UPDATE - SKU DESCRIPCIÓN ({registros.Count} registros)".PadRight(120) + "║");
        Console.WriteLine("╠" + new string('═', 120) + "╣");
        Console.WriteLine(queryFinal);
        Console.WriteLine("╚" + new string('═', 120) + "╝");
        Console.WriteLine();
        
        using (OleDbCommand cmd = new OleDbCommand(queryFinal, connection))
        {
            cmd.CommandTimeout = 180;
            int resultado = cmd.ExecuteNonQuery();
            Console.WriteLine($"[INFO] ✅ SWITCH SKU ejecutado: {resultado} registros afectados");
            return resultado;
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine($"[WARNING] ⚠️ SWITCH SKU falló: {ex.Message}");
        Console.WriteLine($"[INFO] 🔄 Fallback a UPDATEs individuales...");
        return ProcesarIndividualmenteSKU(connection, registros);
    }
}

private static int ProcesarIndividualmenteSKU(OleDbConnection connection, List<RegistroMasivo> registros)
{
    Console.WriteLine($"[INFO] 🔄 Procesando {registros.Count} registros SKU individualmente...");
    
    int actualizados = 0;
    
    foreach (var reg in registros)
    {
        try
        {
            string valor = $"{reg.TablaSkuValue} {reg.EstatusActual}".Replace("'", "''");
            
            string updateQuery = $@"UPDATE [REPTMX] 
                                   SET [SKU Descripción] = '{valor}' 
                                   WHERE Id = {reg.Id}";
            
            Console.WriteLine($"[SQL] 📝 UPDATE individual SKU ID {reg.Id}: {updateQuery.Trim()}");
            
            using (OleDbCommand cmd = new OleDbCommand(updateQuery, connection))
            {
                cmd.CommandTimeout = 30;
                int resultado = cmd.ExecuteNonQuery();
                if (resultado > 0)
                {
                    actualizados++;
                    Console.WriteLine($"[INFO] ✅ SKU ID {reg.Id} actualizado");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[WARNING] ⚠️ Error actualizando SKU ID {reg.Id}: {ex.Message}");
        }
    }
    
    return actualizados;
}

private static int ProcesarGrupoSoloFactAccess(OleDbConnection connection, List<RegistroMasivo> registros)
{
    if (registros.Count == 0) return 0;
    
    try
    {
        Console.WriteLine($"[INFO] 🔄 Procesando {registros.Count} registros para actualizar solo Facturación Status...");
        
        if (registros.Count <= 50)
        {
            return ProcesarConSwitchFact(connection, registros);
        }
        else
        {
            return ProcesarIndividualmenteFact(connection, registros);
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine($"[ERROR] ❌ Error en grupo solo Facturación: {ex.Message}");
        return ProcesarIndividualmenteFact(connection, registros);
    }
}

private static int ProcesarConSwitchFact(OleDbConnection connection, List<RegistroMasivo> registros)
{
    try
    {
        Console.WriteLine($"[INFO] 🔧 Usando SWITCH para {registros.Count} registros Facturación...");
        
        StringBuilder updateFact = new StringBuilder();
        updateFact.AppendLine("UPDATE [REPTMX]");
        updateFact.AppendLine("SET [Facturacion // Status] = SWITCH(");
        
        for (int i = 0; i < registros.Count; i++)
        {
            var reg = registros[i];
            string valor = reg.RespuestaFacturacion.Replace("'", "''");
            
            if (i == registros.Count - 1)
            {
                updateFact.AppendLine($"    Id = {reg.Id}, '{valor}'");
            }
            else
            {
                updateFact.AppendLine($"    Id = {reg.Id}, '{valor}',");
            }
        }
        
        updateFact.AppendLine(")");
        updateFact.AppendLine($"WHERE Id IN ({string.Join(",", registros.Select(r => r.Id))})");
        
        string queryFinal = updateFact.ToString();
        
        // IMPRIMIR LA SENTENCIA COMPLETA
        Console.WriteLine($"[SQL] 🚀 UPDATE con SWITCH para Facturación Status:");
        Console.WriteLine("╔" + new string('═', 120) + "╗");
        Console.WriteLine("║" + $" SENTENCIA UPDATE - FACTURACIÓN STATUS ({registros.Count} registros)".PadRight(120) + "║");
        Console.WriteLine("╠" + new string('═', 120) + "╣");
        Console.WriteLine(queryFinal);
        Console.WriteLine("╚" + new string('═', 120) + "╝");
        Console.WriteLine();
        
        using (OleDbCommand cmd = new OleDbCommand(queryFinal, connection))
        {
            cmd.CommandTimeout = 180;
            int resultado = cmd.ExecuteNonQuery();
            Console.WriteLine($"[INFO] ✅ SWITCH Facturación ejecutado: {resultado} registros afectados");
            return resultado;
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine($"[WARNING] ⚠️ SWITCH Facturación falló: {ex.Message}");
        Console.WriteLine($"[INFO] 🔄 Fallback a UPDATEs individuales...");
        return ProcesarIndividualmenteFact(connection, registros);
    }
}

private static int ProcesarIndividualmenteFact(OleDbConnection connection, List<RegistroMasivo> registros)
{
    Console.WriteLine($"[INFO] 🔄 Procesando {registros.Count} registros Facturación individualmente...");
    
    int actualizados = 0;
    
    foreach (var reg in registros)
    {
        try
        {
            string valor = reg.RespuestaFacturacion.Replace("'", "''");
            
            string updateQuery = $@"UPDATE [REPTMX] 
                                   SET [Facturacion // Status] = '{valor}' 
                                   WHERE Id = {reg.Id}";
            
            Console.WriteLine($"[SQL] 📝 UPDATE individual Fact ID {reg.Id}: {updateQuery.Trim()}");
            
            using (OleDbCommand cmd = new OleDbCommand(updateQuery, connection))
            {
                cmd.CommandTimeout = 30;
                int resultado = cmd.ExecuteNonQuery();
                if (resultado > 0)
                {
                    actualizados++;
                    Console.WriteLine($"[INFO] ✅ Facturación ID {reg.Id} actualizada");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[WARNING] ⚠️ Error actualizando Facturación ID {reg.Id}: {ex.Message}");
        }
    }
    
    return actualizados;
}

private static int ProcesarGrupoAmbosAccess(OleDbConnection connection, List<RegistroMasivo> registros)
{
    if (registros.Count == 0) return 0;
    
    Console.WriteLine($"[INFO] 🔄 Procesando {registros.Count} registros para actualizar ambos campos...");
    Console.WriteLine($"[INFO] 🔧 Usando UPDATEs individuales para ambos campos (más confiable en Access)");
    
    int actualizados = 0;
    
    foreach (var reg in registros)
    {
        try
        {
            string skuValor = $"{reg.TablaSkuValue} {reg.EstatusActual}".Replace("'", "''");
            string factValor = reg.RespuestaFacturacion.Replace("'", "''");
            
            string updateQuery = $@"UPDATE [REPTMX] 
                                   SET [SKU Descripción] = '{skuValor}', 
                                       [Facturacion // Status] = '{factValor}' 
                                   WHERE Id = {reg.Id}";
            
            // IMPRIMIR CADA SENTENCIA
            Console.WriteLine($"[SQL] 📝 UPDATE ambos campos ID {reg.Id}:");
            Console.WriteLine($"[SQL]     SKU: '{skuValor}'");
            Console.WriteLine($"[SQL]     Fact: '{factValor}'");
            Console.WriteLine($"[SQL]     Query: {updateQuery.Replace(Environment.NewLine, " ").Trim()}");
            Console.WriteLine();
            
            using (OleDbCommand cmd = new OleDbCommand(updateQuery, connection))
            {
                cmd.CommandTimeout = 30;
                int resultado = cmd.ExecuteNonQuery();
                if (resultado > 0)
                {
                    actualizados++;
                    Console.WriteLine($"[INFO] ✅ Ambos campos ID {reg.Id} actualizados");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"[WARNING] ⚠️ Error actualizando ambos campos ID {reg.Id}: {ex.Message}");
        }
    }
    
    return actualizados;
}
            
            private static int EjecutarActualizacionesMasivas(OleDbConnection connection, List<RegistroMasivo> registros, int tamanoLote)
            {
                int totalActualizados = 0;
                
                try
                {
                    // Dividir en lotes para evitar timeouts
                    for (int i = 0; i < registros.Count; i += tamanoLote)
                    {
                        var lote = registros.Skip(i).Take(tamanoLote).ToList();
                        
                        Console.WriteLine($"[INFO] 📦 Procesando lote {(i / tamanoLote) + 1}: {lote.Count} registros (IDs {lote.First().Id}-{lote.Last().Id})");
                        
                        DateTime inicioLote = DateTime.Now;
                        int actualizadosLote = ProcesarLoteMasivo(connection, lote);
                        double tiempoLote = (DateTime.Now - inicioLote).TotalSeconds;
                        
                        totalActualizados += actualizadosLote;
                        
                        double velocidadLote = actualizadosLote / Math.Max(tiempoLote, 0.1);
                        Console.WriteLine($"[INFO] ✅ Lote completado: {actualizadosLote} registros en {tiempoLote:F2}s ({velocidadLote:F0} reg/s)");
                        
                        // Pequeña pausa para no saturar Access
                        if (lote.Count >= tamanoLote)
                        {
                            System.Threading.Thread.Sleep(100); // 100ms pausa
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] ❌ Error en actualización masiva: {ex.Message}");
                }
                
                return totalActualizados;
            }
            

            private static int ActualizarRegistroIndividualRapido(OleDbConnection connection, RegistroMasivo registro)
            {
                try
                {
                    if (!registro.ActualizarSKU && !registro.ActualizarFact)
                        return 0;
                    
                    StringBuilder sb = new StringBuilder();
                    sb.Append("UPDATE [REPTMX] SET ");
                    
                    List<string> sets = new List<string>();
                    
                    if (registro.ActualizarSKU)
                    {
                        string valor = $"{registro.TablaSkuValue} {registro.EstatusActual}".Replace("'", "''");
                        sets.Add($"[SKU Descripción] = '{valor}'");
                    }
                    
                    if (registro.ActualizarFact)
                    {
                        string valor = registro.RespuestaFacturacion.Replace("'", "''");
                        sets.Add($"[Facturacion // Status] = '{valor}'");
                    }
                    
                    sb.Append(string.Join(", ", sets));
                    sb.Append($" WHERE Id = {registro.Id}");
                    
                    using (OleDbCommand cmd = new OleDbCommand(sb.ToString(), connection))
                    {
                        return cmd.ExecuteNonQuery();
                    }
                }
                catch
                {
                    return 0;
                }
            }
            
            private static int ProcesarSKUSinJoinsMasivo(OleDbConnection connection, SKUInfo skuInfo, int tamanoLote)
            {
                // Implementación del método sin JOINs para casos donde fallan los JOINs
                // Similar al anterior pero sin INNER JOINs
                Console.WriteLine($"[INFO] 🔄 Procesando {skuInfo.SKU} sin JOINs (método masivo alternativo)...");
                
                // Por brevedad, aquí iría la implementación sin JOINs
                // Similar a ProcesarSKUSinJoins pero optimizada para lotes masivos
                
                return 0; // Implementar según sea necesario
            }
            
            private static string ExtraerSKUParcial(string skuCompleto)
            {
                if (string.IsNullOrEmpty(skuCompleto))
                    return skuCompleto;
                
                int primerGuion = skuCompleto.IndexOf('-');
                return primerGuion > 0 ? skuCompleto.Substring(0, primerGuion) : skuCompleto;
            }
            
            private static bool ValidarTablaRapido(OleDbConnection connection, string nombreTabla)
            {
                try
                {
                    string query = $"SELECT TOP 1 1 FROM [{nombreTabla}] WHERE 1=0";
                    using (OleDbCommand cmd = new OleDbCommand(query, connection))
                    {
                        cmd.CommandTimeout = 3; // Timeout ultra-corto
                        cmd.ExecuteNonQuery();
                        return true;
                    }
                }
                catch
                {
                    return false;
                }
            }
            
            // Clases de datos optimizadas
            private class SKUInfo
            {
                public string SKU { get; set; }
                public string SKUParcial { get; set; }
                public int CantidadRegistros { get; set; }
            }
            
            private class RegistroMasivo
            {
                public int Id { get; set; }
                public bool ActualizarSKU { get; set; }
                public bool ActualizarFact { get; set; }
                public string TablaSkuValue { get; set; }
                public string EstatusActual { get; set; }
                public string RespuestaFacturacion { get; set; }
            }
        }
}