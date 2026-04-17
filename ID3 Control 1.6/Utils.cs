using System;
using System.Text.RegularExpressions;
using System.Net.Mail;
using System.Data;
using System.Linq;
using System.Text;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

using System;
using System.Net.Http;
using System.Net;
using System.Threading.Tasks;

using System;
using System.Data;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Extensions.Logging;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
namespace UipathUtilCustom
{
	public class Utils
	{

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
        
        public static JToken GetValidOficinasArray(string json)
        {
            try
            {
                JObject obj = JObject.Parse(json);
                JToken oficinasToken = obj.SelectToken("data.oficinas");
    
                // Si existe y es array, lo retorna
                if (oficinasToken != null && oficinasToken.Type == JTokenType.Array)
                {
                    return oficinasToken;
                }
                else
                {
                    // Si no existe o no es array, retorna array vacío
                    return new JArray();
                }
            }
            catch (Exception)
            {
                // Si el JSON es inválido, también retorna array vacío
                return new JArray();
            }
        }
        public static JObject CrearJson(string libreria, string area, DataTable dt)
        {   
            // Separar oficinas y crear la lista de objetos
            var oficinasArray = getOficinas(dt).Split(',');
            var oficinasList = new JArray();
            foreach (var oficina in oficinasArray)
            {
                oficinasList.Add(new JObject { ["oficina"] = oficina.Trim() });
            }
    
            // Construir el objeto final
            var requestObject = new JObject
                {
                ["usuario"] = "scc",
                ["password"] = "u$17X5rSrTan-U'",
                ["libreria"] = libreria,
                ["area"] = area,
                ["oficinas"] = oficinasList,
                //["fechaPosteo"] = "2025-07-01"
                //["fechaPosteo"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd")
                ["fechaPosteo"] = DateTime.Now.ToString("yyyy-MM-dd")
            };
    
            // Serializar a JSON, con formato indentado
            return requestObject;
        }
        
        public static JObject CrearJson(string libreria, string area,string oficianas,string fechaPosteo)
        {
            // Separar oficinas y crear la lista de objetos
            var oficinasArray = oficianas.Split(',');
            var oficinasList = new JArray();
            foreach (var oficina in oficinasArray)
            {
                oficinasList.Add(new JObject { ["oficina"] = oficina.Trim() });
            }
    
            // Construir el objeto final
            var requestObject = new JObject
                {
                ["usuario"] = "scc",
                ["password"] = "9t!QHxNRWi(Z8)s",
                ["libreria"] = libreria,
                ["area"] = area,
                ["oficinas"] = oficinasList,
                ["fechaPosteo"] = fechaPosteo
            };
    
            // Serializar a JSON, con formato indentado
            return requestObject;
        }
        
             public static JObject CrearJson(string libreria, string area, DataTable dt)
        {   
            // Separar oficinas y crear la lista de objetos
            var oficinasArray = getOficinas(dt).Split(',');
            var oficinasList = new JArray();
            foreach (var oficina in oficinasArray)
            {
                oficinasList.Add(new JObject { ["oficina"] = oficina.Trim() });
            }
            // Construir el objeto final
            var requestObject = new JObject
                {
                ["usuario"] = "scc",
                ["password"] = "u$17X5rSrTan-U'",
                ["libreria"] = libreria,
                ["area"] = area,
                ["oficinas"] = oficinasList,
                //["fechaPosteo"] = "2025-07-01"
                //["fechaPosteo"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd")
                ["fechaPosteo"] = DateTime.Now.ToString("yyyy-MM-dd")
            };
            // Serializar a JSON, con formato indentado
            return requestObject;
        }
        
        public static DataTable BuscarYModificarAplica(DataTable dt, string b_banco)
        {
            if (dt == null || string.IsNullOrEmpty(b_banco))
                return dt;
    
            foreach (DataRow row in dt.Rows)
            {
                // comparacion exacta, puedes usar .ToString().Equals(b_banco, StringComparison.OrdinalIgnoreCase) si quieres ignorar mayúsculas/minúsculas
                if (row["Banco"] != DBNull.Value && row["Banco"].ToString() == b_banco)
                {
                    row["Aplica"] = "x";
                }
            }
            return dt;
        }
        public static string getOficinas(DataTable dt)
        {
            if (dt == null || !dt.Columns.Contains("Aplica") || !dt.Columns.Contains("Abreviatura"))
                return string.Empty;
    
            var abreviaturas = new StringBuilder();
    
            foreach (DataRow row in dt.Rows)
            {
                if (row["Aplica"] != DBNull.Value && row["Aplica"].ToString().Trim().ToLower() == "x")
                {
                    if (row["Abreviatura"] != DBNull.Value && !string.IsNullOrWhiteSpace(row["Abreviatura"].ToString()))
                    {
                        if (abreviaturas.Length > 0)
                            abreviaturas.Append(",");
                        abreviaturas.Append(row["Abreviatura"].ToString().Trim());
                    }
                }
            }
    
            return abreviaturas.ToString();
        }
        
        public static Validacion BuscarMontoCargoPorOficina(JToken input, string oficinaBuscada)
        {   
            Validacion v = new Validacion();
            if (input == null || string.IsNullOrEmpty(oficinaBuscada))
            {
                v.Celda = "SEMAFORO";
                v.Retorno = "No se encontro la oficina";
                return v;
            }
            
            var registro = input.FirstOrDefault(x => 
                x["oficina"] != null &&
                string.Equals((string)x["oficina"], oficinaBuscada, StringComparison.OrdinalIgnoreCase));
    
            if (registro != null && registro["montoCargo"] != null)
            {
                v.Retorno =  registro["montoCargo"].Value<decimal>().ToString();
                v.Celda = "MONTO SCC";
                return v;
            }
    
            v.Celda = "SEMAFORO";
            v.Retorno = "No se encontro la oficina";
            return v;
        }
        
        public static string BuscarAbreviaturaPorBanco(DataTable dt, string bancoBuscado, string valorAplica)
        {
            if (dt == null || string.IsNullOrEmpty(bancoBuscado) || string.IsNullOrEmpty(valorAplica))
                return null;
    
            foreach (DataRow row in dt.Rows)
            {
                if (row["Banco"] != null && row["Aplica"] != null && row["Abreviatura"] != null)
                {
                    if (string.Equals(row["Banco"].ToString(), bancoBuscado, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(row["Aplica"].ToString(), valorAplica, StringComparison.OrdinalIgnoreCase))
                    {
                        return row["Abreviatura"].ToString();
                    }
                }
            }
            return null;
        }
        
        public static string ObtenerCodigoPorNombre(string nombre)
        {
            if (string.IsNullOrWhiteSpace(nombre)) return null;
    
            switch (nombre.Trim().ToUpper())
            {
                case "MULTIVALORES":
                    return "29-MULTIVA (PV)";
                case "BANAMEX":
                    return "51-BANAMEX (PV)";
                case "BAJIO":
                    return "52-BANCO DEL BAJIO (PV)";
                case "SANTANDER":
                    return "53-SANTANDER (PV)";
                case "MIXUP":
                    return "55-MIXUP (PV)";
                case "BANORTE":
                    return "58-BANORTE (PV)";
                case "DATALOGIC":
                    return "68-DATALOGIC (PV)";
                case "BANJERCITO":
                    return "70-BANJERCITO (PV)";
                case "AFIRME":
                    return "74-AFIRME (PV)";
                case "BANCOPPEL":
                    return "79-BANCOPPEL (PV)";
                case "COPPEL":
                    return "84-COPPEL (PV)";
                case "CI BANCO":
                    return "93-CI BANCO (PV)";
                case "OXXO":
                    return "95-OXXO (PV)";
                default:
                    return null;
            }
        }

    
        public static async Task<JArray> PostCobranzaYObtenerOficinasAsync(string libreria, string area, DataTable dt)
        {
            ILogger logger = null;
            try
            {
                // Validar parámetros de entrada
                if (string.IsNullOrEmpty(libreria) || string.IsNullOrEmpty(area) || dt == null || dt.Rows.Count == 0)
                {
                    logger?.LogWarning("Parámetros de entrada inválidos: libreria={Libreria}, area={Area}, dt tiene filas={TieneFilas}", 
                        libreria, area, dt?.Rows.Count > 0);
                    return new JArray();
                }
        
                // Construir el JSON request
                var oficinasStr = getOficinas(dt);
                if (string.IsNullOrEmpty(oficinasStr))
                {
                    logger?.LogWarning("No se pudieron obtener oficinas del DataTable");
                    return new JArray();
                }
        
                var oficinasArray = oficinasStr.Split(',');
                var oficinasList = new JArray();
                foreach (var oficina in oficinasArray)
                {
                    oficinasList.Add(new JObject { ["oficina"] = oficina.Trim() });
                }
        
                var requestObject = new JObject
                {
                    ["usuario"] = "scc",
                    ["password"] = "u$17X5rSrTan-U'",
                    ["libreria"] = libreria,
                    ["area"] = area,
                    ["oficinas"] = oficinasList,
                    ["fechaPosteo"] = DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd")
                };
        
                string jsonRequest = requestObject.ToString();
                logger?.LogInformation("Request JSON: {JsonRequest}", jsonRequest);
        
                // Permitir TLS 1.2 y certificados no válidos (necesario para servidores internos)
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls13;
                // Descomentar si hay problemas con certificados
                ServicePointManager.ServerCertificateValidationCallback += (sender, cert, chain, sslPolicyErrors) => true;
        
                string url = "https://10.205.72.113/consultacobranza/consultacobranza";
                using (var client = new HttpClient(new HttpClientHandler { UseDefaultCredentials = true }))
                {
                    client.Timeout = TimeSpan.FromSeconds(30); // Aumentar timeout si es necesario
                    
                    var content = new StringContent(jsonRequest, Encoding.UTF8, "application/json");
                    var response = await client.PostAsync(url, content);
                    
                    // Registrar código de estado HTTP
                    logger?.LogInformation("Código de estado HTTP: {StatusCode}", response.StatusCode);
                    
                    // Verificar si la respuesta fue exitosa
                    if (!response.IsSuccessStatusCode)
                    {
                        logger?.LogError("Error HTTP: {StatusCode} - {ReasonPhrase}", 
                            response.StatusCode, response.ReasonPhrase);
                        return new JArray();
                    }
        
                    string responseJson = await response.Content.ReadAsStringAsync();
                    logger?.LogInformation("Response JSON: {ResponseJson}", responseJson);
        
                    // Extraer oficinas como hacía GetValidOficinasArray
                    try
                    {
                        JObject obj = JObject.Parse(responseJson);
                        
                        // Verificar la estructura completa del JSON
                        logger?.LogInformation("Estructura JSON recibida: {JsonKeys}", 
                            string.Join(", ", obj.Properties().Select(p => p.Name)));
                        
                        // Buscar la ruta exacta a oficinas (puede variar)
                        JToken oficinasToken = obj.SelectToken("data.oficinas");
                        if (oficinasToken == null)
                        {
                            // Intentar otras rutas posibles
                            oficinasToken = obj.SelectToken("$.oficinas");
                            if (oficinasToken == null)
                                oficinasToken = obj.SelectToken("$..oficinas").FirstOrDefault();
                        }
                        
                        if (oficinasToken != null && oficinasToken.Type == JTokenType.Array)
                        {
                            return (JArray)oficinasToken;
                        }
                        else
                        {
                            logger?.LogWarning("No se encontró el array de oficinas en la respuesta JSON");
                        }
                    }
                    catch (Exception ex)
                    {
                        logger?.LogError(ex, "Error al procesar el JSON de respuesta");
                    }
                }
            }
            catch (HttpRequestException ex)
            {
                logger?.LogError(ex, "Error de conexión HTTP");
            }
            catch (TaskCanceledException ex)
            {
                logger?.LogError(ex, "Timeout en la petición HTTP");
            }
            catch (Exception ex)
            {
                logger?.LogError(ex, "Error general al consumir el servicio");
            }
            
            // Si hay errores, retorna array vacío
            return new JArray();
        }
        
	}
    
    public class Validacion
    {
        public string Celda { get; set; }
        public string Retorno { get; set; }
    }
}

