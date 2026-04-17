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
	}
}

