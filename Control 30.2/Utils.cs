using System;
using System.Text.RegularExpressions;
using System.Net.Mail;
namespace UtilCustom
{
	public class Utils
	{
        /// <summary>
        /// Valida si una cadena de texto es numérica (entera o decimal, con signo opcional).
        /// </summary>
        /// <param name="input">Cadena a validar.</param>
        /// <returns>True si la cadena es numérica, false en caso contrario.</returns>
        public static bool EsNumerica(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return false;
    
            double resultado;
            return double.TryParse(input, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out resultado);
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
        
        public static string GetNumericPart(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;
    
            var match = Regex.Match(input, @"\d+");
            return match.Success ? match.Value : string.Empty;
        }
        
        public static string FormatearCadena(string texto)
        {
            if (texto.StartsWith("-"))
            {
                // Ya tiene el guion al inicio, se retorna igual
                return texto;
            }
            else if (texto.EndsWith("-"))
            {
                // Toma la parte antes del guion y antepone el guion
                return "-" + texto.TrimEnd('-');
            }
            else
            {
                // No tiene guion, retorna igual
                return texto;
            }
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
	}
}