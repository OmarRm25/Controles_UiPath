using System;
using System.Collections.Generic;
using System.Data;
using ID42_Control60._1_E3.ObjectRepository;
using UiPath.Core;
using UiPath.Core.Activities.Storage;
using UiPath.Excel;
using UiPath.Excel.Activities;
using UiPath.Excel.Activities.API;
using UiPath.Excel.Activities.API.Models;
using UiPath.Orchestrator.Client.Models;
using UiPath.UIAutomationNext.API.Contracts;
using UiPath.UIAutomationNext.API.Models;
using UiPath.UIAutomationNext.Enums;

namespace ID42
{
    public class Utils
    {
        // Retorna el lunes y domingo de la semana ISO dada
        public static Tuple<DateTime, DateTime> RangoSemana(string semanaStr, string yearStr)
        {
            int semana = int.Parse(semanaStr);
            int year = int.Parse(yearStr);
            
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

        // Convierte una letra de columna (ej: "A", "F", "AB") a su número (ej: 1, 6, 28)
        public static int NumberColumn(string columnLetter)
        {
            int result = 0;
            for (int i = 0; i < columnLetter.Length; i++)
            {
                result *= 26;
                // Elimina sensibilidad a mayúsculas
                result += columnLetter.ToUpper()[i] - 'A' + 1;
            }
            return result;
        }

        // Convierte un número de columna (ej: 1, 6, 28) a su letra ("A", "F", "AB")
        public static string LetterColumn(int columnNumber)
        {
            string result = "";
            while (columnNumber > 0)
            {
                columnNumber--;
                result = (char)('A' + (columnNumber % 26)) + result;
                columnNumber /= 26;
            }
            return result;
        }
        
    }
}