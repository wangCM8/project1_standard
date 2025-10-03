using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace TelerikWinFormsApp5.Functions
{
    internal static class Performance
    {
        private static DateTime _startDate;
        public static DateTime StartDate
        {
            get => _startDate;
            set
            {
                _startDate = value;
                SqlStartDate = value.ToString("yyyy-MM-dd HH:mm:ss.fff");
            }
        }
        private static DateTime _endDate;
        public static DateTime EndDate
        {
            get => _endDate;
            set
            {
                _endDate = value;
                SqlEndDate = value.ToString("yyyy-MM-dd HH:mm:ss.fff");
            }
        }
        public static string SqlStartDate { get; private set; }
        public static string SqlEndDate { get; private set; }
        public static string[] Names { get; set; }
        public static Dictionary<string, int> ExpectedQuantitiesByName { get; set; } = new Dictionary<string, int>();

    }
}
