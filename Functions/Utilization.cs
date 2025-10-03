using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace TelerikWinFormsApp5.Functions
{
    internal class Utilization
    {
        internal double[] Percent = new double[5];
        internal double[] Time = new double[5];
        internal double NoDataPercent = new double();
        internal double NoDataTime = new double();
        internal double Util_Percent;
        internal static DataTable DataTable = new DataTable();
        internal static string Machines = "";
        internal static string StartDate = "";
        internal static string EndDate = "";
        internal static string StartTime = "";
        internal static string EndTime = "";
        internal static string RestTime = "";
    }
    //class UtilList
    //{
    //    ushort MachineNo;
    //    ushort StaffNo;
    //    DateTime Time;
    //    uint ProgramNo;
    //    sbyte State;
    //    uint PartCount;
    //}
}
