using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static Focas1;

namespace TelerikWinFormsApp5.Functions
{
    internal class FocasGeneral
    {
        internal static int GetErrCode(ushort libHndl)
        {
            ODBERR oDBERR = new ODBERR();
            cnc_getdtailerr(libHndl, oDBERR);
            return oDBERR.err_no;
        }
        internal static ushort GetLibHndl(string ip)
        {
            focas_ret ret = (focas_ret)cnc_allclibhndl3(ip, 8193, 1, out ushort libHndl);
            if (ret != 0)
            { throw new Exception(); }
            return libHndl;
        }
        internal static void AutoGetFreeLibHndlModel(string ip, Action<ushort> work)
        {
            ushort libHndl = GetLibHndl(ip);
            work(libHndl);
            cnc_freelibhndl(libHndl);
        }
    }
}
