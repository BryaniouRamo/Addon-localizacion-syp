using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;

namespace Ats.Utils
{
    public class Database
    {
        //public const string CNN_STRING = "Server=hanab1:30015;UserID=SYSTEM;Password=B1Admin$";
        //public const string CNN_STRING = "Server=sapharyc:30015;UserID=B1ADMIN;Password=7SkyOne*MDMwZmQwMD";
        //public const string CNN_STRING = "Server=saphaworldwide:30015;UserID=b1admin;Password=7SkyOne*MGZkMjA4MG";
        //public const string CNN_STRING = "Server=192.168.40.10:30013;UserID=SAPSYSTEM;Password=m1N3R1554+";
        //public const string CNN_STRING = "Server=saphasalvacero:30015;UserID= B1ADMIN;Password= 7SkyOne*NTZjOWRkOT";
        //public const string CNN_STRING = "Server=sap.empaqplast.com:30015;UserID=SYSTEM;Password=B1Admin$";
        //public const string CNN_STRING = "Server=cobrafacildb01:30015;UserID=SYSTEM;Password=B1Admin$";
        //public const string CNN_STRING = "Server=loverm1db01:30015;UserID=SYSTEM;Password=SYSL0v3r/";
        //public const string CNN_STRING = "Server=gigasmiadb010:30015;UserID=PBP_DBADM;Password=toCrat8oswlpostEs";
        //public const string CNN_STRING = "Server=NDB@192.168.40.10:30013;UserID=SAPSYSTEM;Password=M1n3r1554+";
        public static string DB_NAME = Application.SBO_Application.Company.DatabaseName;
    }
}
