using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using Ats.Utils;
using Sap.Data.Hana;
using SAPbouiCOM.Framework;
using Ats.Entities;

namespace Ats
{
    public class Program
    {

        static List<Parametro> Parametros;

        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                Application oApp = null;
                Parametros = new List<Parametro>();

                if (args.Length < 1) oApp = new Application("0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056");
                else oApp = new Application(args[0]);

                Menu MyMenu = new Menu();
                MyMenu.AddMenuItems();

                oApp.RegisterMenuEventHandler(MyMenu.SBO_Application_MenuEvent);
                Application.SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);

                oApp.Run();
            }
            catch (Exception ex)
            {
                SAPbouiCOM.Framework.Application.SBO_Application.StatusBar.SetText("Error" + "-" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }



        static void SBO_Application_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            switch (EventType)
            {
                case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                    //Exit Add-On
                    System.Windows.Forms.Application.Exit();
                    break;
                case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                    break;
                case SAPbouiCOM.BoAppEventTypes.aet_FontChanged:
                    break;
                case SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged:
                    break;
                case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                    break;
                default:
                    break;
            }
        }


    }
}
