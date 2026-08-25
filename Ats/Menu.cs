using System;
using System.Collections.Generic;
using System.Text;
using SAPbouiCOM.Framework;

namespace Ats
{
    class Menu
    {
        public void AddMenuItems()
        {
            SAPbouiCOM.Menus oMenus = null;
            SAPbouiCOM.MenuItem oMenuItem = null;

            string sPath = System.Windows.Forms.Application.StartupPath;

            oMenus = Application.SBO_Application.Menus;

            SAPbouiCOM.MenuCreationParams oCreationPackage = null;
            oCreationPackage = ((SAPbouiCOM.MenuCreationParams)(Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)));
            oMenuItem = Application.SBO_Application.Menus.Item("43520"); // moudles'

            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
            oCreationPackage.UniqueID = "Ats";
            oCreationPackage.String = "Addon Localización Ramo EC";
            oCreationPackage.Enabled = true;
            oCreationPackage.Position = -1;
            oCreationPackage.Image = sPath + @"\\logocabramo16.png";
            

            oMenus = oMenuItem.SubMenus;
            

            try
            {
                //  If the manu already exists this code will fail
                oMenus.AddEx(oCreationPackage);
            }
            catch (Exception e)
            {

            }

            try
            {
                // Get the menu collection of the newly added pop-up item
                oMenuItem = Application.SBO_Application.Menus.Item("Ats");
                oMenus = oMenuItem.SubMenus;

               

                // Create s sub menu
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                oCreationPackage.UniqueID = "Ats.Form1";
                oCreationPackage.String = "Generador ATS";
                oMenus.AddEx(oCreationPackage);

                

                // Create s sub menu
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                oCreationPackage.UniqueID = "Ats.CargaXML";
                oCreationPackage.String = "Carga XML";
                oMenus.AddEx(oCreationPackage);
            }
            catch (Exception er)
            { //  Menu already exists
                Application.SBO_Application.SetStatusBarMessage("Menu Already Exists", SAPbouiCOM.BoMessageTime.bmt_Short, true);
            }
        }

        public void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            
            try
            {
                if (pVal.BeforeAction && pVal.MenuUID == "Ats.Form1")
                {
                    Form1 activeForm = new Form1();
                    activeForm.Show();
                }
                if (pVal.BeforeAction && pVal.MenuUID == "Ats.AutorizacionForm")
                {
                    AutorizacionForm activeForm = new AutorizacionForm();
                    activeForm.Show();
                }
                if (pVal.BeforeAction && pVal.MenuUID == "Ats.CargaXML")
                {
                    Application.SBO_Application.StatusBar.SetText($"Cargando formulario", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    CargaXML activeForm = new CargaXML();
                    activeForm.Show();
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox(ex.ToString(), 1, "Ok", "", "");
            }
        }

    }
}