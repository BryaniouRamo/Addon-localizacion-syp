using System;
using System.Collections.Generic;
using System.Xml;
using Ats.Entities;
using Ats.Utils;
using SAPbouiCOM.Framework;
using System.Threading;
using System.Windows.Forms;
using Application = SAPbouiCOM.Framework.Application;
using System.IO;

namespace Ats
{
    [FormAttribute("Ats.Form1", "Form1.b1f")]
    class Form1 : UserFormBase
    {
        public Form1()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_0").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_1").Specific));
            this.StaticText2 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_2").Specific));
            this.StaticText3 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_3").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("Item_4").Specific));//fecha inicio
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("Item_5").Specific));//fecha fin
            this.EditText2 = ((SAPbouiCOM.EditText)(this.GetItem("Item_6").Specific));
            this.EditText3 = ((SAPbouiCOM.EditText)(this.GetItem("Item_7").Specific));
            //string userName = ("C:\\Users\\emcontabilidad.SAPPARAPYMES\\Desktop\\PruebaATS");
            /*string userName = (("C:\\Users\\" + System.Environment.UserName)
                        + "\\Documents\\LVS\\ATS");*/
            /*string userName = (("C:\\Users\\" + System.Environment.UserName)
                        + ".SAPPARAPYMES\\Documents\\LVS\\ATS");*/
            string userName = (("C:\\Users\\" + System.Environment.UserName)
                        + "\\Documents\\LVS\\ATS");
            this.EditText3.Value = userName;
            System.IO.Directory.CreateDirectory(this.EditText3.Value);

            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_8").Specific));
            this.Button0.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button0_ClickBefore);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_9").Specific));
            this.Button1.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button1_ClickBefore);
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.StaticText StaticText0;

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.StaticText StaticText2;
        private SAPbouiCOM.StaticText StaticText3;
        private SAPbouiCOM.EditText EditText0;//fecha inicio
        private SAPbouiCOM.EditText EditText1;//fecha fin
        private SAPbouiCOM.EditText EditText2;
        private SAPbouiCOM.EditText EditText3;
        private SAPbouiCOM.Button Button0;

        private void Button0_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {

                Iva iva = new Iva();
                string anio = EditText0.Value.Substring(0, 4);
                string mesFin = EditText1.Value.Substring(4, 2);
                string fileName = EditText2.Value;
                string path = EditText3.Value;

                Application.SBO_Application.StatusBar.SetText("Iniciando proceso...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                iva.getDatosGenerales(anio, mesFin);

                Application.SBO_Application.StatusBar.SetText("Generando datos compras...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                iva.getDatosCompras(EditText0.Value, EditText1.Value);

                Application.SBO_Application.StatusBar.SetText("Generando datos ventas y exportaciones...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                iva.getDatosVentasTodas(EditText0.Value, EditText1.Value);

                Application.SBO_Application.StatusBar.SetText("Generando datos anulados...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                iva.getDatosAnulados(EditText0.Value, EditText1.Value);

                Application.SBO_Application.StatusBar.SetText("Armando estructura...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                iva.generarXml(iva, fileName, path);

                Application.SBO_Application.StatusBar.SetText("ATS creado exitosamente", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                Application.SBO_Application.MessageBox("ATS creado exitosamente");

            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox(ex.Message);
            }


        }

        private SAPbouiCOM.Button Button1;
        
        private void Button1_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                Thread t = new Thread((ThreadStart)(() =>
                {
                    FolderBrowserDialog folderBrowserDialog1 = new FolderBrowserDialog();
                    using (var aux = new Form() { TopMost = true })
                    {
                        if (folderBrowserDialog1.ShowDialog(aux) != DialogResult.Cancel)
                        {
                            EditText3.Value = folderBrowserDialog1.SelectedPath;
                        }
                    }
                    System.Windows.Forms.Application.ExitThread();
                }));

                if (t.ThreadState == ThreadState.Unstarted)
                {
                    t.SetApartmentState(ApartmentState.STA);
                    t.Start();
                }
                else
                {
                    t.Start();
                    t.Join();
                }

                while (t.ThreadState == ThreadState.Running)
                {
                    System.Windows.Forms.Application.DoEvents();
                }

            }
            catch (Exception ex)
            {
            }

        }

    }
}