using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Xml;
using Ats.Utils;
using Sap.Data.Hana;
using SAPbouiCOM.Framework;

namespace Ats
{
    [FormAttribute("Ats.AutorizacionForm", "AutorizacionForm.b1f")]
    class AutorizacionForm : UserFormBase
    {
        public AutorizacionForm()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_0").Specific));
            this.Button0.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button0_ClickBefore);
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_1").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.Button Button0;
        private SAPbobsCOM.Company oCompany;

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.StaticText StaticText0;

        private void Button0_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            Application.SBO_Application.StatusBar.SetText("Iniciando proceso...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

            oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();

            try
            {

                

                //consultar y actualizar facturas
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                //select * from "MERQUIMIA_PRO"."LVS_DOCUMENTOS_NOAUT" where "U_SYP_NROAUTO" IS NOT NULL order by 6 desc;
                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='18' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                var xmlObject = oRecordSet.GetAsXML();
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                string[] columnas = { "U_SYP_MDTD", "U_SYP_SERIESUC", "U_SYP_MDSD", "U_SYP_MDCD", "U_SYP_NROAUTO" };
                int contador = 0;
                foreach (XmlNode node in nodes)
                {
                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando Facturas... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }

                //consultar y actualizar notas de creadito

                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='04' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                xmlObject = oRecordSet.GetAsXML();
                xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                nodes = xmlDoc.GetElementsByTagName("row");
                contador = 0;
                foreach (XmlNode node in nodes)
                {
                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando notas de credito... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }

                //consultar y actualizar retenciones

                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='07' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                xmlObject = oRecordSet.GetAsXML();
                xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                nodes = xmlDoc.GetElementsByTagName("row");
                contador = 0;
                foreach (XmlNode node in nodes)
                {
                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando Retenciones... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }

                //consultar y actualizar reembolsos

                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='41' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                xmlObject = oRecordSet.GetAsXML();
                xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                nodes = xmlDoc.GetElementsByTagName("row");
                contador = 0;
                foreach (XmlNode node in nodes)
                {
                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando Reembolsos... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

                }


                //consultar y actualizar guia de remision
                //consultar y actualizar facturas

                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='06' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                xmlObject = oRecordSet.GetAsXML();
                xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                nodes = xmlDoc.GetElementsByTagName("row");
                contador = 0;
                foreach (XmlNode node in nodes)
                {
                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando guias de remision... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }

                //Liquidacion de Compra 

                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"LVS_DOCUMENTOS_NOAUT\" WHERE \"U_SYP_MDTD\"='03' and \"U_SYP_NROAUTO\" is not null ORDER BY \"DocDate\" DESC LIMIT 2000");

                xmlObject = oRecordSet.GetAsXML();
                xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                nodes = xmlDoc.GetElementsByTagName("row");
                contador = 0;
                foreach (XmlNode node in nodes)
                {

                    contador++;
                    DocumentUtils.createDocument(oCompany, node.SelectSingleNode(columnas[4]).InnerText, node.SelectSingleNode(columnas[1]).InnerText, node.SelectSingleNode(columnas[2]).InnerText, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);
                    Application.SBO_Application.StatusBar.SetText($"Consultando Liquidacion de compras... {contador} de {nodes.Count}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

                }

                Application.SBO_Application.StatusBar.SetText("Proceso completado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                Application.SBO_Application.MessageBox("El proceso ha terminado exitosamente");

            }
            catch (Exception ex)
            {

                Application.SBO_Application.StatusBar.SetText($"SRI intermitente: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }
    }
}
