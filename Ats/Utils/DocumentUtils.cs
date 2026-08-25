using SAPbobsCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using Sap.Data.Hana;
using System.Xml;

namespace Ats.Utils
{
    public class DocumentUtils
    {
        public static void updateDocument(SAPbobsCOM.Company oCompany, string docEntry, string autorizacion, string tipoDocumento)
        {
            try
            {
                string campoSRI = "U_SYP_ERR_SRI";
                string campoFecha = "U_SYP_FECHAUTOR";
                SAPbobsCOM.Documents oDocument = null;
                //oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                switch (tipoDocumento)
                {
                    case "venta":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                            ; break;
                        }
                    case "nc":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                            ; break;
                        }
                    case "retencion":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                            ; break;
                        }
                    case "liquidacion":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                            campoSRI = "U_SYP_NROAUTO_LC";
                            ; break;
                        }
                    case "guia1":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                            ; break;
                        }
                    case "guia2":
                        {

                            oDocument = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
                            ; break;
                        }
                }
                if (oDocument != null)
                {
                    if (oDocument.GetByKey(int.Parse(docEntry)) == true)
                    {


                        //ver los querys de cada tipo de documento y ahi consultar y llenar cada archivo
                        string fecha;

                        string respuesta = "";// AutorizacionSRI.VerAutorizacion(autorizacion,out fecha);
                        if (respuesta != null)
                        {
                            oDocument.UserFields.Fields.Item(campoSRI).Value = respuesta;
                            // oDocument.UserFields.Fields.Item(campoFecha).Value = fecha.Substring(0,10);
                            int flag = 0;

                            flag = oDocument.Update();

                            if (flag != 0)
                            {

                                int irrcode;

                                string errmsg;

                                oCompany.GetLastError(out irrcode, out errmsg);
                                //log.Error("Error al actualizar pago:  " + irrcode + "--" + errmsg);

                            }

                        }

                    }
                }



            }
            catch (Exception ex)
            {
                //log.Error("Error al agregar transaccion en sap:  " + ex.Message + "--" + ex.StackTrace);
                throw ex;
            }


        }
        public static void createDocument(SAPbobsCOM.Company oCompany, string claveAcceso, string establecimiento, string puntoEmision, string secuencial, string tipoDocumento)
        {
            try
            {
                string codigo, autorizacion;
                DateTime fechaAutorizacion;
                string respuesta = AutorizacionSRI.VerAutorizacion(claveAcceso, out codigo, out autorizacion, out fechaAutorizacion);
                if (respuesta != null && codigo == "200")
                {
                    GeneralService oGeneralService;
                    CompanyService oCompService;

                    GeneralData oGeneralData;

                    GeneralData oChild;

                    GeneralDataCollection oChildren;

                    GeneralDataParams oGeneralParams;

                    oCompService = oCompany.GetCompanyService();

                    oCompany.StartTransaction();

                    oGeneralService = oCompService.GetGeneralService("LVS_REG_FE");

                    oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(GeneralServiceDataInterfaces.gsGeneralData);

                    //Setting Data to Master Data Table Fields

                    oGeneralData.SetProperty("Code", tipoDocumento + "-" + establecimiento + puntoEmision + secuencial);
                    oGeneralData.SetProperty("Name", tipoDocumento + "-" + establecimiento + puntoEmision + secuencial);


                    oGeneralData.SetProperty("U_LVS_AUT", autorizacion);
                    oGeneralData.SetProperty("U_LVS_RESP", respuesta);
                    oGeneralData.SetProperty("U_LVS_FECH", fechaAutorizacion);
                    oGeneralData.SetProperty("U_LVS_CLAV", claveAcceso);


                    //Attempt to Add the Record

                    oGeneralService.Add(oGeneralData);



                    if (oCompany.InTransaction)
                    {
                        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                    }

                }



            }
            catch (Exception ex)
            {
                //log.Error("Error al agregar transaccion en sap:  " + ex.Message + "--" + ex.StackTrace);
                throw ex;
            }


        }

        public static string ObtenerCarpeta(string codigo, SAPbobsCOM.Company oCompany)
        {
            string query = "SELECT * FROM " + Database.DB_NAME + ".\"@LVS_FE_CAR\" where \"Code\" = '" + codigo + "'";
            string path = "C:\\Users\\" + System.Environment.UserName + "\\Documents\\LVS\\FacturacionElectronica\\" + codigo;

            SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery(query);
            var xmlObject = oRecordSet.GetAsXML();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(xmlObject);
            XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");
            foreach (XmlNode node in nodes)
            {

                path = node.SelectSingleNode("U_LVS_CARP").InnerText;

            }

            Directory.CreateDirectory(path);
            return path;
        }

        public static void ProcesarDocumento(string vista, string codigo, string path, SAPbobsCOM.Company oCompany, string tipoDocumento)
        {
            // Nro Autorizacion
            string query = "SELECT \"ObjType\" FROM " + Database.DB_NAME + "." + vista + " WHERE XML IS NOT NULL AND \"DocEntry\" = " + codigo;
            SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery(query);

            var xmlObject = oRecordSet.GetAsXML();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(xmlObject);
            XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

            foreach (XmlNode node in nodes)
            {
                AutorizarDocumento(oCompany, node.SelectSingleNode("ObjType").InnerText, codigo);
            }

            // Crear archivo
            query = "SELECT * FROM " + Database.DB_NAME + "." + vista + " WHERE XML IS NOT NULL AND \"DocEntry\" = " + codigo;

            oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery(query);

            xmlObject = oRecordSet.GetAsXML();
            xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(xmlObject);
            nodes = xmlDoc.GetElementsByTagName("row");

            string[] columnas = { "DocEntry", "DocNum", "Numeracion", "ObjType", "XML" };

            foreach (XmlNode node in nodes)
            {
                if (node.SelectSingleNode(columnas[4]).InnerText.Length != 0)
                {
                    File.WriteAllText(path + @"\" + node.SelectSingleNode(columnas[2]).InnerText + ".xml", node.SelectSingleNode(columnas[4]).InnerText);
                    ActualizarDocumento(oCompany, node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[0]).InnerText);

                    string query2 = "SELECT * FROM \"" + Database.DB_NAME + "\".\"@LVS_FE_CAB\" WHERE \"Code\" = '" + node.SelectSingleNode(columnas[2]).InnerText + "'";

                    SAPbobsCOM.Recordset oRecordSet2 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    oRecordSet2.DoQuery(query2);


                    if (oRecordSet2.RecordCount > 0)
                    {
                        SAPbobsCOM.GeneralService oGeneralService = oCompany.GetCompanyService().GetGeneralService("LVS_REG_FE");
                        SAPbobsCOM.GeneralDataParams oGeneralParams = (SAPbobsCOM.GeneralDataParams)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                        oGeneralParams.SetProperty("Code", node.SelectSingleNode(columnas[2]).InnerText);
                        SAPbobsCOM.GeneralData oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                        oGeneralData.SetProperty("U_LVS_CLAV", String.Empty);
                        oGeneralData.SetProperty("U_LVS_AUT", String.Empty);
                        oGeneralData.SetProperty("U_LVS_FECH", String.Empty);
                        oGeneralData.SetProperty("U_LVS_RESP", String.Empty);
                        oGeneralService.Update(oGeneralData);
                    }
                    else
                    {
                        SAPbobsCOM.GeneralService oGeneralService = oCompany.GetCompanyService().GetGeneralService("LVS_REG_FE");
                        SAPbobsCOM.GeneralData oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                        oGeneralData.SetProperty("Code", node.SelectSingleNode(columnas[2]).InnerText);
                        oGeneralData.SetProperty("Name", node.SelectSingleNode(columnas[2]).InnerText);
                        oGeneralService.Add(oGeneralData);
                    }

                }
            }
        }

        public static void ActualizarDocumento(SAPbobsCOM.Company SBOCompany, string objtype, string docentry)
        {
            SAPbobsCOM.Documents oDocumento = null;
            SAPbobsCOM.StockTransfer otransfer = null;

            int ValRet = 0;
            string MsgRet = "";
            switch (objtype)
            {
                case "13":
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));

                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "14":
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "18":
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "15":
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "0333":
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "67":
                    {
                        otransfer = (SAPbobsCOM.StockTransfer)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
                        otransfer.GetByKey(int.Parse(docentry));
                        otransfer.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = otransfer.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(otransfer);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;
            }

        }

        public static void AutorizarDocumento(SAPbobsCOM.Company SBOCompany, string objtype, string docentry)
        {
            SAPbobsCOM.Documents oDocumento = null;
            SAPbobsCOM.StockTransfer otransfer = null;

            int ValRet = 0;
            string MsgRet = "";
            switch (objtype)
            {
                case "13"://Factura o ND
                    {
                        StringBuilder s = new StringBuilder();
                        s.Append("SELECT ( ");
                        s.Append("to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("|| '01'|| i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("|| i1.\"U_SYP_MDCD\"|| right (i1.\"U_SYP_MDCD\",8)||'1' || ( ");
                        s.Append("SELECT \"" + Database.DB_NAME + "\".\"MODULO11\" (to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("|| '01'||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("|| i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1') FROM DUMMY ) ");
                        s.Append(") as VALOR from \"" + Database.DB_NAME + "\".OADM i0, \"" + Database.DB_NAME + "\".OINV i1 ");
                        s.Append("inner join \"" + Database.DB_NAME + "\".\"@SYP_NUMDOC\" i2 on i2.\"Code\"= i1.\"U_SYP_MDTD\" ");
                        s.Append("and i2.\"U_SYP_NDCE\" = i1.\"U_SYP_SERIESUC\" and i2.\"U_SYP_NDSD\"= i1.\"U_SYP_MDSD\" ");
                        s.Append("and i2.\"U_SYP_NDAI\"='Y' where (i1.\"U_SYP_PROCESADO\" is null or i1.\"U_SYP_PROCESADO\" = '') ");
                        s.Append("AND i2.\"U_SYP_NDFE\"='Y' and i1.\"DocEntry\" = " + docentry + "; ");
                        string queryA = s.ToString();

                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet.DoQuery(queryA);

                        string NumAutorizacion = "";

                        var xmlObject = oRecordSet.GetAsXML();
                        XmlDocument xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            NumAutorizacion = node.SelectSingleNode("VALOR").InnerText;
                        }

                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_NROAUTO").Value = NumAutorizacion;
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "14"://NC
                    {
                        StringBuilder s = new StringBuilder();
                        s.Append("SELECT ( ");
                        s.Append("to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("|| i1.\"U_SYP_MDTD\"|| i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("|| i1.\"U_SYP_MDCD\"|| right (i1.\"U_SYP_MDCD\",8) ||'1' || ( ");
                        s.Append("SELECT \"" + Database.DB_NAME + "\".\"MODULO11\" (to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("|| i1.\"U_SYP_MDTD\"||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("|| i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1') FROM DUMMY ) ) as VALOR ");
                        s.Append("from \"" + Database.DB_NAME + "\".OADM i0, \"" + Database.DB_NAME + "\".ORIN i1 ");
                        s.Append("inner join \"" + Database.DB_NAME + "\".\"@SYP_NUMDOC\" i2 on i2.\"Code\"= i1.\"U_SYP_MDTD\" ");
                        s.Append("and i2.\"U_SYP_NDCE\" = i1.\"U_SYP_SERIESUC\" and i2.\"U_SYP_NDSD\"=i1.\"U_SYP_MDSD\" and i2.\"U_SYP_NDAI\"='Y'  ");
                        s.Append("where (i1.\"U_SYP_PROCESADO\" is null or i1.\"U_SYP_PROCESADO\" ='') ");
                        s.Append("AND i2.\"U_SYP_NDFE\"='Y' AND i1.\"DocEntry\" = " + docentry + "; ");
                        string queryA = s.ToString();

                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet.DoQuery(queryA);

                        string NumAutorizacion = "";

                        var xmlObject = oRecordSet.GetAsXML();
                        XmlDocument xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            NumAutorizacion = node.SelectSingleNode("VALOR").InnerText;
                        }

                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_NROAUTO").Value = NumAutorizacion;
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "18"://Retenciones y  liquidación de Compra
                    {
                        /*Determinar la autorizacion*/
                        StringBuilder s = new StringBuilder();
                        s.Append("SELECT DISTINCT ");
                        s.Append("(to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("||'03'||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\"|| ");
                        s.Append("i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1'|| ");
                        s.Append("(SELECT \"" + Database.DB_NAME + "\".\"MODULO11\" (to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY')|| ");
                        s.Append("'03'||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\"|| ");
                        s.Append("i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1') as VALOR ");
                        s.Append("FROM DUMMY)) ");
                        s.Append("from \"" + Database.DB_NAME + "\".OADM i0, \"" + Database.DB_NAME + "\".OPCH i1 ");
                        s.Append("inner join \"" + Database.DB_NAME + "\".\"@SYP_NUMDOC\" i2 ");
                        s.Append("on i2.\"Code\"=i1.\"U_SYP_NUM_SRI_SRC\" ");
                        s.Append("where (i1.\"U_SYP_PROCESADO\" is null or i1.\"U_SYP_PROCESADO\" ='') ");
                        s.Append("AND i1.\"DocEntry\" = " + docentry + "; ");
                        string queryA = s.ToString();

                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet.DoQuery(queryA);

                        string NumAutorizacion = "";

                        var xmlObject = oRecordSet.GetAsXML();
                        XmlDocument xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            NumAutorizacion = node.SelectSingleNode("VALOR").InnerText;
                        }

                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_NROAUTO").Value = NumAutorizacion;
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "15"://Guia Remisión
                    {
                        StringBuilder s = new StringBuilder();
                        s.Append("	to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("	|| i1.\"U_SYP_MDTD\"|| i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("	|| i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1'||( ");
                        s.Append("SELECT \"" + Database.DB_NAME + "\".\"MODULO11\" (to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("	|| i1.\"U_SYP_MDTD\"||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("	||  i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1') FROM DUMMY ");
                        s.Append(")) as VALOR	from \"" + Database.DB_NAME + "\".OADM i0, \"" + Database.DB_NAME + "\".ODLN i1 ");
                        s.Append(" inner join \"" + Database.DB_NAME + "\".\"@SYP_NUMDOC\" i2 on i2.\"Code\"=i1.\"U_SYP_MDTD\" ");
                        s.Append(" and i2.\"U_SYP_NDCE\" = i1.\"U_SYP_SERIESUC\" and i2.\"U_SYP_NDSD\"=i1.\"U_SYP_MDSD\"  and i2.\"U_SYP_NDAI\"='Y'  ");
                        s.Append(" where (i1.\"U_SYP_PROCESADO\" is null or i1.\"U_SYP_PROCESADO\" ='') AND i2.\"U_SYP_NDFE\"='Y'  ");
                        s.Append(" AND i1.\"DocEntry\" = " + docentry + "; ");
                        string queryA = s.ToString();

                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet.DoQuery(queryA);

                        string NumAutorizacion = "";

                        var xmlObject = oRecordSet.GetAsXML();
                        XmlDocument xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            NumAutorizacion = node.SelectSingleNode("VALOR").InnerText;
                        }

                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_NROAUTO").Value = NumAutorizacion;
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "0333"://Liq Compra?
                    {
                        oDocumento = (SAPbobsCOM.Documents)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                        oDocumento.GetByKey(int.Parse(docentry));
                        oDocumento.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = oDocumento.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;

                case "67"://Guia Remision?
                    {
                        StringBuilder s = new StringBuilder();
                        s.Append("SELECT( ");
                        s.Append("to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY') ");
                        s.Append("|| i1.\"U_SYP_MDTD\"|| 	i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\" ");
                        s.Append("|| i1.\"U_SYP_MDCD\"||right (i1.\"U_SYP_MDCD\",8)||'1'||( ");
                        s.Append("SELECT \"" + Database.DB_NAME + "\".\"MODULO11\" (to_nvarchar(to_date(i1.\"TaxDate\"), 'DDMMYYYY')|| i1.\"U_SYP_MDTD\" ");
                        s.Append("||i0.\"TaxIdNum\" ||'2'||i1.\"U_SYP_SERIESUC\"|| i1.\"U_SYP_MDSD\"||  i1.\"U_SYP_MDCD\"|| ");
                        s.Append("right (i1.\"U_SYP_MDCD\",8)||'1')	FROM DUMMY) ");
                        s.Append(")from \"" + Database.DB_NAME + "\".OADM i0,\"" + Database.DB_NAME + "\".OWTR i1 ");
                        s.Append("inner join \"" + Database.DB_NAME + "\".\"@SYP_NUMDOC\" i2 on i2.\"Code\"=i1.\"U_SYP_MDTD\" and i2.\"U_SYP_NDCE\" = i1.\"U_SYP_SERIESUC\" and i2.\"U_SYP_NDSD\"=i1.\"U_SYP_MDSD\"  and i2.\"U_SYP_NDAI\"='Y'  ");
                        s.Append("where (i1.\"U_SYP_PROCESADO\" is null or i1.\"U_SYP_PROCESADO\" ='') AND i2.\"U_SYP_NDFE\"='Y' AND i1.\"DocEntry\" = " + docentry + "; ");
                        string queryA = s.ToString();

                        SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet.DoQuery(queryA);

                        string NumAutorizacion = "";

                        var xmlObject = oRecordSet.GetAsXML();
                        XmlDocument xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            NumAutorizacion = node.SelectSingleNode("VALOR").InnerText;
                        }
                        otransfer = (SAPbobsCOM.StockTransfer)SBOCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
                        otransfer.GetByKey(int.Parse(docentry));
                        otransfer.UserFields.Fields.Item("U_SYP_PROCESADO").Value = docentry.ToString();
                        ValRet = otransfer.Update();
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(otransfer);

                        if (ValRet != 0)
                        {
                            SBOCompany.GetLastError(out ValRet, out MsgRet);
                        }

                    }
                    break;
            }

        }

    }
}
