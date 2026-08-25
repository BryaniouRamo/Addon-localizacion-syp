using Ats.Utils;
using Sap.Data.Hana;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.ServiceModel.Configuration;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Serialization;

namespace Ats.Entities
{
    public class DetalleCompras
    {
        [XmlIgnore]
        public string docNum { get; set; }
        public string codSustento { get; set; }

        private string _tpIdProv;
        public string tpIdProv
        {
            get
            {
                if (string.IsNullOrEmpty(_tpIdProv))
                    return " ";
                else
                    return _tpIdProv;
            }
            set
            {
                _tpIdProv = value;
            }
        }
        public string idProv { get; set; }
        public string tipoComprobante { get; set; }
        public string tipoProv { get; set; }
        public string denoProv { get; set; }
        public string parteRel { get; set; }
        public string fechaRegistro { get; set; }
        public string establecimiento { get; set; }
        public string puntoEmision { get; set; }
        public string secuencial { get; set; }
        public string fechaEmision { get; set; }
        public string autorizacion { get; set; }

        public string baseNoGraIva { get; set; }

        public string baseImponible { get; set; }

        public string baseImpGrav { get; set; }
        public string baseImpExe { get; set; }
        public string montoIce { get; set; }
        public string montoIva { get; set; }
        public string valRetBien10 { get; set; }
        public string valRetServ20 { get; set; }
        public string valorRetBienes { get; set; }
        public string valRetServ50 { get; set; }
        public string valorRetServicios { get; set; }
        public string valRetServ100 { get; set; }
        public string totbasesImpReemb { get; set; }
        public PagoExterior pagoExterior { get; set; }
        public FormasDePago formasDePago { get; set; }

        [XmlArrayItem("detalleAir")]
        public List<DetalleAir> air { get; set; }
        public string estabRetencion1 { get; set; }
        public string ptoEmiRetencion1 { get; set; }
        public string secRetencion1 { get; set; }
        public string autRetencion1 { get; set; }
        public string fechaEmiRet1 { get; set; }
        public string docModificado { get; set; }
        public string estabModificado { get; set; }
        public string ptoEmiModificado { get; set; }
        public string secModificado { get; set; }
        public string autModificado { get; set; }


        [XmlArrayItem("reembolso")]
        public List<DetalleReembolsos> reembolsos { get; set; }

        public void setDatosCompras()
        {
            codSustento = "asd";
            tpIdProv = "92";
        }

        public void setReembolsos(string docentry)
        {
            try
            {
                List<DetalleReembolsos> lisReembolso = new List<DetalleReembolsos>();

                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)SAPbouiCOM.Framework.Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("SELECT * FROM " + Database.DB_NAME + ".\"@SYP_REEMBOLSOS_DET\" WHERE \"DocEntry\" = '" + docentry + "'");

                string[] columnas = { "DocEntry", "LineId", "VisOrder", "Object", "LogInst", "U_SYP_IDPROV", "U_SYP_TIDPROV", "U_SYP_TIPPROVEE", "U_SYP_NOMPROV", "U_SYP_TCOMPROBANTE", "U_SYP_ESTAB", "U_SYP_PTOEMI", "U_SYP_SECUENCIAL", "U_SYP_FECHEMI", "U_SYP_NROAUT", "U_SYP_TARIVADIF", "U_SYP_TARIVACERO", "U_SYP_EXE_IVA", "U_SYP_TARNOIVA", "U_SYP_MONTOIVA", "U_SYP_MONTOICE" };
                var xmlObject = oRecordSet.GetAsXML();

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {
                    if (node.SelectSingleNode(columnas[6]).InnerText == "") break;
                    DetalleReembolsos reembolso = new DetalleReembolsos();
                    //node.SelectSingleNode(columnas[2]).InnerText;
                    reembolso.tipoComprobanteReemb = node.SelectSingleNode(columnas[9]).InnerText;
                    reembolso.tpIdProvReemb = getIdType(node.SelectSingleNode(columnas[6]).InnerText);
                    reembolso.idProvReemb = node.SelectSingleNode(columnas[5]).InnerText;
                    reembolso.establecimientoReemb = node.SelectSingleNode(columnas[10]).InnerText;
                    reembolso.puntoEmisionReemb = node.SelectSingleNode(columnas[11]).InnerText;
                    reembolso.secuencialReemb = node.SelectSingleNode(columnas[12]).InnerText;
                    reembolso.fechaEmisionReemb = DateTime.ParseExact(node.SelectSingleNode(columnas[13]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                    //dc.fechaRegistro = DateTime.ParseExact(node.SelectSingleNode(columnas[18]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10)    
                    reembolso.autorizacionReemb = node.SelectSingleNode(columnas[14]).InnerText;
                    //dv.totalVenta = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[25]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImponibleReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImponibleReemb = node.SelectSingleNode(columnas[16]).InnerText == "" ? "0" : Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImpGravReemb = node.SelectSingleNode(columnas[15]).InnerText == "" ? "0" : Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[15]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseNoGraIvaReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImpExeReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.montoIceRemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.montoIvaRemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    lisReembolso.Add(reembolso);

                }
                this.reembolsos = lisReembolso;

                //if(oCompany.Connected) oCompany.Disconnect();
                //oCompany.Disconnect();
            }
            catch (Exception ex)
            {
                throw ex;
            }

        }


        public void setReembolsos(string docentry, List<DetalleReembolsosLocal> lisReembolso)
        {
            try
            {
                List<DetalleReembolsos> listReembolsos = new List<DetalleReembolsos>();

                if (lisReembolso == null) this.reembolsos = new List<DetalleReembolsos>();
                else if (lisReembolso.Count == 0) this.reembolsos = new List<DetalleReembolsos>();
                else
                {
                    var listReembolsosLocal = lisReembolso.Where(w => w.DocEntry == docentry).ToList();
                    foreach (var item in listReembolsosLocal)
                    {
                        if (item.tpIdProvReemb == "") break;
                        DetalleReembolsos reembolso = new DetalleReembolsos();
                        //item.(columnas[2]).InnerText;
                        reembolso.tipoComprobanteReemb = item.tipoComprobanteReemb;
                        reembolso.tpIdProvReemb = item.tpIdProvReemb;
                        reembolso.idProvReemb = item.idProvReemb;
                        reembolso.establecimientoReemb = item.establecimientoReemb;
                        reembolso.puntoEmisionReemb = item.puntoEmisionReemb;
                        reembolso.secuencialReemb = item.secuencialReemb;
                        reembolso.fechaEmisionReemb = item.fechaEmisionReemb;
                        //dc.fechaRegistro = DateTime.ParseExact(item.(columnas[18]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10)    
                        reembolso.autorizacionReemb = item.autorizacionReemb;
                        reembolso.baseImponibleReemb = item.baseImponibleReemb;
                        reembolso.baseImpGravReemb = item.baseImpGravReemb;
                        reembolso.baseNoGraIvaReemb = item.baseNoGraIvaReemb;
                        reembolso.baseImpExeReemb = item.baseImpExeReemb;
                        reembolso.montoIceRemb = item.montoIceRemb;
                        reembolso.montoIvaRemb = item.montoIvaRemb;
                        listReembolsos.Add(reembolso);

                    }
                    this.reembolsos = listReembolsos;
                }
                //if(oCompany.Connected) oCompany.Disconnect();
                //oCompany.Disconnect();
            }
            catch (Exception ex)
            {
                throw ex;
            }

        }

        public static List<DetalleReembolsosLocal> GetReembolsos(string fechaIni, string fechaFin)
        {
            try
            {
                var idTypes = getIdTypes();
                List<DetalleReembolsosLocal> listReembolsos = new List<DetalleReembolsosLocal>();
                string strQuery = "SELECT * FROM " + Database.DB_NAME + ".\"@SYP_REEMBOLSOS_DET\" ";
                //EXXIST
                //strQuery = strQuery + " WHERE \"DocEntry\" in (";
                //strQuery = strQuery + " select T0.\"U_Exx_Rembolso\" from ORPC T0 where T0.\"CANCELED\" = 'N'";
                //strQuery = strQuery + " AND IFNULL(T0.\"U_tipo_comprob\", '') != '' AND T0.\"DocDate\" BETWEEN '" + fechaIni + "' AND '" + fechaFin + "'";
                //strQuery = strQuery + " UNION";
                //strQuery = strQuery + "  select T0.\"U_Exx_Rembolso\" from OPCH T0 where T0.\"CANCELED\" = 'N' ";
                //strQuery = strQuery + " AND IFNULL(T0.\"U_tipo_comprob\", '') != '' AND T0.\"DocDate\" BETWEEN '" + fechaIni + "' AND '" + fechaFin + "')";

                //SYPSOFT
                strQuery = strQuery + " WHERE \"DocEntry\" in (";
                strQuery = strQuery + " select T0.\"U_SYP_FACREEMBOLSO\" from ORPC T0 where T0.\"CANCELED\" = 'N'";
                strQuery = strQuery + " AND IFNULL(T0.\"U_SYP_MDTD\", '') != '' AND T0.\"DocDate\" BETWEEN '" + fechaIni + "' AND '" + fechaFin + "'";
                strQuery = strQuery + " UNION";
                strQuery = strQuery + "  select T0.\"U_SYP_FACREEMBOLSO\" from OPCH T0 where T0.\"CANCELED\" = 'N' ";
                strQuery = strQuery + " AND IFNULL(T0.\"U_SYP_MDTD\", '') != '' AND T0.\"DocDate\" BETWEEN '" + fechaIni + "' AND '" + fechaFin + "')";

                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)SAPbouiCOM.Framework.Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                //oRecordSet.DoQuery("SELECT * FROM " + Database.DB_NAME + ".\"@SYP_REEMBOLSOS_DET\" WHERE \"DocEntry\" = '" + docentry + "'");
                oRecordSet.DoQuery(strQuery);

                string[] columnas = { "DocEntry", "LineId", "VisOrder", "Object", "LogInst", "U_SYP_IDPROV", "U_SYP_TIDPROV", "U_SYP_TIPPROVEE", "U_SYP_NOMPROV", "U_SYP_TCOMPROBANTE", "U_SYP_ESTAB", "U_SYP_PTOEMI", "U_SYP_SECUENCIAL", "U_SYP_FECHEMI", "U_SYP_NROAUT", "U_SYP_TARIVADIF", "U_SYP_TARIVACERO", "U_SYP_EXE_IVA", "U_SYP_TARNOIVA", "U_SYP_MONTOIVA", "U_SYP_MONTOICE" };
                var xmlObject = oRecordSet.GetAsXML();

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {
                    if (node.SelectSingleNode(columnas[6]).InnerText == "") break;
                    DetalleReembolsosLocal reembolso = new DetalleReembolsosLocal();
                    //node.SelectSingleNode(columnas[2]).InnerText;
                    reembolso.DocEntry = node.SelectSingleNode(columnas[0]).InnerText;
                    reembolso.tipoComprobanteReemb = node.SelectSingleNode(columnas[9]).InnerText;
                    //reembolso.tpIdProvReemb = getIdType(node.SelectSingleNode(columnas[6]).InnerText);
                    reembolso.tpIdProvReemb = getIdType(node.SelectSingleNode(columnas[6]).InnerText, idTypes);
                    reembolso.idProvReemb = node.SelectSingleNode(columnas[5]).InnerText;
                    reembolso.establecimientoReemb = node.SelectSingleNode(columnas[10]).InnerText;
                    reembolso.puntoEmisionReemb = node.SelectSingleNode(columnas[11]).InnerText;
                    reembolso.secuencialReemb = node.SelectSingleNode(columnas[12]).InnerText;
                    reembolso.fechaEmisionReemb = DateTime.ParseExact(node.SelectSingleNode(columnas[13]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                    //dc.fechaRegistro = DateTime.ParseExact(node.SelectSingleNode(columnas[18]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10)    
                    reembolso.autorizacionReemb = node.SelectSingleNode(columnas[14]).InnerText;
                    reembolso.baseImponibleReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImponibleReemb = node.SelectSingleNode(columnas[16]).InnerText == "" ? "0" : Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImpGravReemb = node.SelectSingleNode(columnas[15]).InnerText == "" ? "0" : Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[15]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseNoGraIvaReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.baseImpExeReemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.montoIceRemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    reembolso.montoIvaRemb = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                    listReembolsos.Add(reembolso);

                }
                return listReembolsos;

                //if(oCompany.Connected) oCompany.Disconnect();
                //oCompany.Disconnect();
            }
            catch (Exception ex)
            {
                throw ex;
            }

        }

        private static string getIdType(string innerText, List<TipoId> idTypes)
        {
            if (idTypes == null) return "";
            if (idTypes.Count == 0) return "";
            var valor = idTypes.Where(w => w.Code == innerText).FirstOrDefault().Name;
            return String.IsNullOrEmpty(valor) ? "" : valor;
        }

        private string getIdType(string tipoId)
        {
            string result = "00";
            try
            {
                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)SAPbouiCOM.Framework.Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("SELECT \"U_SYP_CODCOM\" FROM " + Database.DB_NAME + ".\"@SYP_TIPIDENT\" WHERE \"Code\" = '" + tipoId + "'");

                var xmlObject = oRecordSet.GetAsXML();

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {//U_SYP_CODCOM

                    result = node.SelectSingleNode("U_SYP_CODCOM").InnerText;

                }

                oCompany.Disconnect();
            }
            catch (Exception ex)
            {

            }
            return result;
        }
        public static List<TipoId> getIdTypes()
        {
            List<TipoId> lista = new List<TipoId>();
            try
            {
                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)SAPbouiCOM.Framework.Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("SELECT \"U_SYP_CODCOM\", \"Code\" FROM " + Database.DB_NAME + ".\"@SYP_TIPIDENT\" ");
                var xmlObject = oRecordSet.GetAsXML();
                oCompany.Disconnect();
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {//U_SYP_CODCOM
                    var item = new TipoId();
                    item.Code = node.SelectSingleNode("Code").InnerText;
                    item.Name = node.SelectSingleNode("U_SYP_CODCOM").InnerText;
                    lista.Add(item);
                }
            }
            catch (Exception ex)
            {
            }
            return lista;
        }
        public string getTotalReembolso(DetalleCompras dc)
        {
            string result = "0.00";
            try
            {
                var sum = dc.reembolsos.Sum(x => double.Parse(x.baseImponibleReemb) + double.Parse(x.baseImpExeReemb) + double.Parse(x.baseImpGravReemb) + double.Parse(x.baseNoGraIvaReemb));
                result = Math.Abs(Math.Round(sum, 2)).ToString("F2");

            }
            catch (Exception ex)
            {
                throw ex;
            }

            return result;
        }


    }
}
