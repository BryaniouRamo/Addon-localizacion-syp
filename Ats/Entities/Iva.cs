using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Serialization;
using Sap.Data.Hana;
using Ats.Utils;
using System.Data;
using SAPbouiCOM.Framework;
using System.Xml.Linq;
using System.Globalization;
using System.Security.Cryptography;

namespace Ats.Entities
{
    [System.SerializableAttribute()]
    [System.Xml.Serialization.XmlTypeAttribute(AnonymousType = true)]
    [System.Xml.Serialization.XmlRootAttribute("iva", Namespace = "", IsNullable = false)]

    public class Iva
    {

        [XmlElement("TipoIDInformante")]
        public string tipoIDInformante { get; set; }
        [XmlElement("IdInformante")]
        public string idInformante { get; set; }
        public string razonSocial { get; set; }
        [XmlElement("Anio")]
        public string anio { get; set; }
        [XmlElement("Mes")]
        public string mes { get; set; }
        public string numEstabRuc { get; set; }
        public string totalVentas { get; set; }
        public string codigoOperativo { get; set; }
        [XmlArrayItem("detalleCompras")]
        public List<DetalleCompras> compras { get; set; }
        [XmlArrayItem("detalleVentas")]
        public List<DetalleVentas> ventas { get; set; }
        [XmlArrayItem("ventaEst")]
        public List<VentasEst> ventasEstablecimiento { get; set; }
        [XmlArrayItem("detalleExportaciones")]
        public List<DetalleExportaciones> exportaciones { get; set; }
        [XmlArrayItem("detalleAnulados")]
        public List<DetalleAnulados> anulados { get; set; }
        public string estabRetencion1 { get; set; }
        public string ptoEmiRetencion1 { get; set; }
        public string secRetencion1 { get; set; }
        public string autRetencion1 { get; set; }
        public string fechaEmiRet1 { get; set; }
        public void getDatosGenerales(string anio, string mes)
        {
            try
            {
                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("select \"TaxIdNum\" , \"PrintHeadr\" from " + Database.DB_NAME + ".OADM");

                var xmlObject = oRecordSet.GetAsXML();

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {
                    tipoIDInformante = node.SelectSingleNode("TaxIdNum").InnerText.Length == 13 ? "R" : "C";
                    idInformante = node.SelectSingleNode("TaxIdNum").InnerText;
                    razonSocial = node.SelectSingleNode("PrintHeadr").InnerText;
                    this.anio = anio;
                    this.mes = mes;

                    codigoOperativo = "IVA";
                }

            }

            catch (Exception ex)
            {
                throw ex;
            }
        }
        public void getDatosCompras(string fechaIni, string fechaFin)
        {
            //Inicializa los detalles y los agrega a la lista de compras
            try
            {
                List<DetalleCompras> listDetalleCompras = new List<DetalleCompras>();

                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("call " + Database.DB_NAME + ".SYP_SP_SRI_ATS_REPORTE_COMPRAS ('" + fechaIni + "','" + fechaFin + "',null)");
                string xmlObject = "";
                string[] columnas = { "DocEntry", "SeriesName", "DocNum", "NumAtCard", "LineNum", "Col6", "Col7", "IDENTIFICACION", "Col9", "Col10", "Col11", "Col12", "Col13", "Col14", "Col15", "Col16", "AUTORIZACION", "Col18", "Col19", "Col20", "Col21", "Col22", "Col23", "Col24", "Col25", "Col26", "Col27", "Col28", "Col29", "Col30", "Col31", "Col32", "Col33", "Col34", "Col35", "Col36", "Col37", "Col38", "Col39", "Col40", "Col41", "Col42", "Col43", "Col44", "Col45", "Col46", "Col47", "Col48", "Col49", "Col50", "Col51", "Col52", "Col53", "ORIGEN", "Col55", "Col56", "Col57", "Col58", "Col59", "Col60", "Col61", "USUARIO", "RISE", "Col64", "Col65", "Col66", "Col67", "Col68", "Col69", "Col70", "Col71", "Col72", "Col73", "Col74", "Col75", "Col76", "Col77", "Col78", "Col79", "Col80", "Col81", "Col82", "Col83", "Col84" };

                if (oRecordSet.RecordCount > 0)
                {
                    xmlObject = oRecordSet.GetAsXML();
                }
                oCompany.Disconnect();

                List<DetalleReembolsosLocal> lisReembolso = DetalleCompras.GetReembolsos(fechaIni, fechaFin);

                if (!String.IsNullOrEmpty(xmlObject))
                {
                    XmlDocument xmlDoc = new XmlDocument();
                    xmlDoc.LoadXml(xmlObject);
                    XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");
                    foreach (XmlNode node in nodes)
                    {
                        DetalleCompras dc = new DetalleCompras();
                        dc.docNum = node.SelectSingleNode(columnas[2]).InnerText;

                        dc.tipoComprobante = node.SelectSingleNode(columnas[12]).InnerText;
                        int index;
                        //verificar que no exista esa factura y agregar sino aculumar y que no sea NC
                        if (dc.tipoComprobante != "04")
                        {
                            if (docNumExists(dc.docNum, dc.tipoComprobante, listDetalleCompras, out index))
                            {

                                DetalleCompras dc2 = listDetalleCompras[index];

                                dc2.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dc2.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.baseImponible = Math.Abs(Math.Round(double.Parse(dc2.baseImponible) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.baseImpGrav = Math.Abs(Math.Round(double.Parse(dc2.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[25]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.baseImpExe = Math.Abs(Math.Round(double.Parse(dc2.baseImpExe) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.montoIce = Math.Abs(Math.Round(double.Parse(dc2.montoIce) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.montoIva = Math.Abs(Math.Round(double.Parse(dc2.montoIva) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valRetBien10 = Math.Abs(Math.Round(double.Parse(dc2.valRetBien10) + double.Parse(node.SelectSingleNode(columnas[37]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valRetServ20 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ20) + double.Parse(node.SelectSingleNode(columnas[38]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valorRetBienes = Math.Abs(Math.Round(double.Parse(dc2.valorRetBienes) + double.Parse(node.SelectSingleNode(columnas[39]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valRetServ50 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ50) + double.Parse(node.SelectSingleNode(columnas[40]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valorRetServicios = Math.Abs(Math.Round(double.Parse(dc2.valorRetServicios) + double.Parse(node.SelectSingleNode(columnas[41]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valRetServ100 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ100) + double.Parse(node.SelectSingleNode(columnas[42]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");


                                string codRetIva = node.SelectSingleNode(columnas[36]).InnerText;
                                string codRetRenta = node.SelectSingleNode(columnas[44]).InnerText;
                                List<DetalleAir> detalleAir = new List<DetalleAir>();
                                int indexAir = -1;

                                int indexRet = -1;

                                if (dc2.air != null && airExists(node.SelectSingleNode(columnas[45]).InnerText, dc2.air, out indexRet))
                                {
                                    DetalleAir air2 = dc.air[indexRet];
                                    air2.baseImpAir = Math.Abs(Math.Round(double.Parse(air2.baseImpAir) + double.Parse(node.SelectSingleNode(columnas[43]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    air2.valRetAir = Math.Abs(Math.Round(double.Parse(air2.valRetAir) + double.Parse(node.SelectSingleNode(columnas[46]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    if (air2.codRetAir == "338")
                                    {
                                        air2.numCajBan = Math.Abs(Math.Round(double.Parse(air2.numCajBan) + double.Parse(node.SelectSingleNode(columnas[81]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.precCajBan = Math.Abs(Math.Round(double.Parse(air2.precCajBan) + double.Parse(node.SelectSingleNode(columnas[82]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    }
                                    if (air2.codRetAir == "327")
                                    {
                                        air2.fechaPagoDiv = DateTime.ParseExact(node.SelectSingleNode(columnas[78]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                        air2.imRentaSoc = Math.Abs(Math.Round(double.Parse(air2.imRentaSoc) + double.Parse(node.SelectSingleNode(columnas[79]).InnerText), 2)).ToString("F2");
                                        air2.anioUtDiv = node.SelectSingleNode(columnas[80]).InnerText;
                                    }
                                }
                                else
                                {
                                    if (node.SelectSingleNode(columnas[44]).InnerText.Trim() != "")
                                    {
                                        DetalleAir air2 = new DetalleAir();
                                        air2.codRetAir = node.SelectSingleNode(columnas[44]).InnerText;
                                        air2.baseImpAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[43]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.porcentajeAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.valRetAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[46]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        if (air2.codRetAir == "338")
                                        {
                                            air2.numCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[81]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                            air2.precCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[82]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        }
                                        if (air2.codRetAir == "327")
                                        {
                                            air2.fechaPagoDiv = DateTime.ParseExact(node.SelectSingleNode(columnas[78]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                            air2.imRentaSoc = (double.Parse(node.SelectSingleNode(columnas[79]).InnerText)).ToString();
                                            air2.anioUtDiv = node.SelectSingleNode(columnas[80]).InnerText;
                                        }
                                        if (dc2.air == null)
                                        {
                                            dc2.air = new List<DetalleAir>();
                                        }
                                        dc2.air.Add(air2);
                                    }

                                }

                                if (node.SelectSingleNode(columnas[49]).InnerText != "")
                                {
                                    if (Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)) != 0)
                                    {
                                        dc.estabRetencion1 = node.SelectSingleNode(columnas[57]).InnerText;
                                        dc.ptoEmiRetencion1 = node.SelectSingleNode(columnas[58]).InnerText;
                                        dc.secRetencion1 = node.SelectSingleNode(columnas[59]).InnerText;
                                        dc.autRetencion1 = node.SelectSingleNode(columnas[60]).InnerText;
                                        DateTime fechaEmiRet1;
                                        DateTime.TryParseExact(node.SelectSingleNode(columnas[56]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out fechaEmiRet1);
                                        if (fechaEmiRet1 != null)
                                            dc.fechaEmiRet1 = fechaEmiRet1.ToString("dd/MM/yyyy").Substring(0, 10);
                                    }
                                }

                                if (double.Parse(dc2.baseImponible, CultureInfo.InvariantCulture) +    double.Parse(dc2.baseImpGrav, CultureInfo.InvariantCulture) +    double.Parse(dc2.montoIva, CultureInfo.InvariantCulture) +    double.Parse(dc2.baseNoGraIva, CultureInfo.InvariantCulture) +    double.Parse(dc2.baseImpExe, CultureInfo.InvariantCulture) >=    double.Parse("500.01", CultureInfo.InvariantCulture))
                                {
                                    FormasDePago formasDePago = new FormasDePago();
                                    formasDePago.formaPago = node.SelectSingleNode(columnas[63]).InnerText;
                                    dc2.formasDePago = formasDePago;
                                }

                            }
                            else
                            {
                                // agrega nuevo
                                dc.codSustento = node.SelectSingleNode(columnas[5]).InnerText;
                                dc.tpIdProv = node.SelectSingleNode(columnas[6]).InnerText;
                                dc.idProv = node.SelectSingleNode(columnas[7]).InnerText;
                                dc.tipoComprobante = node.SelectSingleNode(columnas[12]).InnerText;
                                if (dc.tpIdProv == "03")
                                {
                                    dc.tipoProv = node.SelectSingleNode(columnas[11]).InnerText; ;
                                    dc.denoProv = node.SelectSingleNode(columnas[8]).InnerText; ;
                                }
                                dc.parteRel = node.SelectSingleNode(columnas[10]).InnerText;
                                dc.fechaRegistro = DateTime.ParseExact(node.SelectSingleNode(columnas[18]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);

                                dc.establecimiento = node.SelectSingleNode(columnas[13]).InnerText;
                                dc.puntoEmision = node.SelectSingleNode(columnas[14]).InnerText;
                                dc.secuencial = node.SelectSingleNode(columnas[15]).InnerText;//105467851
                                dc.fechaEmision = DateTime.ParseExact(node.SelectSingleNode(columnas[17]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                dc.autorizacion = node.SelectSingleNode(columnas[16]).InnerText;
                                dc.baseNoGraIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.baseImponible = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.baseImpGrav = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[25]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.baseImpExe = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.montoIce = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.montoIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valRetBien10 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[37]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valRetServ20 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[38]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valorRetBienes = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[39]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc.valRetServ50 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[40]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2"); ;
                                dc.valorRetServicios = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[41]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc.valRetServ100 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[42]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                string paisPago = node.SelectSingleNode(columnas[48]).InnerText;
                                string tipoRegi = node.SelectSingleNode(columnas[74]).InnerText;
                                string paisEfecPagoGen = node.SelectSingleNode(columnas[75]).InnerText;
                                string paisEfecPagoParFis = node.SelectSingleNode(columnas[76]).InnerText;
                                string denopago = node.SelectSingleNode(columnas[77]).InnerText;
                                string dobleTrib = node.SelectSingleNode(columnas[50]).InnerText;
                                string extSuj = node.SelectSingleNode(columnas[51]).InnerText;
                                string pagoRegFis = node.SelectSingleNode(columnas[49]).InnerText;
                                PagoExterior pagoExterior = node.SelectSingleNode(columnas[47]).InnerText == "01" ? new PagoExterior() : new PagoExterior(paisPago, tipoRegi, paisEfecPagoGen, paisEfecPagoParFis, denopago, dobleTrib, extSuj, pagoRegFis);
                                dc.pagoExterior = pagoExterior;

                                if (node.SelectSingleNode(columnas[68]).InnerText != "")
                                {
                                    dc.docModificado = node.SelectSingleNode(columnas[68]).InnerText;
                                    dc.estabModificado = node.SelectSingleNode(columnas[69]).InnerText;
                                    dc.ptoEmiModificado = node.SelectSingleNode(columnas[70]).InnerText;
                                    dc.secModificado = node.SelectSingleNode(columnas[71]).InnerText;
                                    dc.autModificado = node.SelectSingleNode(columnas[72]).InnerText;
                                }
                                else
                                {
                                    dc.docModificado = null;
                                    dc.estabModificado = null;
                                    dc.ptoEmiModificado = null;
                                    dc.secModificado = null;
                                    dc.autModificado = null;
                                }
                                if (double.Parse(dc.baseImponible, CultureInfo.InvariantCulture) + double.Parse(dc.baseImpGrav, CultureInfo.InvariantCulture) + double.Parse(dc.montoIva, CultureInfo.InvariantCulture) + double.Parse(dc.baseNoGraIva, CultureInfo.InvariantCulture) + double.Parse(dc.baseImpExe, CultureInfo.InvariantCulture) >= double.Parse("500.01", CultureInfo.InvariantCulture))
                                {
                                    FormasDePago formasDePago = new FormasDePago();
                                    formasDePago.formaPago = node.SelectSingleNode(columnas[63]).InnerText;
                                    dc.formasDePago = formasDePago;
                                }
                                string reembolsoDocEntry = node.SelectSingleNode(columnas[73]).InnerText;
                                if (reembolsoDocEntry != "")
                                {
                                    dc.setReembolsos(reembolsoDocEntry, lisReembolso);
                                    dc.totbasesImpReemb = dc.getTotalReembolso(dc);
                                }
                                else
                                {
                                    dc.totbasesImpReemb = "0.00";
                                }
                                if (dc.tipoComprobante != "04")
                                {
                                    string codRetIva = node.SelectSingleNode(columnas[36]).InnerText;
                                    string codRetRenta = node.SelectSingleNode(columnas[44]).InnerText;
                                    List<DetalleAir> detalleAir = new List<DetalleAir>();

                                    if (codRetRenta != "" && dc.tipoComprobante != "41")
                                    {
                                        DetalleAir air2 = new DetalleAir();
                                        air2.codRetAir = node.SelectSingleNode(columnas[44]).InnerText;
                                        air2.baseImpAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[43]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.porcentajeAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.valRetAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[46]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        if (air2.codRetAir == "338")
                                        {

                                            air2.numCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[81]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                            air2.precCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[82]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        }
                                        if (air2.codRetAir == "327")
                                        {
                                            air2.fechaPagoDiv = DateTime.ParseExact(node.SelectSingleNode(columnas[78]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                            air2.imRentaSoc = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[79]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                            air2.anioUtDiv = node.SelectSingleNode(columnas[80]).InnerText;
                                        }
                                        detalleAir.Add(air2);
                                    }
                                    if ((codRetRenta != "" || codRetIva != "") && reembolsoDocEntry == "" && dc.tipoComprobante != "41")
                                        dc.air = detalleAir;
                                    else
                                    {
                                        dc.air = null;
                                    }
                                    if (node.SelectSingleNode(columnas[49]).InnerText != "")
                                    {
                                        if (Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)) != 0)
                                        {
                                            dc.estabRetencion1 = node.SelectSingleNode(columnas[57]).InnerText;
                                            dc.ptoEmiRetencion1 = node.SelectSingleNode(columnas[58]).InnerText;
                                            dc.secRetencion1 = node.SelectSingleNode(columnas[59]).InnerText;
                                            dc.autRetencion1 = node.SelectSingleNode(columnas[60]).InnerText;
                                            DateTime fechaEmiRet1;
                                            DateTime.TryParseExact(node.SelectSingleNode(columnas[56]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out fechaEmiRet1);
                                            if (fechaEmiRet1 != null)
                                                dc.fechaEmiRet1 = fechaEmiRet1.ToString("dd/MM/yyyy").Substring(0, 10);
                                        }
                                    }

                                    listDetalleCompras.Add(dc);
                                }
                            }
                        }
                        else
                        {
                            // dc.tipoComprobante == "04"

                            if (docNumExists(dc.docNum, dc.tipoComprobante, listDetalleCompras, out index))
                            {
                                //acumula
                                DetalleCompras dc2 = listDetalleCompras[index];
                                dc2.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dc2.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.baseImponible = Math.Round(double.Parse(dc2.baseImponible) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc2.baseImpGrav = Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[25]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc2.baseImpExe = Math.Round(double.Parse(dc2.baseImpExe, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc2.montoIce = Math.Round(double.Parse(dc2.montoIce, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc2.montoIva = Math.Round(double.Parse(dc2.montoIva) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc2.valRetBien10 = Math.Abs(Math.Round(double.Parse(dc2.valRetBien10) + double.Parse(node.SelectSingleNode(columnas[37]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valRetServ20 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ20) + double.Parse(node.SelectSingleNode(columnas[38]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valorRetBienes = Math.Abs(Math.Round(double.Parse(dc2.valorRetBienes) + double.Parse(node.SelectSingleNode(columnas[39]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc2.valRetServ50 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ50) + double.Parse(node.SelectSingleNode(columnas[40]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc2.valorRetServicios = Math.Abs(Math.Round(double.Parse(dc2.valorRetServicios) + double.Parse(node.SelectSingleNode(columnas[41]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc2.valRetServ100 = Math.Abs(Math.Round(double.Parse(dc2.valRetServ100) + double.Parse(node.SelectSingleNode(columnas[42]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                            }
                            else
                            {
                                // agrega nuevo
                                dc.codSustento = node.SelectSingleNode(columnas[5]).InnerText;
                                dc.tpIdProv = node.SelectSingleNode(columnas[6]).InnerText;
                                dc.idProv = node.SelectSingleNode(columnas[7]).InnerText;
                                dc.tipoComprobante = node.SelectSingleNode(columnas[12]).InnerText;
                                if (dc.tpIdProv == "03")
                                {
                                    dc.tipoProv = node.SelectSingleNode(columnas[11]).InnerText; ;
                                    dc.denoProv = node.SelectSingleNode(columnas[8]).InnerText; ;
                                }
                                dc.parteRel = node.SelectSingleNode(columnas[10]).InnerText;
                                dc.fechaRegistro = DateTime.ParseExact(node.SelectSingleNode(columnas[18]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                dc.establecimiento = node.SelectSingleNode(columnas[13]).InnerText;
                                dc.puntoEmision = node.SelectSingleNode(columnas[14]).InnerText;
                                dc.secuencial = node.SelectSingleNode(columnas[15]).InnerText;
                                dc.fechaEmision = DateTime.ParseExact(node.SelectSingleNode(columnas[17]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                dc.autorizacion = node.SelectSingleNode(columnas[16]).InnerText;
                                dc.baseNoGraIva = Math.Round(double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.baseImponible = Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.baseImpGrav = Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[25]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.baseImpExe = Math.Round(double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.montoIce = Math.Round(double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.montoIva = Math.Round(double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dc.valRetBien10 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[37]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valRetServ20 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[38]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valorRetBienes = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[39]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc.valRetServ50 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[40]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dc.valorRetServicios = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[41]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");//falta
                                dc.valRetServ100 = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[42]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                string paisPago = node.SelectSingleNode(columnas[48]).InnerText;
                                string tipoRegi = node.SelectSingleNode(columnas[74]).InnerText;
                                string paisEfecPagoGen = node.SelectSingleNode(columnas[75]).InnerText;
                                string paisEfecPagoParFis = node.SelectSingleNode(columnas[76]).InnerText;
                                string denopago = node.SelectSingleNode(columnas[77]).InnerText;
                                string dobleTrib = node.SelectSingleNode(columnas[50]).InnerText;
                                string extSuj = node.SelectSingleNode(columnas[51]).InnerText;
                                string pagoRegFis = node.SelectSingleNode(columnas[49]).InnerText;
                                PagoExterior pagoExterior = node.SelectSingleNode(columnas[47]).InnerText == "01" ? new PagoExterior() : new PagoExterior(paisPago, tipoRegi, paisEfecPagoGen, paisEfecPagoParFis, denopago, dobleTrib, extSuj, pagoRegFis);
                                dc.pagoExterior = pagoExterior;
                                if (node.SelectSingleNode(columnas[68]).InnerText != "")
                                {
                                    dc.docModificado = node.SelectSingleNode(columnas[68]).InnerText;
                                    dc.estabModificado = node.SelectSingleNode(columnas[69]).InnerText;
                                    dc.ptoEmiModificado = node.SelectSingleNode(columnas[70]).InnerText;
                                    dc.secModificado = node.SelectSingleNode(columnas[71]).InnerText;
                                    dc.autModificado = node.SelectSingleNode(columnas[72]).InnerText;
                                    dc.air = null;
                                }
                                else
                                {
                                    dc.docModificado = null;
                                    dc.estabModificado = null;
                                    dc.ptoEmiModificado = null;
                                    dc.secModificado = null;
                                    dc.autModificado = null;
                                }

                                string reembolsoDocEntry = node.SelectSingleNode(columnas[73]).InnerText;
                                if (reembolsoDocEntry != "")
                                {
                                    dc.setReembolsos(reembolsoDocEntry, lisReembolso);

                                    dc.totbasesImpReemb = dc.getTotalReembolso(dc);
                                }
                                else
                                {
                                    dc.totbasesImpReemb = "0.00";
                                }

                                string codRetIva = node.SelectSingleNode(columnas[36]).InnerText;
                                string codRetRenta = node.SelectSingleNode(columnas[44]).InnerText;
                                List<DetalleAir> detalleAir = new List<DetalleAir>();

                                if (codRetRenta != "" && dc.tipoComprobante != "41")
                                {
                                    DetalleAir air2 = new DetalleAir();
                                    air2.codRetAir = node.SelectSingleNode(columnas[44]).InnerText;
                                    air2.baseImpAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[43]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    air2.porcentajeAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    air2.valRetAir = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[46]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    if (air2.codRetAir == "338")
                                    {
                                        air2.numCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[81]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.precCajBan = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[82]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    }
                                    if (air2.codRetAir == "327")
                                    {
                                        air2.fechaPagoDiv = DateTime.ParseExact(node.SelectSingleNode(columnas[78]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                        air2.imRentaSoc = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[79]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        air2.anioUtDiv = node.SelectSingleNode(columnas[80]).InnerText;
                                    }
                                    detalleAir.Add(air2);
                                }
                                else
                                {
                                    dc.air = null;
                                }
                                if ((codRetRenta != "") && reembolsoDocEntry == "")
                                    dc.air = detalleAir;
                                else dc.air = null;
                                if (node.SelectSingleNode(columnas[49]).InnerText != "")
                                {
                                    if (Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[45]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)) != 0)
                                    {
                                        dc.estabRetencion1 = node.SelectSingleNode(columnas[57]).InnerText;
                                        dc.ptoEmiRetencion1 = node.SelectSingleNode(columnas[58]).InnerText;
                                        dc.secRetencion1 = node.SelectSingleNode(columnas[59]).InnerText;
                                        dc.autRetencion1 = node.SelectSingleNode(columnas[60]).InnerText;

                                        DateTime fechaEmiRet1;
                                        DateTime.TryParseExact(node.SelectSingleNode(columnas[56]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out fechaEmiRet1);
                                        if (fechaEmiRet1 != null)
                                            dc.fechaEmiRet1 = fechaEmiRet1.ToString("dd/MM/yyyy").Substring(0, 10);
                                    }
                                }
                                dc.formasDePago = null;

                                listDetalleCompras.Add(dc);
                            }
                        }
                    }
                }

                foreach (DetalleCompras auxDetalleCompra in listDetalleCompras)
                {
                    if (auxDetalleCompra.air != null)
                    {
                        List<DetalleAir> auxX = auxDetalleCompra.air
                                .GroupBy(c => new
                                {
                                    c.codRetAir,
                                    c.porcentajeAir,
                                })
                                .Select(gcs => new DetalleAir()
                                {
                                    codRetAir = gcs.Key.codRetAir,
                                    baseImpAir = Math.Abs(Math.Round(gcs.Sum(x => double.Parse(x.baseImpAir)), 2)).ToString("F2"),
                                    porcentajeAir = gcs.Key.porcentajeAir,
                                    valRetAir = Math.Abs(Math.Round(gcs.Sum(x => double.Parse(x.valRetAir)), 2)).ToString("F2"),

                                    numCajBan = gcs.Key.codRetAir == "338" ? Math.Abs(Math.Round(gcs.Sum(x => x.numCajBan != null ? double.Parse(x.numCajBan) : 0), 2)).ToString("F2") : null,
                                    precCajBan = gcs.Key.codRetAir == "338" ? Math.Abs(Math.Round(gcs.Sum(x => x.precCajBan != null ? double.Parse(x.precCajBan) : 0), 2)).ToString("F2") : null,

                                    fechaPagoDiv = gcs.Key.codRetAir == "327" ? gcs.First().fechaPagoDiv : null,
                                    imRentaSoc = gcs.Key.codRetAir == "327" ? Math.Abs(Math.Round(gcs.Sum(x => x.imRentaSoc != null ? double.Parse(x.imRentaSoc) : 0), 2)).ToString("F2") : null,
                                    anioUtDiv = gcs.Key.codRetAir == "327" ? gcs.First().anioUtDiv : null,
                                }).ToList();

                        auxDetalleCompra.air = auxX;
                    }
                }

                compras = listDetalleCompras;

                //oCompany.Disconnect();
            }
            catch (Exception ex)
            {
                throw ex;
            }


        }
        private bool docNumExists(string docNum, string tipoDoc, List<DetalleCompras> listaComprasOVentas, out int index)
        {
            index = -1;
            bool result = false;
            try
            {
                index = listaComprasOVentas.FindIndex(c => c.docNum == docNum && c.tipoComprobante == tipoDoc);

                if (index > -1)
                {
                    result = true;

                }

            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }
        private bool airExists(string porcentaje, List<DetalleAir> detalleAir, out int index)
        {
            index = -1;
            bool result = false;
            try
            {
                index = detalleAir.FindIndex(c => c.porcentajeAir == porcentaje);

                if (index > -1)
                {
                    result = true;

                }

            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }
        private bool clientExists(string idCliente, string tipoEmision, List<DetalleVentas> listaVentas, string tipoDoc, out int index)
        {
            index = -1;
            bool result = false;
            try
            {
                index = listaVentas.FindIndex(c => c.idCliente == idCliente && c.tipoEmision == tipoEmision && c.tipoComprobante == tipoDoc);

                if (index > -1)
                {
                    result = true;

                }

            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }
        private bool clientExistsExportaciones(string identificacion, string codEstab, string ptoVta, string secuenc, List<DetalleExportaciones> listaExportaciones, out int index)
        {
            index = -1;
            bool result = false;
            try
            {
                index = listaExportaciones.FindIndex(c => c.idClienteEx == identificacion && c.establecimiento == codEstab && c.puntoEmision == ptoVta && c.secuencial == secuenc);
                if (index > -1)
                {
                    result = true;
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return result;
        }
        public void getDatosAnulados(string fechaIni, string fechaFin)
        {
            //Inicializa los detalles y los agrega a la VENTAS ANULADAS
            try
            {
                List<DetalleAnulados> listVentasAnulados = new List<DetalleAnulados>();

                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("call " + Database.DB_NAME + ".SYP_SP_SRI_ATS_REPORTE_DOCUMENTOS_ANULADOS ('" + fechaIni + "','" + fechaFin + "',null)");

                string[] columnas = { "Col1", "Col2", "Col3", "Col4", "Col5", "Col6", "Col7" };
                var xmlObject = oRecordSet.GetAsXML();
                oCompany.Disconnect();
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");
                foreach (XmlNode node in nodes)
                {

                    // total = dr4.GetValue(0).ToString();
                    DetalleAnulados da = new DetalleAnulados();
                    da.tipoComprobante = node.SelectSingleNode(columnas[0]).InnerText;
                    da.establecimiento = node.SelectSingleNode(columnas[2]).InnerText;
                    da.puntoEmision = node.SelectSingleNode(columnas[3]).InnerText;
                    da.secuencialInicio = node.SelectSingleNode(columnas[4]).InnerText;
                    da.secuencialFin = node.SelectSingleNode(columnas[5]).InnerText;
                    da.autorizacion = node.SelectSingleNode(columnas[6]).InnerText;
                    listVentasAnulados.Add(da);

                }

                var listaAnuladosValidos = listVentasAnulados.Where(w => w.autorizacion != "").ToList();

                if (listaAnuladosValidos.Count > 0)
                {
                    anulados = listaAnuladosValidos;
                }
                else
                {
                    anulados = null;
                }

                //oCompany.Disconnect();
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public void generarXml(Iva iva, string name, string path)
        {
            Iva objAts = replaceComma(iva);
            XmlSerializer serializer = new XmlSerializer(typeof(Iva));

            var str = File.Create(path + "\\" + name + ".xml");
            serializer.Serialize(str, objAts);
            str.Close();
        }
        private Iva replaceComma(Iva iva)
        {

            if (iva.totalVentas != null)
                iva.totalVentas = iva.totalVentas.Replace(",", ".");
            foreach (DetalleCompras itemCompras in iva.compras)
            {
                //itemCompras.baseImponible = itemCompras.baseImponible.Replace(',', '.');
                itemCompras.baseImponible = redondear(itemCompras.baseImponible);
                itemCompras.baseNoGraIva = redondear(itemCompras.baseNoGraIva);
                itemCompras.baseImpGrav = redondear(itemCompras.baseImpGrav);
                itemCompras.baseImpExe = redondear(itemCompras.baseImpExe);
                itemCompras.montoIce = redondear(itemCompras.montoIce);
                itemCompras.montoIva = redondear(itemCompras.montoIva);
                itemCompras.valRetBien10 = redondear(itemCompras.valRetBien10);
                itemCompras.valRetServ20 = redondear(itemCompras.valRetServ20);
                itemCompras.valorRetBienes = redondear(itemCompras.valorRetBienes);
                itemCompras.valRetServ50 = redondear(itemCompras.valRetServ50);
                itemCompras.valorRetServicios = redondear(itemCompras.valorRetServicios);
                itemCompras.valRetServ100 = redondear(itemCompras.valRetServ100);
                itemCompras.totbasesImpReemb = redondear(itemCompras.totbasesImpReemb);
                if (itemCompras.air != null)
                    foreach (DetalleAir itemAir in itemCompras.air)
                    {
                        itemAir.baseImpAir = redondear(itemAir.baseImpAir);
                        itemAir.porcentajeAir = redondear(itemAir.porcentajeAir);
                        itemAir.valRetAir = redondear(itemAir.valRetAir);
                        if (itemAir.numCajBan != null)
                        {
                            itemAir.numCajBan = redondear(itemAir.numCajBan);
                        }
                        if (itemAir.precCajBan != null)
                        {
                            itemAir.precCajBan = redondear(itemAir.precCajBan);
                        }
                    }
                if (itemCompras.reembolsos != null)
                    foreach (DetalleReembolsos itemReem in itemCompras.reembolsos)
                    {
                        itemReem.baseImponibleReemb = redondear(itemReem.baseImponibleReemb);
                        itemReem.baseImpGravReemb = redondear(itemReem.baseImpGravReemb);
                        itemReem.baseNoGraIvaReemb = redondear(itemReem.baseNoGraIvaReemb);
                        itemReem.baseImpExeReemb = redondear(itemReem.baseImpExeReemb);
                        itemReem.montoIceRemb = redondear(itemReem.montoIceRemb);
                        itemReem.montoIvaRemb = redondear(itemReem.montoIvaRemb);
                    }

            }

            if (iva.ventas != null)
            {
                foreach (DetalleVentas itemVentas in iva.ventas)
                {
                    itemVentas.baseNoGraIva = redondear(itemVentas.baseNoGraIva);
                    itemVentas.baseImponible = redondear(itemVentas.baseImponible);
                    itemVentas.baseImpGrav = redondear(itemVentas.baseImpGrav);
                    itemVentas.montoIva = redondear(itemVentas.montoIva);
                    itemVentas.montoIce = redondear(itemVentas.montoIce);
                    itemVentas.valorRetIva = redondear(itemVentas.valorRetIva);
                    itemVentas.valorRetRenta = redondear(itemVentas.valorRetRenta);
                }
            }

            if (iva.ventasEstablecimiento != null)
            {
                foreach (VentasEst itemEst in iva.ventasEstablecimiento)
                {
                    itemEst.ventasEstab = redondear(itemEst.ventasEstab);
                }
            }

            if (iva.exportaciones != null)
            {
                foreach (DetalleExportaciones itemExportacion in iva.exportaciones)
                {
                    itemExportacion.valorFOB = redondear(itemExportacion.valorFOB);
                    itemExportacion.valorFOBComprobante = redondear(itemExportacion.valorFOBComprobante);
                }
            }

            return iva;
        }
        private string redondear(string valor)
        {
            return Math.Abs(Math.Round(double.Parse(valor), 2)).ToString("F2").Replace(',', '.');

        }

        public static List<Parametro> CargarParametros(SAPbobsCOM.Company oCompany)
        {
            List<Parametro> salida = new List<Parametro>();
            try
            {

                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"@LVS_PARAMS\" where \"Code\" like '%ATS'");

                var xmlObject = oRecordSet.GetAsXML();

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                foreach (XmlNode node in nodes)
                {
                    string Code = node.SelectSingleNode("Code").InnerText;
                    string Name = node.SelectSingleNode("Name").InnerText;
                    string U_Valor = node.SelectSingleNode("U_Valor").InnerText;

                    Parametro parametro = new Parametro
                    {
                        Code = Code,
                        Name = Name,
                        Valor = U_Valor
                    };
                    salida.Add(parametro);



                }

            }

            catch (Exception ex)
            {
                throw ex;
            }

            return salida;
        }

        public void getDatosVentasTodas(string fechaIni, string fechaFin)
        {
            //Inicializa los detalles y los agrega a la lista de VENTAS
            try
            {
                List<DetalleVentas> listDetalleVentas = new List<DetalleVentas>();
                List<VentasEst> listVentasEstablecimiento = new List<VentasEst>();
                List<DetalleExportaciones> listDetalleExportaciones = new List<DetalleExportaciones>();

                SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("call " + Database.DB_NAME + ".SYP_SP_SRI_ATS_REPORTE_VENTAS ('" + fechaIni + "','" + fechaFin + "',null)");
                string[] columnas = { "Col1", "Col2", "Col3", "IDENTIFICACION", "Col5", "Col6", "Col7", "Col8", "Col9", "EMISION", "Col11", "Col12", "SECUENC.", "Col14", "Col15", "Col16", "Col17", "Col18", "Col19", "Col20", "Col21", "Col22", "Col23", "Col24", "Col25", "Col26", "Col27", "Col28", "Col29", "Col30", "Col31", "Col32", "Col33", "Col34", "Col35", "Col36", "Col37", "Col38", "Col39", "Col40", "Col41", "Col42", "Col43", "EXPORTACION", "Col45", "Col46", "Col47", "Col48", "Col49", "REGIMEN", "Col51", "Col52", "Col53", "Col54", "Col55", "Col56", "Col57", "Col58", "Col59", "Col60", "Col61", "Col62" };

                var xmlObject = oRecordSet.GetAsXML();
                
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.LoadXml(xmlObject);
                XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");

                List<Parametro> param = CargarParametros(oCompany);
                var ventasParametro = param.FirstOrDefault(x => x.Code == "ventas_ATS");

                oCompany.Disconnect();

                foreach (XmlNode node in nodes)
                {

                    var tipo = node.SelectSingleNode(columnas[9]).InnerText;
                    if (ventasParametro.Name.Trim() == "NO" && tipo != "F") continue;

                    int index = -1;
                    string tipoComprobante_aux = node.SelectSingleNode(columnas[0]).InnerText;
                    string exportacion = node.SelectSingleNode(columnas[43]).InnerText;

                    if (exportacion == "NO")
                    {
                        if (tipoComprobante_aux != "04")
                        {
                            if (listDetalleVentas != null && tipoComprobante_aux == "18" && clientExists(node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[9]).InnerText, listDetalleVentas, "18", out index))
                            {
                                DetalleVentas dv = listDetalleVentas[index];
                                dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                if (dv.idCliente != "9999999999999")
                                {
                                    dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                }
                                if (dv.tpIdCliente == "06")
                                {
                                    dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                    dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                }
                                dv.tipoComprobante = tipoComprobante_aux;
                                dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                dv.numeroComprobantes = (int.Parse(dv.numeroComprobantes) + int.Parse(node.SelectSingleNode(columnas[25]).InnerText)).ToString();
                                dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dv.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.baseImponible = Math.Abs(Math.Round(double.Parse(dv.baseImponible) + double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                //dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                //dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.montoIce = Math.Abs(Math.Round(double.Parse(dv.montoIce) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetIva = Math.Abs(Math.Round(double.Parse(dv.valorRetIva) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(dv.valorRetRenta) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.totalVenta = Math.Abs(Math.Round(double.Parse(dv.totalVenta) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                if (dv.tipoEmision == "F")
                                {
                                    double sumaVentasFisica = 0;
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                    dv.totalVentaFisica = Math.Abs(Math.Round(double.Parse(dv.totalVentaFisica) + sumaVentasFisica, 2)).ToString("F2");
                                }

                                dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;
                                if (node.SelectSingleNode(columnas[39]).InnerText != "" && dv.tipoComprobante != "04")
                                {
                                    FormasDePago formasDePago = new FormasDePago();
                                    formasDePago.formaPago = node.SelectSingleNode(columnas[39]).InnerText;
                                    dv.formasDePago = formasDePago;
                                }
                                if (tipoComprobante_aux == "04")
                                {
                                    dv.formasDePago = null;
                                }
                            }
                            else
                            {
                                if (listDetalleVentas != null && tipoComprobante_aux == "41" && clientExists(node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[9]).InnerText, listDetalleVentas, "41", out index))
                                {
                                    DetalleVentas dv = listDetalleVentas[index];
                                    dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                    dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                    if (dv.idCliente != "9999999999999")
                                    {
                                        dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                    }
                                    if (dv.tpIdCliente == "06")
                                    {
                                        dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                        dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                    }
                                    dv.tipoComprobante = tipoComprobante_aux;
                                    dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                    dv.numeroComprobantes = (int.Parse(dv.numeroComprobantes) + int.Parse(node.SelectSingleNode(columnas[25]).InnerText)).ToString();
                                    dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dv.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.baseImponible = Math.Abs(Math.Round(double.Parse(dv.baseImponible) + double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    //dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    //dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.montoIce = Math.Abs(Math.Round(double.Parse(dv.montoIce) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.valorRetIva = Math.Abs(Math.Round(double.Parse(dv.valorRetIva) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(dv.valorRetRenta) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    dv.totalVenta = Math.Abs(Math.Round(double.Parse(dv.totalVenta) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                    if (dv.tipoEmision == "F")
                                    {
                                        double sumaVentasFisica = 0;
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                        dv.totalVentaFisica = Math.Abs(Math.Round(double.Parse(dv.totalVentaFisica) + sumaVentasFisica, 2)).ToString("F2");
                                    }

                                    dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;
                                    if (node.SelectSingleNode(columnas[39]).InnerText != "" && dv.tipoComprobante != "04")
                                    {
                                        FormasDePago formasDePago = new FormasDePago();
                                        formasDePago.formaPago = node.SelectSingleNode(columnas[39]).InnerText;
                                        dv.formasDePago = formasDePago;
                                    }
                                    if (tipoComprobante_aux == "04")
                                    {
                                        dv.formasDePago = null;
                                    }
                                }
                                else
                                {
                                    if (listDetalleVentas != null && tipoComprobante_aux == "05" && clientExists(node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[9]).InnerText, listDetalleVentas, "05", out index))
                                    {
                                        DetalleVentas dv = listDetalleVentas[index];
                                        dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                        dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                        if (dv.idCliente != "9999999999999")
                                        {
                                            dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                        }
                                        if (dv.tpIdCliente == "06")
                                        {
                                            dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                            dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                        }
                                        dv.tipoComprobante = tipoComprobante_aux;
                                        dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                        dv.numeroComprobantes = (int.Parse(dv.numeroComprobantes) + int.Parse(node.SelectSingleNode(columnas[25]).InnerText)).ToString();
                                        dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dv.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.baseImponible = Math.Abs(Math.Round(double.Parse(dv.baseImponible) + double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.montoIce = Math.Abs(Math.Round(double.Parse(dv.montoIce) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.valorRetIva = Math.Abs(Math.Round(double.Parse(dv.valorRetIva) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(dv.valorRetRenta) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.totalVenta = Math.Abs(Math.Round(double.Parse(dv.totalVenta) + double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        if (dv.tipoEmision == "F")
                                        {
                                            double sumaVentasFisica = 0;
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            dv.totalVentaFisica = Math.Abs(Math.Round(double.Parse(dv.totalVentaFisica) + sumaVentasFisica, 2)).ToString("F2");
                                        }

                                        dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;
                                        if (node.SelectSingleNode(columnas[39]).InnerText != "" && dv.tipoComprobante != "04")
                                        {
                                            FormasDePago formasDePago = new FormasDePago();
                                            formasDePago.formaPago = node.SelectSingleNode(columnas[39]).InnerText;
                                            dv.formasDePago = formasDePago;
                                        }
                                        /*if (tipoComprobante_aux == "04")
                                        {
                                            dv.formasDePago = null;
                                        }
                                        */
                                    }
                                    else
                                    {
                                        DetalleVentas dv = new DetalleVentas();
                                        dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                        dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                        if (dv.idCliente != "9999999999999")
                                        {
                                            dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                        }
                                        if (dv.tpIdCliente == "06")
                                        {
                                            dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                            dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                        }
                                        dv.tipoComprobante = tipoComprobante_aux;
                                        dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                        dv.numeroComprobantes = node.SelectSingleNode(columnas[25]).InnerText;
                                        dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.baseImponible = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.montoIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        //dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        //dv.montoIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.montoIce = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.valorRetIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        dv.totalVenta = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                        if (dv.tipoEmision == "F")
                                        {
                                            double sumaVentasFisica = 0;
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            sumaVentasFisica += double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture);
                                            dv.totalVentaFisica = Math.Abs(Math.Round(sumaVentasFisica, 2)).ToString("F2");
                                        }
                                        else
                                            dv.totalVentaFisica = "0.00";
                                        dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;
                                        if (node.SelectSingleNode(columnas[31]).InnerText != "" && dv.tipoComprobante != "04")
                                        {
                                            FormasDePago formasDePago = new FormasDePago();
                                            formasDePago.formaPago = node.SelectSingleNode(columnas[39]).InnerText;
                                            dv.formasDePago = formasDePago;
                                        }
                                        if (tipoComprobante_aux.Trim() == "04")
                                        {
                                            dv.formasDePago = null;
                                        }
                                        listDetalleVentas.Add(dv);
                                    }
                                }
                            }
                        }
                        else
                        {
                            if (listDetalleVentas != null && tipoComprobante_aux == "04" && clientExists(node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[9]).InnerText, listDetalleVentas, "04", out index))
                            {
                                DetalleVentas dv = listDetalleVentas[index];
                                dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                if (dv.idCliente != "9999999999999")
                                {
                                    dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                }
                                if (dv.tpIdCliente == "06")
                                {
                                    dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                    dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                }
                                dv.tipoComprobante = tipoComprobante_aux;
                                dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                dv.numeroComprobantes = (int.Parse(dv.numeroComprobantes) + int.Parse(node.SelectSingleNode(columnas[25]).InnerText)).ToString();
                                dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(dv.baseNoGraIva) + double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.baseImponible = Math.Round(double.Parse(dv.baseImponible) + Math.Abs(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture)), 2).ToString("F2");
                                dv.baseImpGrav = Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dv.montoIva = Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                //dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(dv.baseImpGrav) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                //dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                //dv.montoIva = Math.Abs(Math.Round(double.Parse(dv.montoIva) + double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.montoIce = Math.Abs(Math.Round(double.Parse(dv.montoIce) + double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetIva = Math.Abs(Math.Round(double.Parse(dv.valorRetIva) + double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(dv.valorRetRenta) + double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.totalVenta = Math.Round(double.Parse(dv.totalVenta) + Math.Abs(double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture)), 2).ToString("F2");
                                if (dv.tipoEmision == "F")
                                {
                                    double sumaVentasFisica = 0;
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    dv.totalVentaFisica = Math.Abs(Math.Round(double.Parse(dv.totalVentaFisica) + sumaVentasFisica, 2)).ToString("F2");
                                }

                                dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;

                                dv.formasDePago = null;
                            }
                            else
                            {
                                DetalleVentas dv = new DetalleVentas();
                                dv.tpIdCliente = node.SelectSingleNode(columnas[2]).InnerText;
                                dv.idCliente = node.SelectSingleNode(columnas[3]).InnerText;
                                if (dv.idCliente != "9999999999999")
                                {
                                    dv.parteRelVtas = node.SelectSingleNode(columnas[5]).InnerText;
                                }
                                if (dv.tpIdCliente == "06")
                                {
                                    dv.tipoCliente = node.SelectSingleNode(columnas[6]).InnerText;
                                    dv.denoCli = node.SelectSingleNode(columnas[4]).InnerText;
                                }
                                dv.tipoComprobante = tipoComprobante_aux;
                                dv.tipoEmision = node.SelectSingleNode(columnas[9]).InnerText;
                                dv.numeroComprobantes = node.SelectSingleNode(columnas[25]).InnerText;
                                dv.baseNoGraIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.baseImponible = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                //dv.baseImpGrav = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.baseImpGrav = Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                dv.montoIva = Math.Round(double.Parse(node.SelectSingleNode(columnas[26]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[27]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[29]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[30]).InnerText, System.Globalization.CultureInfo.InvariantCulture) + double.Parse(node.SelectSingleNode(columnas[31]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2).ToString("F2");
                                //dv.montoIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[28]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.montoIce = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[32]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetIva = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[34]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.valorRetRenta = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[35]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                dv.totalVenta = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[33]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                if (dv.tipoEmision == "F")
                                {
                                    double sumaVentasFisica = 0;
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    dv.totalVentaFisica = Math.Abs(Math.Round(sumaVentasFisica, 2)).ToString("F2");
                                }
                                else
                                    dv.totalVentaFisica = "0.00";
                                dv.establecimiento = node.SelectSingleNode(columnas[10]).InnerText;

                                dv.formasDePago = null;

                                listDetalleVentas.Add(dv);
                            }
                        }

                        VentasEst ve = new VentasEst();
                        ve.codEstab = node.SelectSingleNode(columnas[10]).InnerText;
                        if (node.SelectSingleNode(columnas[9]).InnerText == "F")
                        {
                            double sumaVentasFisica = 0;
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[16]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[17]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[18]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[19]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[20]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[21]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[22]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[23]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            sumaVentasFisica += Math.Round(double.Parse(node.SelectSingleNode(columnas[24]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                            ve.ventasEstab = sumaVentasFisica.ToString();
                        }
                        else
                        {
                            ve.ventasEstab = "0.00";
                        }
                        ve.ivaComp = "0.00";
                        listVentasEstablecimiento.Add(ve);
                    }
                    else
                    {
                        // Inicio Exportaciones
                        if (exportacion == "SI")
                        {
                            if (listDetalleExportaciones != null && clientExistsExportaciones(node.SelectSingleNode(columnas[3]).InnerText, node.SelectSingleNode(columnas[10]).InnerText, node.SelectSingleNode(columnas[11]).InnerText, node.SelectSingleNode(columnas[12]).InnerText, listDetalleExportaciones, out index))
                            {
                                DetalleExportaciones de = listDetalleExportaciones[index];
                                if (node.SelectSingleNode(columnas[2]).InnerText != null)
                                { de.tpIdClienteEx = node.SelectSingleNode(columnas[2]).InnerText; }
                                else { de.tpIdClienteEx = null; }
                                if (node.SelectSingleNode(columnas[3]).InnerText != null)
                                { de.idClienteEx = node.SelectSingleNode(columnas[3]).InnerText; }
                                else { de.idClienteEx = null; }
                                if (node.SelectSingleNode(columnas[5]).InnerText != null)
                                { de.parteRelExp = node.SelectSingleNode(columnas[5]).InnerText; }
                                else { de.parteRelExp = null; }
                                if (node.SelectSingleNode(columnas[6]).InnerText != null)
                                { de.tipoCli = node.SelectSingleNode(columnas[6]).InnerText; }
                                else { de.tipoCli = null; }
                                if (node.SelectSingleNode(columnas[4]).InnerText != null)
                                { de.denoExpCli = node.SelectSingleNode(columnas[4]).InnerText; }
                                else { de.denoExpCli = null; }
                                if (node.SelectSingleNode(columnas[55]).InnerText != "")
                                { de.tipoRegi = node.SelectSingleNode(columnas[55]).InnerText; }
                                else { de.tipoRegi = null; }
                                if (node.SelectSingleNode(columnas[44]).InnerText != "")
                                { de.paisEfecPagoGen = node.SelectSingleNode(columnas[44]).InnerText; }
                                else { de.paisEfecPagoGen = null; }
                                if (node.SelectSingleNode(columnas[44]).InnerText != "")
                                { de.paisEfecExp = node.SelectSingleNode(columnas[44]).InnerText; }
                                else { de.paisEfecExp = null; }
                                if (node.SelectSingleNode(columnas[46]).InnerText != "")
                                {
                                    de.exportacionDe = node.SelectSingleNode(columnas[46]).InnerText;
                                    if (de.exportacionDe == "03")
                                    {

                                        if (node.SelectSingleNode(columnas[59]).InnerText != "")
                                        { de.tipIngExt = node.SelectSingleNode(columnas[59]).InnerText; }
                                        else { de.tipIngExt = null; }
                                        if (node.SelectSingleNode(columnas[55]).InnerText != "")
                                        { de.tipoRegi = node.SelectSingleNode(columnas[55]).InnerText; }
                                        else { de.tipoRegi = null; }
                                    }
                                }
                                else { de.exportacionDe = null; }
                                if (node.SelectSingleNode(columnas[0]).InnerText != "")
                                { de.tipoComprobante = node.SelectSingleNode(columnas[0]).InnerText; }
                                else { de.tipoComprobante = null; }
                                if (node.SelectSingleNode(columnas[47]).InnerText != "")
                                { de.distAduanero = node.SelectSingleNode(columnas[47]).InnerText; }
                                else { de.distAduanero = null; }
                                if (node.SelectSingleNode(columnas[48]).InnerText != "")
                                { de.anio = node.SelectSingleNode(columnas[48]).InnerText; }
                                else { de.anio = null; }
                                if (node.SelectSingleNode(columnas[49]).InnerText != "")
                                { de.regimen = node.SelectSingleNode(columnas[49]).InnerText; }
                                else { de.regimen = null; }
                                if (node.SelectSingleNode(columnas[50]).InnerText != "")
                                { de.correlativo = node.SelectSingleNode(columnas[50]).InnerText; }
                                else { de.correlativo = null; }
                                if (node.SelectSingleNode(columnas[52]).InnerText != "")
                                { de.docTransp = node.SelectSingleNode(columnas[52]).InnerText; }
                                else { de.docTransp = null; }
                                de.fechaEmbarque = DateTime.ParseExact(node.SelectSingleNode(columnas[52]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                de.valorFOB = Math.Abs(Math.Round(double.Parse(de.valorFOB) + double.Parse(node.SelectSingleNode(columnas[53]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                de.valorFOBComprobante = Math.Abs(Math.Round(double.Parse(de.valorFOBComprobante) + double.Parse(node.SelectSingleNode(columnas[54]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                if (node.SelectSingleNode(columnas[10]).InnerText != "")
                                { de.establecimiento = node.SelectSingleNode(columnas[10]).InnerText; }
                                else { de.establecimiento = null; }
                                if (node.SelectSingleNode(columnas[11]).InnerText != "")
                                { de.puntoEmision = node.SelectSingleNode(columnas[11]).InnerText; }
                                else { de.puntoEmision = null; }
                                if (node.SelectSingleNode(columnas[12]).InnerText != "")
                                { de.secuencial = node.SelectSingleNode(columnas[12]).InnerText; }
                                else { de.secuencial = null; }
                                if (node.SelectSingleNode(columnas[13]).InnerText != "")
                                { de.autorizacion = node.SelectSingleNode(columnas[13]).InnerText; }
                                else { de.autorizacion = null; }
                                de.fechaEmision = DateTime.ParseExact(node.SelectSingleNode(columnas[14]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                if (node.SelectSingleNode(columnas[52]).InnerText != "")
                                { de.ingExtGravOtroPais = node.SelectSingleNode(columnas[60]).InnerText; }
                                else { de.ingExtGravOtroPais = null; }
                            }
                            else
                            {
                                DetalleExportaciones de = new DetalleExportaciones();
                                if (node.SelectSingleNode(columnas[2]).InnerText != null)
                                { de.tpIdClienteEx = node.SelectSingleNode(columnas[2]).InnerText; }
                                else { de.tpIdClienteEx = null; }
                                if (node.SelectSingleNode(columnas[3]).InnerText != null)
                                { de.idClienteEx = node.SelectSingleNode(columnas[3]).InnerText; }
                                else { de.idClienteEx = null; }
                                if (node.SelectSingleNode(columnas[5]).InnerText != null)
                                { de.parteRelExp = node.SelectSingleNode(columnas[5]).InnerText; }
                                else { de.parteRelExp = null; }
                                if (node.SelectSingleNode(columnas[6]).InnerText != null)
                                { de.tipoCli = node.SelectSingleNode(columnas[6]).InnerText; }
                                else { de.tipoCli = null; }
                                if (node.SelectSingleNode(columnas[4]).InnerText != null)
                                { de.denoExpCli = node.SelectSingleNode(columnas[4]).InnerText; }
                                else { de.denoExpCli = null; }
                                if (node.SelectSingleNode(columnas[55]).InnerText != "")
                                { de.tipoRegi = node.SelectSingleNode(columnas[55]).InnerText; }
                                else { de.tipoRegi = null; }
                                if (node.SelectSingleNode(columnas[44]).InnerText != "")
                                { de.paisEfecPagoGen = node.SelectSingleNode(columnas[44]).InnerText; }
                                else { de.paisEfecPagoGen = null; }
                                if (node.SelectSingleNode(columnas[44]).InnerText != "")
                                { de.paisEfecExp = node.SelectSingleNode(columnas[44]).InnerText; }
                                else { de.paisEfecExp = null; }
                                if (node.SelectSingleNode(columnas[46]).InnerText != "")
                                {
                                    de.exportacionDe = node.SelectSingleNode(columnas[46]).InnerText;
                                    if (de.exportacionDe == "03")
                                    {

                                        if (node.SelectSingleNode(columnas[59]).InnerText != "")
                                        { de.tipIngExt = node.SelectSingleNode(columnas[59]).InnerText; }
                                        else { de.tipIngExt = null; }
                                        if (node.SelectSingleNode(columnas[55]).InnerText != "")
                                        { de.tipoRegi = node.SelectSingleNode(columnas[55]).InnerText; }
                                        else { de.tipoRegi = null; }
                                    }
                                }
                                else { de.exportacionDe = null; }
                                if (node.SelectSingleNode(columnas[0]).InnerText != "")
                                { de.tipoComprobante = node.SelectSingleNode(columnas[0]).InnerText; }
                                else { de.tipoComprobante = null; }
                                if (node.SelectSingleNode(columnas[47]).InnerText != "")
                                { de.distAduanero = node.SelectSingleNode(columnas[47]).InnerText; }
                                else { de.distAduanero = null; }
                                if (node.SelectSingleNode(columnas[48]).InnerText != "")
                                { de.anio = node.SelectSingleNode(columnas[48]).InnerText; }
                                else { de.anio = null; }
                                if (node.SelectSingleNode(columnas[49]).InnerText != "")
                                { de.regimen = node.SelectSingleNode(columnas[49]).InnerText; }
                                else { de.regimen = null; }
                                if (node.SelectSingleNode(columnas[50]).InnerText != "")
                                { de.correlativo = node.SelectSingleNode(columnas[50]).InnerText; }
                                else { de.correlativo = null; }
                                if (node.SelectSingleNode(columnas[51]).InnerText != "")
                                { de.docTransp = node.SelectSingleNode(columnas[51]).InnerText; }
                                else { de.docTransp = null; }
                                de.fechaEmbarque = DateTime.ParseExact(node.SelectSingleNode(columnas[52]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);
                                de.valorFOB = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[53]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                de.valorFOBComprobante = Math.Abs(Math.Round(double.Parse(node.SelectSingleNode(columnas[54]).InnerText, System.Globalization.CultureInfo.InvariantCulture), 2)).ToString("F2");
                                if (node.SelectSingleNode(columnas[10]).InnerText != "")
                                { de.establecimiento = node.SelectSingleNode(columnas[10]).InnerText; }
                                else { de.establecimiento = null; }
                                if (node.SelectSingleNode(columnas[11]).InnerText != "")
                                { de.puntoEmision = node.SelectSingleNode(columnas[11]).InnerText; }
                                else { de.puntoEmision = null; }
                                if (node.SelectSingleNode(columnas[12]).InnerText != "")
                                { de.secuencial = node.SelectSingleNode(columnas[12]).InnerText; }
                                else { de.secuencial = null; }
                                if (node.SelectSingleNode(columnas[13]).InnerText != "")
                                { de.autorizacion = node.SelectSingleNode(columnas[13]).InnerText; }
                                else { de.autorizacion = null; }
                                de.fechaEmision = DateTime.ParseExact(node.SelectSingleNode(columnas[14]).InnerText, "yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture).ToString("dd/MM/yyyy").Substring(0, 10);

                                if (node.SelectSingleNode(columnas[60]).InnerText != "")
                                { de.ingExtGravOtroPais = node.SelectSingleNode(columnas[60]).InnerText; }
                                else { de.ingExtGravOtroPais = null; }

                                listDetalleExportaciones.Add(de);
                            }
                        }
                        // Fin Exportaciones
                    }

                }

                //oCompany.Disconnect();

                // Ventas
                if (listDetalleVentas.Count > 0)
                {
                    ventas = listDetalleVentas;
                    var resultV = ventas.Sum(x => double.Parse(x.totalVentaFisica));
                    totalVentas = double.Parse(resultV.ToString()).ToString();
                }
                else
                {
                    ventas = null;
                    totalVentas = double.Parse("0").ToString();
                }

                List<VentasEst> listVentasEstablecimiento2 = new List<VentasEst>();
                var result = listVentasEstablecimiento
                                                    .GroupBy(x => x.codEstab)
                                                    .Select(g => new
                                                    {
                                                        establecimiento = g.Key,
                                                        Total = g.Sum(x => double.Parse(x.ventasEstab))
                                                    }).ToList();

                for (int i = 0; i < result.Count; i++)
                {
                    VentasEst ve = new VentasEst();
                    ve.codEstab = result[i].establecimiento;
                    ve.ventasEstab = Math.Abs(Math.Round(double.Parse(result[i].Total.ToString()), 2)).ToString("F2");
                    ve.ivaComp = "0.00";
                    if (ve.codEstab != "")
                        listVentasEstablecimiento2.Add(ve);
                }

                string numeEstab = "000" + listVentasEstablecimiento2.Count.ToString();
                numEstabRuc = numeEstab.Substring(numeEstab.Length - 3);

                if (listVentasEstablecimiento2.Count > 0)
                {
                    ventasEstablecimiento = listVentasEstablecimiento2;
                }
                else
                {
                    ventasEstablecimiento = null;
                    numEstabRuc = "001";
                }

                // Exportaciones
                if (listDetalleExportaciones.Count > 0)
                {
                    exportaciones = listDetalleExportaciones;
                }
                else
                {
                    exportaciones = null;
                }

            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

    }
}