using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;
//using DotNetSriUtil;
using System.Xml;
using System.IO;
using Ats.Entities;
using Ats.Utils;
using System.Windows.Forms;
using Application = SAPbouiCOM.Framework.Application;
using static System.Windows.Forms.LinkLabel;
using System.Xml.Linq;
using System.IO.Ports;
using SAPbobsCOM;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Globalization;
using System.Drawing;
using System.Xml;
using System.Text.RegularExpressions;
using Ats.SRI;

namespace Ats
{
    [FormAttribute("Ats.CargaXML", "CargaXML.b1f")]
    class CargaXML : UserFormBase
    {
        public delegate void CambiarProgresoDelegado1(int pporc);
        delegate void CambiarProgresoDelegado(string texto, int valor);

        delegate void DelegadoDescargarXml(string sAno, string sMes, string sDia, string sTipoComprobante);

        SriUtil objSriUtil = new SriUtil();



        private string sAno = "";
        private string sMes = "";
        private string sDia = "";
        private bool flag = false;

        string sTipoComprobante = "0";

        public CargaXML()
        {
        }
        public static List<Parametro> CargarParametros(SAPbobsCOM.Company oCompany)
        {
            List<Parametro> salida = new List<Parametro>();
            try
            {

                SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"@LVS_PARAMS\"");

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
        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        /// 

        public override void OnInitializeComponent()
        {
            //carga ruta si es diferente a la que esta por defecto
            SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
            List<Parametro> param = CargarParametros(oCompany);
            string userName = "";
            // Obtener la ruta adicional (si existe)
            try
            {
                var RutaAdicionalParam = param.FirstOrDefault(x => x.Code == "RutaAdicional");

                // Si el parámetro existe, no está vacío y no es "0", se usa esa ruta; de lo contrario, se usa la ruta por defecto
                userName = (!string.IsNullOrWhiteSpace(RutaAdicionalParam?.Name) && RutaAdicionalParam.Name.Trim() != "0")
                    ? RutaAdicionalParam.Name
                    : $"C:\\Users\\{System.Environment.UserName}\\Documents\\LVS\\CargaXML\\xmls";
            }
            catch (Exception e)
            {
                Application.SBO_Application.StatusBar.SetText(
                    $"Error cargando parámetros: {e.Message}",
                    SAPbouiCOM.BoMessageTime.bmt_Long,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );

                // En caso de error, usar la ruta por defecto
                userName = $"C:\\Users\\{System.Environment.UserName}\\Documents\\LVS\\CargaXML\\xmls";
            }

            // Asignar la ruta al campo de texto y asegurarse de que la carpeta exista
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("Item_6").Specific));
            this.EditText1.Value = userName;
            System.IO.Directory.CreateDirectory(userName);
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_5").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("Item_3").Specific));
            this.Button2 = ((SAPbouiCOM.Button)(this.GetItem("Item_10").Specific));
            this.Button2.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button2_ClickBefore);
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_1").Specific));
            this.Button0.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button0_ClickBefore);
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_0").Specific));
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_7").Specific));
            this.Button1.ClickBefore += new SAPbouiCOM._IButtonEvents_ClickBeforeEventHandler(this.Button1_ClickBefore);
            this.CheckBox1 = ((SAPbouiCOM.CheckBox)(this.GetItem("CboMES").Specific));
            this.CheckBox1.Checked = false;
            this.OnCustomInitialize();

        }

       
        public override void OnInitializeFormEvents()
        {
        }

        private void OnCustomInitialize()
        {
            SAPbouiCOM.ValidValues validValues = this.ComboBox0.ValidValues;
            //validValues.Add("0", "Todos");
            validValues.Add("1", "Factura");
            /*validValues.Add("2", "Liquidación de compra de bienes y prestación de servicios");
            validValues.Add("3", "Notas de Crédito");
            validValues.Add("4", "Notas de Débito");*/
            validValues.Add("6", "Comprobante de Retención");
        }

        private SAPbouiCOM.Button Button2;
        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.CheckBox CheckBox1;

        private void Button2_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            Application.SBO_Application.StatusBar.SetText("Iniciando proceso...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            BubbleEvent = true;
            // Validar EditText
            if (string.IsNullOrWhiteSpace(EditText0.Value))
            {
                Application.SBO_Application.MessageBox("Debe ingresar el valor en el campo de texto.");
                BubbleEvent = false;
                return;
            }

            // Validar ComboBox
            if (ComboBox0.Selected == null || string.IsNullOrWhiteSpace(ComboBox0.Value))
            {
                Application.SBO_Application.MessageBox("Debe seleccionar una opción en el Tipo de documento.");
                BubbleEvent = false;
                return;
            }

            string sPathDownload = this.EditText1.Value;


            SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
            SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"@LVS_CRED_SRI\"");

            var xmlObject = oRecordSet.GetAsXML();

            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(xmlObject);
            XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");
            string ruc = "";
            foreach (XmlNode node in nodes)
            {
                objSriUtil.sSriUsuario = node.SelectSingleNode("U_RUC").InnerText;
                ruc = node.SelectSingleNode("U_RUC").InnerText;
                objSriUtil.sSriPassword = node.SelectSingleNode("U_Clave").InnerText;
            }

            if (sPathDownload != "" && objSriUtil.sSriUsuario != "" && objSriUtil.sSriPassword != "")
            {
                objSriUtil.bFormatoLargo = true;
                objSriUtil.bshowChrome = true; // true: Mostrar navegador Chrome - false: Ocultar navegador Chrome 
                objSriUtil.bComprobanteAutXml = true;
                objSriUtil.bComprobanteXml = false;
                objSriUtil.setDirectoryDownload(sPathDownload);
                this.sAno = EditText0.Value.Substring(0, 4);
                this.sMes = Int16.Parse(EditText0.Value.Substring(4, 2)).ToString();
                this.sDia = Int16.Parse(EditText0.Value.Substring(6, 2)).ToString();
                if (CheckBox1.Checked == true)
                {
                    this.sDia = "0";
                }

                try
                {
                    this.sTipoComprobante = ComboBox0.Value;
                }
                catch
                {
                    this.sTipoComprobante = "0";
                }


                //objSriUtil.bComprobanteAutXml = false;
                List<Parametro> param = CargarParametros(oCompany);

                try
                {
                    var ciAdicionalParam = param.FirstOrDefault(x => x.Code == "ciAdicional");

                    // Verifica si el parámetro existe antes de acceder a .Name
                    objSriUtil.sSriCiAdicional = ciAdicionalParam?.Name ?? string.Empty;
                }
                catch (Exception e)
                {
                    Application.SBO_Application.StatusBar.SetText(
                        $"Error cargando parámetros: {e.Message}",
                        SAPbouiCOM.BoMessageTime.bmt_Long,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                    );
                }

                var sdirectorio = TiposDocs.ObtenerDirectorioPorTipo(sTipoComprobante);

                var strDirectorioDescarga = sPathDownload + "\\"
                                          + ruc + "\\"
                                          + sdirectorio;

                // 🧹 limpiar SOLO este directorio (una vez)
                if (!Directory.Exists(strDirectorioDescarga))
                {
                    Directory.CreateDirectory(strDirectorioDescarga);
                }
                else
                {
                    DirectoryInfo di = new DirectoryInfo(strDirectorioDescarga);

                    foreach (FileInfo file in di.GetFiles())
                    {
                        // solo XML y PDF
                        if (file.Extension.Equals(".xml", StringComparison.OrdinalIgnoreCase) ||
                            file.Extension.Equals(".pdf", StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                file.Delete();
                            }
                            catch (IOException)
                            {
                                // archivo en uso → se ignora
                            }
                        }
                    }
                }

                try
                {
                    var bot = param.FirstOrDefault(x => x.Code == "bot");
                    if (bot.Name == "1") // Usa el nombre correcto de la propiedad aquí
                    {
                        Thread hilo = new Thread(() =>
                        {
                            if (!objSriUtil.DescargarComprobantesRecibidos_Captchat(this.sAno, this.sMes, this.sDia, this.sTipoComprobante, "", ""))
                            {
                                //Application.SBO_Application.MessageBox("ERROR");
                                Application.SBO_Application.MessageBox("ERROR " + objSriUtil.sErrorMessage);
                                return;
                            }
                            Application.SBO_Application.StatusBar.SetText("Proceso completado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            Application.SBO_Application.MessageBox("Los archivos se han descargado correctamente");
                        });

                        hilo.Start();
                    }
                    else
                    {

                        Thread hilo = new Thread(() =>
                        {
                            if (!objSriUtil.DescargarComprobantesRecibidos(this.sAno, this.sMes, this.sDia, this.sTipoComprobante, "", ""))
                            {
                                //Application.SBO_Application.MessageBox("ERROR");
                                Application.SBO_Application.MessageBox("ERROR " + objSriUtil.sErrorMessage);
                                return;
                            }
                            Application.SBO_Application.StatusBar.SetText("Proceso completado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            Application.SBO_Application.MessageBox("Los archivos se han descargado correctamente");
                        });

                        hilo.Start();
                    }


                }
                catch (Exception e)
                {
                    Application.SBO_Application.StatusBar.SetText(
                       $"Error cargando parámetros: {e.Message}",
                       SAPbouiCOM.BoMessageTime.bmt_Long,
                       SAPbouiCOM.BoStatusBarMessageType.smt_Error
                   );
                }

            }
        }

        private SAPbouiCOM.Button Button0;

        private void RunLongRunningFunction()
        {
            string folderPath = this.EditText1.Value;
            SAPbobsCOM.Company oCompany = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany();
            SAPbobsCOM.Recordset oRecordSet = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            oRecordSet.DoQuery("select * from " + Database.DB_NAME + ".\"@LVS_CRED_SRI\"");
            var xmlObject = oRecordSet.GetAsXML();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.LoadXml(xmlObject);
            XmlNodeList nodes = xmlDoc.GetElementsByTagName("row");


            string[] files = Directory.GetFiles(folderPath, "*.xml", SearchOption.AllDirectories);
            Application.SBO_Application.StatusBar.SetText("Iniciando carga de documentos...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            foreach (string file in files)
            {
                xmlDoc = new XmlDocument();
                xmlDoc.Load(file);

                // Convertir el XML a una cadena de texto
                string xmlContent = xmlDoc.OuterXml;
                string contentToProcess;

                string fechaAutorizacion = string.Empty;

                XmlNode nodeFecha = xmlDoc.SelectSingleNode("//fechaAutorizacion");

                if (nodeFecha != null && DateTime.TryParse(nodeFecha.InnerText, out DateTime fechaConvertida))
                {
                    fechaAutorizacion = fechaConvertida.ToString("dd-MM-yyyy");
                }
                else
                {
                    // Valor por defecto si no se encuentra el tag o no se puede parsear
                    fechaAutorizacion = string.Empty; // o DateTime.MinValue.ToString("yyyy-MM-dd")

                }

                // Expresión regular para encontrar el contenido dentro de CDATA
                string pattern = @"<!\[CDATA\[(.*?)\]\]>";

                try
                {
                    Match match = Regex.Match(xmlContent, pattern, RegexOptions.Singleline);



                    if (match.Success)
                    {
                        // Extraer el contenido dentro de CDATA
                        contentToProcess = match.Groups[1].Value;
                    }
                    else
                    {
                        // Si no hay CDATA, usar el contenido completo
                        contentToProcess = xmlContent;
                    }
                    xmlDoc.LoadXml(contentToProcess);
                }
                catch (XmlException e)
                {

                    Application.SBO_Application.StatusBar.SetText($"Error en XML procesado: {e.Message}", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }


                // Cargar el contenido procesado en el mismo XmlDocument


                // Ahora extraer la información necesaria del XML modificado
                string claveAcceso = "";
                string codDoc = "";
                string estab = "";
                string ptoEmi = "";
                string secuencial = "";
                string fechaEmision = "";
                string ruc = "";
                string versionValue = "";
                string importetotal = "";
                string razonSocial = "";

                XmlNode tagClaveAcceso = xmlDoc.SelectSingleNode("//claveAcceso");
                XmlNode tagCodDoc = xmlDoc.SelectSingleNode("//codDoc");
                XmlNode tagEstab = xmlDoc.SelectSingleNode("//estab");
                XmlNode tagPtoEmi = xmlDoc.SelectSingleNode("//ptoEmi");
                XmlNode tagSecuencial = xmlDoc.SelectSingleNode("//secuencial");
                XmlNode tagFechaEmision = xmlDoc.SelectSingleNode("//fechaEmision");
                XmlNode tagRuc = xmlDoc.SelectSingleNode("//ruc");
                XmlNode tagcomprobanteRetencion = xmlDoc.SelectSingleNode("//comprobanteRetencion");
                XmlNodeList tagDetalles = xmlDoc.SelectNodes("//detalle");
                XmlNodeList tagRetenciones = xmlDoc.SelectNodes("//retencion");
                XmlNode tagimporteTotal = xmlDoc.SelectSingleNode("//importeTotal");
                XmlNode tagrazonSocial = xmlDoc.SelectSingleNode("//razonSocial");

                if (tagrazonSocial != null)
                {
                    razonSocial = tagrazonSocial.InnerText;
                }
                if (tagcomprobanteRetencion != null)
                {
                    XmlAttribute versionAttribute = tagcomprobanteRetencion.Attributes["version"];
                    versionValue = versionAttribute.Value;
                }
                if (tagimporteTotal != null)
                {
                    importetotal = tagimporteTotal.InnerText;
                }
                if (tagClaveAcceso != null)
                {
                    claveAcceso = tagClaveAcceso.InnerText;
                }
                if (tagCodDoc != null)
                {
                    codDoc = tagCodDoc.InnerText;
                }
                if (tagEstab != null)
                {
                    estab = tagEstab.InnerText;
                }
                if (tagPtoEmi != null)
                {
                    ptoEmi = tagPtoEmi.InnerText;
                }
                if (tagSecuencial != null)
                {
                    secuencial = tagSecuencial.InnerText;
                }
                if (tagFechaEmision != null)
                {
                    fechaEmision = tagFechaEmision.InnerText;
                }
                if (tagRuc != null)
                {
                    ruc = tagRuc.InnerText;
                }


                SAPbobsCOM.Documents oDocumento = null;

                switch (codDoc)
                {
                    #region FACTURA
                    case "01":

                        Application.SBO_Application.StatusBar.SetText("Cargando Facturas...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        SAPbobsCOM.Recordset oRecordSet0 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                        oRecordSet0.DoQuery("select \"DocEntry\" from " + Database.DB_NAME + ".\"OPCH\" where \"U_SYP_NROAUTO\" = '" + claveAcceso + "'");//Sypsoft
                        xmlObject = oRecordSet0.GetAsXML();

                        xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        nodes = xmlDoc.GetElementsByTagName("row");

                        string codigoentry = "0";
                        string nombre = "Factura";
                        foreach (XmlNode node in nodes)
                        {
                            codigoentry = node.SelectSingleNode("DocEntry").InnerText;
                        }

                        SAPbobsCOM.Recordset oRecordSet1 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet1.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@LVS_INV_DOC\" where \"U_NroAutorizacion\" = '" + claveAcceso + "'");

                        SAPbobsCOM.Recordset oRecordSet2 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet2.DoQuery("SELECT MAX(CAST(\"Code\" AS INTEGER)) AS \"UltimoCode\" FROM " + Database.DB_NAME + ".\"@LVS_INV_DOC\"");

                        int cont = 0;

                        if (!oRecordSet2.EoF)
                        {
                            // Verifica que el campo no esté vacío o nulo
                            if (!string.IsNullOrEmpty(oRecordSet2.Fields.Item("UltimoCode").Value.ToString()))
                            {
                                cont = Convert.ToInt32(oRecordSet2.Fields.Item("UltimoCode").Value);
                            }
                        }



                        SAPbobsCOM.Recordset oRecordSet3 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet3.DoQuery("select \"CardCode\",\"U_LVS_XML\" from " + Database.DB_NAME + ".\"OCRD\" where \"LicTradNum\" = '" + ruc + "' and \"CardType\"='S'");

                        string cardCode = "";
                        string U_LVS_XML = "";
                        xmlObject = oRecordSet3.GetAsXML();

                        xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            cardCode = node.SelectSingleNode("CardCode").InnerText;
                            U_LVS_XML = node.SelectSingleNode("U_LVS_XML").InnerText;

                        }


                        if (codigoentry == "0" && oRecordSet1.RecordCount == 0 && cardCode != "")
                        {
                            try
                            {
                                cont++;
                                nombre = nombre + cont.ToString();
                                oDocumento = (SAPbobsCOM.Documents)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDrafts);  // factura?
                                oDocumento.CardCode = cardCode;
                                oDocumento.DocObjectCode = SAPbobsCOM.BoObjectTypes.oPurchaseInvoices;
                                oDocumento.DocDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);

                                var oCompanyService = oCompany.GetCompanyService();
                                var generalService = oCompanyService.GetGeneralService("LVS_INV_DOC"); //Poner nombre del UDO
                                var generalData = (SAPbobsCOM.GeneralData)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                var generalParams = (SAPbobsCOM.GeneralDataParams)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                
                                generalData.SetProperty("Code", cont.ToString());
                               
                                generalData.SetProperty("Name", nombre);

                                if (importetotal != "")
                                {
                                    if (Utils.Validaciones.ExisteCampoUDO(oCompany, "@LVS_INV_DOC", "U_Total"))
                                    {
                                        generalData.SetProperty("U_Total", importetotal);
                                    }

                                }
                                if (claveAcceso != "")
                                {
                                    oDocumento.UserFields.Fields.Item("U_SYP_NROAUTO").Value = claveAcceso;
                                    generalData.SetProperty("U_NroAutorizacion", claveAcceso);

                                }
                                if (codDoc != "")
                                {
                                    oDocumento.UserFields.Fields.Item("U_SYP_MDTD").Value = codDoc;
                                    generalData.SetProperty("U_TipoDoc", codDoc);
                                }
                                if (estab != "")
                                {
                                    oDocumento.UserFields.Fields.Item("U_SYP_SERIESUC").Value = estab;
                                    generalData.SetProperty("U_Establecimiento", estab);
                                }
                                if (ptoEmi != "")
                                {
                                    oDocumento.UserFields.Fields.Item("U_SYP_MDSD").Value = ptoEmi;
                                    generalData.SetProperty("U_PuntoEmi", ptoEmi);
                                }
                                if (secuencial != "")
                                {
                                    oDocumento.UserFields.Fields.Item("U_SYP_MDCD").Value = secuencial;
                                    generalData.SetProperty("U_Secuencial", secuencial);
                                }
                                if (fechaEmision != "")
                                {
                                    oDocumento.TaxDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                    generalData.SetProperty("U_FechaEmi", DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                }
                                if (ruc != "")
                                {
                                    generalData.SetProperty("U_RUC", ruc);
                                }
                                if (fechaAutorizacion != "")
                                {

                                    oDocumento.UserFields.Fields.Item("U_SYP_FECHAUTOR").Value = DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                    generalData.SetProperty("U_FechaAutorizacion", DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                }

                                //Total del Documento 

                                List<Parametro> Nivel_Facturacion = CargarParametros(oCompany);
                                var name_u = "";
                                name_u = Nivel_Facturacion.Where(q => q.Code == "Nivel_Facturacion").FirstOrDefault().Name;

                                List<Catalogo> catalogos = new List<Catalogo>();
                                List<ConfigImpuestos> configImpuestos = new List<ConfigImpuestos>();

                                bool validaItem = true;
                                var x = 0;
                                int irrcode;
                                string errmsg;

                                if (name_u == "2")
                                {
                                    oDocumento.DocType = SAPbobsCOM.BoDocumentTypes.dDocument_Service;
                                    //esto es para detalle tipo servicio 
                                    foreach (XmlNode rfc in tagDetalles)
                                    {
                                        XmlDocument xmlDet = new XmlDocument();
                                        xmlDet.LoadXml(rfc.OuterXml);

                                        XmlNode descripcion = xmlDet.SelectSingleNode("//descripcion");
                                        XmlNode baseImponible = xmlDet.SelectSingleNode("//baseImponible");
                                        XmlNode codigoTarifa = xmlDet.SelectSingleNode("//codigoPorcentaje");
                                        double valbaseImponible = Math.Round(double.Parse(baseImponible.InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                        string valcodigoTarifa = codigoTarifa.InnerText;
                                        oDocumento.Lines.ItemDescription = descripcion.InnerText;
                                        oDocumento.Lines.LineTotal = valbaseImponible;
                                        

                                        SAPbobsCOM.Recordset oRecordSet5 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        oRecordSet5.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@SYP_IVA_FE_ATS\" where \"U_SYP_CODFE18\" = '" + valcodigoTarifa + "' ORDER BY \"Code\" LIMIT 1"); //revisar
                                        xmlObject = oRecordSet5.GetAsXML();
                                        xmlDoc = new XmlDocument();
                                        xmlDoc.LoadXml(xmlObject);
                                        nodes = xmlDoc.GetElementsByTagName("row");
                                        string code = "";

                                        foreach (XmlNode node in nodes)
                                        {
                                            code = node.SelectSingleNode("Code").InnerText;
                                            oDocumento.Lines.TaxCode = code;
                                        }
                                        oDocumento.Lines.Add();

                                    }
                                    x = oDocumento.Add();
                                }
                                else if (name_u == "3")
                                {
                                    if (U_LVS_XML == "02")
                                    {
                                        oDocumento.DocType = SAPbobsCOM.BoDocumentTypes.dDocument_Service;
                                        //esto es para detalle tipo servicio 
                                        foreach (XmlNode rfc in tagDetalles)
                                        {
                                            XmlDocument xmlDet = new XmlDocument();
                                            xmlDet.LoadXml(rfc.OuterXml);

                                            XmlNode descripcion = xmlDet.SelectSingleNode("//descripcion");
                                            XmlNode baseImponible = xmlDet.SelectSingleNode("//baseImponible");
                                            XmlNode codigoTarifa = xmlDet.SelectSingleNode("//codigoPorcentaje");
                                            double valbaseImponible = Math.Round(double.Parse(baseImponible.InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                            string valcodigoTarifa = codigoTarifa.InnerText;
                                            oDocumento.Lines.ItemDescription = descripcion.InnerText;
                                            oDocumento.Lines.LineTotal = valbaseImponible;
                                            //oDocumento.Lines.UserFields.Fields.Item("U_Exx_ice_base").Value = valbaseImponible; 

                                            SAPbobsCOM.Recordset oRecordSet5 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                            oRecordSet5.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@SYP_IVA_FE_ATS\" where \"U_SYP_CODFE18\" = '" + valcodigoTarifa + "' ORDER BY \"Code\" LIMIT 1"); //revisar
                                            xmlObject = oRecordSet5.GetAsXML();
                                            xmlDoc = new XmlDocument();
                                            xmlDoc.LoadXml(xmlObject);
                                            nodes = xmlDoc.GetElementsByTagName("row");
                                            string code = "";

                                            foreach (XmlNode node in nodes)
                                            {
                                                code = node.SelectSingleNode("Code").InnerText;
                                                oDocumento.Lines.TaxCode = code;
                                            }
                                            oDocumento.Lines.Add();

                                        }
                                        x = oDocumento.Add();
                                    }
                                    else if (U_LVS_XML == "01")
                                    {
                                        //OBTIENE ARTIULOS DE BASE 
                                        SAPbobsCOM.Recordset oRecordSet4 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        oRecordSet4.DoQuery("select \"ItemCode\",\"Substitute\" from " + Database.DB_NAME + ".\"OSCN\" where \"CardCode\" = '" + cardCode + "'");
                                        xmlObject = oRecordSet4.GetAsXML();
                                        xmlDoc = new XmlDocument();
                                        xmlDoc.LoadXml(xmlObject);
                                        nodes = xmlDoc.GetElementsByTagName("row");

                                        foreach (XmlNode node in nodes)
                                        {
                                            Catalogo catalogo = new Catalogo();
                                            catalogo.ItemCode = node.SelectSingleNode("ItemCode").InnerText;
                                            catalogo.Substitute = node.SelectSingleNode("Substitute").InnerText;
                                            catalogos.Add(catalogo);
                                        }

                                        foreach (XmlNode rfc in tagDetalles)
                                        {
                                            XmlDocument xmlDet = new XmlDocument();
                                            xmlDet.LoadXml(rfc.OuterXml);
                                            XmlNode codigoPrincipal = xmlDet.SelectSingleNode("//codigoPrincipal");
                                            var Finditendcode = catalogos.Find(z => z.Substitute.Contains(codigoPrincipal.InnerText));
                                            if (Finditendcode == null)
                                            {
                                                validaItem = false;
                                                break;
                                            }
                                        }

                                        if (validaItem == true)
                                        {
                                            oDocumento.DocType = SAPbobsCOM.BoDocumentTypes.dDocument_Items;
                                            foreach (XmlNode rfc in tagDetalles)
                                            {
                                                XmlDocument xmlDet = new XmlDocument();
                                                xmlDet.LoadXml(rfc.OuterXml);

                                                XmlNode codigoPrincipal = xmlDet.SelectSingleNode("//codigoPrincipal");
                                                XmlNode baseImponible = xmlDet.SelectSingleNode("//baseImponible");
                                                XmlNode codigoTarifa = xmlDet.SelectSingleNode("//codigoPorcentaje");
                                                XmlNode cantidad = xmlDet.SelectSingleNode("//cantidad");

                                                //double valCantidad = Convert.ToDouble(cantidad.InnerText);
                                                double valbaseImponible = Math.Round(double.Parse(baseImponible.InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                                string valcodigoTarifa = codigoTarifa.InnerText;
                                                double valcantidad = Convert.ToDouble(cantidad.InnerText);

                                                var Finditendcode = catalogos.Find(z => z.Substitute.Contains(codigoPrincipal.InnerText));

                                                oDocumento.Lines.ItemCode = Finditendcode.ItemCode;
                                                oDocumento.Lines.LineTotal = valbaseImponible;
                                                oDocumento.Lines.Quantity = valcantidad;

                                                SAPbobsCOM.Recordset oRecordSet5 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                oRecordSet5.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@SYP_IVA_FE_ATS\" where \"U_SYP_CODFE18\" = '" + valcodigoTarifa + "' ORDER BY \"Code\" LIMIT 1");
                                                xmlObject = oRecordSet5.GetAsXML();
                                                xmlDoc = new XmlDocument();
                                                xmlDoc.LoadXml(xmlObject);
                                                nodes = xmlDoc.GetElementsByTagName("row");
                                                string code = "";

                                                foreach (XmlNode node in nodes)
                                                {
                                                    code = node.SelectSingleNode("Code").InnerText;
                                                    oDocumento.Lines.TaxCode = code;
                                                }
                                                oDocumento.Lines.Add();
                                            }
                                            x = oDocumento.Add();
                                        }
                                        else if (validaItem == false)
                                        {
                                            oDocumento.DocType = SAPbobsCOM.BoDocumentTypes.dDocument_Service;
                                            //esto es para detalle tipo servicio 
                                            foreach (XmlNode rfc in tagDetalles)
                                            {
                                                XmlDocument xmlDet = new XmlDocument();
                                                xmlDet.LoadXml(rfc.OuterXml);

                                                XmlNode descripcion = xmlDet.SelectSingleNode("//descripcion");
                                                XmlNode baseImponible = xmlDet.SelectSingleNode("//baseImponible");
                                                XmlNode codigoTarifa = xmlDet.SelectSingleNode("//codigoPorcentaje");
                                                double valbaseImponible = Math.Round(double.Parse(baseImponible.InnerText, System.Globalization.CultureInfo.InvariantCulture), 2);
                                                string valcodigoTarifa = codigoTarifa.InnerText;
                                                oDocumento.Lines.ItemDescription = descripcion.InnerText;
                                                oDocumento.Lines.LineTotal = valbaseImponible;
                                                SAPbobsCOM.Recordset oRecordSet5 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                oRecordSet5.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@SYP_IVA_FE_ATS\" where \"U_SYP_CODFE18\" = '" + valcodigoTarifa + "' ORDER BY \"Code\" LIMIT 1");
                                                xmlObject = oRecordSet5.GetAsXML();
                                                xmlDoc = new XmlDocument();
                                                xmlDoc.LoadXml(xmlObject);
                                                nodes = xmlDoc.GetElementsByTagName("row");
                                                string code = "";

                                                foreach (XmlNode node in nodes)
                                                {
                                                    code = node.SelectSingleNode("Code").InnerText;
                                                    oDocumento.Lines.TaxCode = code;
                                                }
                                                oDocumento.Lines.Add();
                                            }
                                            x = oDocumento.Add();
                                        }
                                    }
                                }

                                else if (name_u == "1")
                                {
                                    //Total del Documento 

                                    double totaldocumento = Math.Round(double.Parse(importetotal, System.Globalization.CultureInfo.InvariantCulture), 2);
                                    oDocumento.DocTotal = totaldocumento;
                                    x = oDocumento.Add();
                                }
                                else
                                {
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Factura", cardCode, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "NO HAY REGISTRO DE QUE TIPO DE CARGA SE REQUIERE EN TABLA PARAMETROS - Nivel_Facturacion", DateTime.Now));
                                }


                                if (x != 0)
                                {
                                    oCompany.GetLastError(out irrcode, out errmsg);
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Factura ", cardCode, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, errmsg, DateTime.Now));
                                }
                                else
                                {

                                    var y = generalService.Add(generalData);
                                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento);
                                    MoverArchivo(file, folderPath, "procesados");
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Factura ", cardCode, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Procesado Exitosamente ", DateTime.Now));
                                    Application.SBO_Application.StatusBar.SetText("Facturas cargadas......", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                                    //Application.SBO_Application.MessageBox("Las facturas fueron cargadas en Documentos Preliminares ");
                                }



                            }
                            catch (Exception e)
                            {
                                EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Factura ", cardCode, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, e, DateTime.Now));
                            }
                        }
                        else
                        {
                            if (cardCode == "")
                            {
                                MoverArchivo(file, folderPath, "NoRegistradoSAP");
                                EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "RUC Proveedor ", ruc, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Los datos del proveedor no estan registrados en SAP ", DateTime.Now));
                            }
                            else
                            {
                                MoverArchivo(file, folderPath, "procesadosSAP");
                                EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Proveedor ", cardCode, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Este documento ya fue procesado o registrado en SAP", DateTime.Now));
                            }
                        }

                        break;
                    #endregion

                    case "07":

                        string nombreRET = "Retencion";

                        List<Retenciones> ListaRetencionesCONFACT = new List<Retenciones>();
                        List<Retenciones> ListaRetencionesSINFACT = new List<Retenciones>();


                        XmlNodeList tagImpuesto = xmlDoc.SelectNodes("//impuesto");
                        XmlNodeList tagdocSustento = xmlDoc.SelectNodes("//docSustento");

                        if (versionValue == "1.0.0")
                        {
                            foreach (XmlNode nodeImp in tagImpuesto)
                            {
                                string codigo = nodeImp.SelectSingleNode("codigo").InnerText;
                                string codigoRetencion = nodeImp.SelectSingleNode("codigoRetencion").InnerText;
                                string baseImponible = nodeImp.SelectSingleNode("baseImponible").InnerText;
                                string porcentajeRetener = nodeImp.SelectSingleNode("porcentajeRetener").InnerText;
                                string valorRetenido = nodeImp.SelectSingleNode("valorRetenido").InnerText;
                                string codDocSustento = nodeImp.SelectSingleNode("codDocSustento")?.InnerText ?? "";
                                string numDocSustentoImp = nodeImp.SelectSingleNode("numDocSustento")?.InnerText ?? "";
                                string fechaEmisionDocSustento = nodeImp.SelectSingleNode("fechaEmisionDocSustento")?.InnerText ?? "";


                                string numAutDocSustento = "";
                                XmlNode numAutDocSustento1 = nodeImp.SelectSingleNode("numAutDocSustento");
                                if (numAutDocSustento1 != null)
                                {
                                    numAutDocSustento = numAutDocSustento1.InnerXml;
                                }
                                else
                                {
                                    numAutDocSustento = "";
                                }
                                // Convierte el valorRetenido a un número
                                if (double.TryParse(valorRetenido, out double numValorRetenido))
                                {
                                    // Si el valor es 0, asigna "0"
                                    if (numValorRetenido == 0)
                                    {
                                        valorRetenido = "0";
                                    }
                                }

                                if (valorRetenido != "0")
                                {
                                    string establecimientoSubstring = numDocSustentoImp?.Length >= 3 ? numDocSustentoImp.Substring(0, 3) : "000";
                                    string ptoEmisionSubstring = numDocSustentoImp?.Length >= 6 ? numDocSustentoImp.Substring(3, 3) : "000";
                                    string secSubstring = numDocSustentoImp?.Length >= 9 ? numDocSustentoImp.Substring(6) : "000000";

                                    Retenciones retenciones = new Retenciones
                                    {
                                        codigo = codigo,
                                        codigoRetencion = codigoRetencion,
                                        baseImponible = baseImponible,
                                        porcentajeRetener = porcentajeRetener,
                                        valorRetenido = valorRetenido,
                                        codDocSustento = codDocSustento,
                                        numDocSustentoImp = numDocSustentoImp,
                                        fechaEmisionDocSustento = fechaEmisionDocSustento,
                                        numAutDocSustento = numAutDocSustento,
                                        establecimiento = establecimientoSubstring,
                                        ptoEmision = ptoEmisionSubstring,
                                        sec = secSubstring,
                                    };

                                    Validaciones.ValidarFactura(
                                                        oCompany,                      // conexión SAP
                                                        retenciones,                   // la retención actual
                                                        ListaRetencionesCONFACT,       // lista donde se agregan con factura
                                                        ListaRetencionesSINFACT        // lista donde se agregan sin factura o cerradas
                                                    );
                                }
                            }
                        }
                        else if (versionValue == "2.0.0")
                        {
                            foreach (XmlNode nodeImp_1 in tagdocSustento)
                            {

                                string codDocSustento = nodeImp_1.SelectSingleNode("codDocSustento").InnerXml;
                                string numDocSustentoImp = nodeImp_1.SelectSingleNode("numDocSustento").InnerXml;
                                string fechaEmisionDocSustento = nodeImp_1.SelectSingleNode("fechaEmisionDocSustento").InnerXml;

                                string numAutDocSustento = "";
                                XmlNode numAutDocSustento1 = nodeImp_1.SelectSingleNode("numAutDocSustento");
                                if (numAutDocSustento1 != null)
                                {
                                    numAutDocSustento = numAutDocSustento1.InnerXml;
                                }
                                else
                                {
                                    numAutDocSustento = "";
                                }



                                string codigo = "";
                                string codigoRetencion = "";
                                string baseImponible = "";
                                string porcentajeRetener = "";
                                string valorRetenido = "";

                                XmlNodeList tagRet = nodeImp_1.SelectNodes(".//retencion");
                                foreach (XmlNode nodeImp_2 in tagRet)
                                {
                                    codigo = nodeImp_2.SelectSingleNode("codigo").InnerXml;
                                    codigoRetencion = nodeImp_2.SelectSingleNode("codigoRetencion").InnerXml;
                                    baseImponible = nodeImp_2.SelectSingleNode("baseImponible").InnerXml;
                                    porcentajeRetener = nodeImp_2.SelectSingleNode("porcentajeRetener").InnerXml;
                                    valorRetenido = nodeImp_2.SelectSingleNode("valorRetenido").InnerXml;

                                    // Convierte el valorRetenido a un número
                                    if (double.TryParse(valorRetenido, out double numValorRetenido))
                                    {
                                        // Si el valor es 0, asigna "0"
                                        if (numValorRetenido == 0)
                                        {
                                            valorRetenido = "0";
                                        }
                                    }
                                    if (valorRetenido != "0")
                                    {
                                        string establecimientoSubstring = numDocSustentoImp?.Length >= 3 ? numDocSustentoImp.Substring(0, 3) : "000";
                                        string ptoEmisionSubstring = numDocSustentoImp?.Length >= 6 ? numDocSustentoImp.Substring(3, 3) : "000";
                                        string secSubstring = numDocSustentoImp?.Length >= 9 ? numDocSustentoImp.Substring(6) : "000000";

                                        Retenciones retenciones = new Retenciones
                                        {
                                            codigo = codigo,
                                            codigoRetencion = codigoRetencion,
                                            baseImponible = baseImponible,
                                            porcentajeRetener = porcentajeRetener,
                                            valorRetenido = valorRetenido,
                                            codDocSustento = codDocSustento,
                                            numDocSustentoImp = numDocSustentoImp,
                                            fechaEmisionDocSustento = fechaEmisionDocSustento,
                                            numAutDocSustento = numAutDocSustento,
                                            establecimiento = establecimientoSubstring,
                                            ptoEmision = ptoEmisionSubstring,
                                            sec = secSubstring,
                                        };


                                        Validaciones.ValidarFactura(
                                                        oCompany,                      // conexión SAP
                                                        retenciones,                   // la retención actual
                                                        ListaRetencionesCONFACT,       // lista donde se agregan con factura
                                                        ListaRetencionesSINFACT        // lista donde se agregan sin factura o cerradas
                                                    );
                                    }
                                }
                            }
                        }


                        Application.SBO_Application.StatusBar.SetText("Cargando Retenciones...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);




                        #region VALIDACIONES 

                        //retencion existe?

                        SAPbobsCOM.Recordset oRecordSet14 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet14.DoQuery("select \"U_SYP_CR_NAUTORIZ\",\"Canceled\",\"DocEntry\" from " + Database.DB_NAME + ".\"ORCT\" where \"U_SYP_CR_NAUTORIZ\" = '" + claveAcceso + "'");
                        xmlObject = oRecordSet14.GetAsXML();
                        xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        nodes = xmlDoc.GetElementsByTagName("row");
                        string claveAccesoRet = "0";
                        string estado = "N";
                        string docentryRet = "";
                        foreach (XmlNode node in nodes)
                        {
                            claveAccesoRet = node.SelectSingleNode("U_SYP_CR_NAUTORIZ").InnerText;
                            estado = node.SelectSingleNode("Canceled").InnerText;
                            docentryRet = node.SelectSingleNode("DocEntry").InnerText;
                            if (claveAccesoRet == "" && estado == "" && docentryRet == "0")
                            {
                                claveAccesoRet = "0";
                                estado = "N";
                                docentryRet = "0";
                            }
                        }


                        SAPbobsCOM.Recordset oRecordSet11 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet11.DoQuery("select \"Code\" from " + Database.DB_NAME + ".\"@LVS_INV_DOC\" where \"U_NroAutorizacion\" = '" + claveAcceso + "'");
                        int var1 = oRecordSet11.RecordCount;

                        SAPbobsCOM.Recordset oRecordSet12 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet12.DoQuery("SELECT MAX(CAST(\"Code\" AS INTEGER)) AS \"UltimoCode\" FROM " + Database.DB_NAME + ".\"@LVS_INV_DOC\"");

                        int contRET = 0;

                        if (!oRecordSet12.EoF)
                        {
                            // Verifica que el campo no esté vacío o nulo
                            if (!string.IsNullOrEmpty(oRecordSet12.Fields.Item("UltimoCode").Value.ToString()))
                            {
                                contRET = Convert.ToInt32(oRecordSet12.Fields.Item("UltimoCode").Value);
                            }
                        }

                        SAPbobsCOM.Recordset oRecordSet13 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        oRecordSet13.DoQuery("select \"CardCode\" from " + Database.DB_NAME + ".\"OCRD\" where \"LicTradNum\" = '" + ruc + "' and \"CardType\"='C'");
                        string cardCodeSocioNeg = "";

                        xmlObject = oRecordSet13.GetAsXML();

                        xmlDoc = new XmlDocument();
                        xmlDoc.LoadXml(xmlObject);
                        nodes = xmlDoc.GetElementsByTagName("row");

                        foreach (XmlNode node in nodes)
                        {
                            cardCodeSocioNeg = node.SelectSingleNode("CardCode").InnerText;


                        }
                        #endregion

                        List<Parametro> param = CargarParametros(oCompany);

                        var paramPagoFinal = param.FirstOrDefault(x => x.Code == "RET_PAGO_FINAL");
                        var paramSeriePago = param.FirstOrDefault(x => x.Code == "SERIE_PAGO");

                        bool esPagoFinal = paramPagoFinal != null &&
                                          paramPagoFinal.Name.Equals("Y", StringComparison.OrdinalIgnoreCase);

                        int? seriePago = null;

                        // Intentar obtener la serie si existe
                        if (paramSeriePago != null && int.TryParse(paramSeriePago.Name, out int serie) && serie > 0)
                        {
                            seriePago = serie;
                        }



                        SAPbobsCOM.Payments oDocumento2 = null;

                        if ((docentryRet != "0" && estado != "Y") == false)
                        {

                            if (oRecordSet11.RecordCount == 0 && cardCodeSocioNeg != "" && ListaRetencionesCONFACT.Count > 0)
                            {

                                try
                                {
                                    contRET++;
                                    nombreRET = nombreRET + contRET.ToString();



                                    if (esPagoFinal)
                                    {
                                        oDocumento2 = (SAPbobsCOM.Payments)oCompany.GetBusinessObject(
                                            SAPbobsCOM.BoObjectTypes.oIncomingPayments);
                                    }
                                    else
                                    {
                                        oDocumento2 = (SAPbobsCOM.Payments)oCompany.GetBusinessObject(
                                            SAPbobsCOM.BoObjectTypes.oPaymentsDrafts);

                                        oDocumento2.DocObjectCode = BoPaymentsObjectType.bopot_IncomingPayments;
                                    }

                                    if (seriePago.HasValue)
                                    {
                                        oDocumento2.Series = seriePago.Value;
                                    }


                                    oDocumento2.DocDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);

                                    string referencia = "";

                                    // Validar que al menos uno tenga valor
                                    if (!string.IsNullOrEmpty(estab) &&
                                        !string.IsNullOrEmpty(ptoEmi) &&
                                        !string.IsNullOrEmpty(secuencial))
                                    {
                                        // Formatear secuencial a 9 dígitos
                                        string secuencialFormateado = secuencial.PadLeft(9, '0');

                                        referencia = $"{estab}-{ptoEmi}-{secuencialFormateado}";
                                    }
                                    else
                                    {
                                        // fallback por si viene incompleto (opcional)
                                        referencia = $"{estab}-{ptoEmi}-{secuencial}";
                                    }

                                    // 🔥 Asignar al campo nativo SAP
                                    //oDocumento.Reference2 = referencia;


                                    oDocumento2.CounterReference = referencia;

                                    var oCompanyService = oCompany.GetCompanyService();
                                    var generalService = oCompanyService.GetGeneralService("LVS_INV_DOC"); //Poner nombre del UDO
                                    var generalData = (SAPbobsCOM.GeneralData)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                    var generalParams = (SAPbobsCOM.GeneralDataParams)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                    generalData.SetProperty("Code", contRET.ToString());
                                    generalData.SetProperty("Name", nombreRET);
                                    oDocumento2.UserFields.Fields.Item("U_SYP_TIPO_EMIS").Value = "E";//SOLO DOCUMENTOS ELECTRONICOS
                                    if (razonSocial.Length > 50)
                                    {
                                        string razonSocial50 = razonSocial.Substring(0, 50);
                                        oDocumento2.UserFields.Fields.Item("U_SYP_NOMBRESN").Value = razonSocial50;
                                    }
                                    else
                                    {
                                        oDocumento2.UserFields.Fields.Item("U_SYP_NOMBRESN").Value = razonSocial;
                                    }
                                    if (claveAcceso != "")
                                    {
                                        oDocumento2.UserFields.Fields.Item("U_SYP_CR_NAUTORIZ").Value = claveAcceso;
                                        generalData.SetProperty("U_NroAutorizacion", claveAcceso);

                                        if (codDoc != "")
                                        {
                                            generalData.SetProperty("U_TipoDoc", codDoc);
                                        }

                                        if (estab != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_SUCRET").Value = estab; //SYPSOFT
                                            generalData.SetProperty("U_Establecimiento", estab);
                                        }
                                        if (ptoEmi != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_PTSC").Value = ptoEmi; //EXXIS
                                            generalData.SetProperty("U_PuntoEmi", ptoEmi);
                                        }
                                        if (secuencial != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_PTCC").Value = secuencial;//EXXIS
                                            generalData.SetProperty("U_Secuencial", secuencial);
                                        }
                                        if (fechaEmision != "")
                                        {
                                            oDocumento2.TaxDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            //oDocumento2.UserFields.Fields.Item("U_SYP_FECHAUTOR").Value = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            oDocumento2.UserFields.Fields.Item("U_SYP_FECHARET").Value = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            generalData.SetProperty("U_FechaEmi", DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                        }

                                        if (fechaAutorizacion != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_FECHAUTOR").Value = DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            generalData.SetProperty("U_FechaAutorizacion", DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                        }

                                        if (ruc != "")
                                        {
                                            oDocumento2.CardCode = cardCodeSocioNeg;
                                            oDocumento2.UserFields.Fields.Item("U_SYP_IDSN").Value = cardCodeSocioNeg;
                                            oDocumento2.UserFields.Fields.Item("U_SYP_CIRUC").Value = ruc;
                                            generalData.SetProperty("U_RUC", ruc);
                                        }
                                        //LOGICA DE DETALLES factura
                                        if (ListaRetencionesCONFACT.Count != 0)
                                        {
                                            var facturas = ListaRetencionesCONFACT
                                            .GroupBy(r => r.DocEntry)
                                            .Select(g => new
                                            {
                                                DocEntry = g.Key,
                                                TotalRetenido = g.Sum(r => double.Parse(r.valorRetenido, CultureInfo.InvariantCulture))
                                            })
                                            .ToList();

                                            // 🔹 Agregar cada factura una sola vez al pago
                                            foreach (var factura in facturas)
                                            {
                                                oDocumento2.Invoices.DocEntry = int.Parse(factura.DocEntry);
                                                oDocumento2.Invoices.InvoiceType = BoRcptInvTypes.it_Invoice;
                                                oDocumento2.Invoices.SumApplied = factura.TotalRetenido;
                                                oDocumento2.Invoices.Add();
                                            }



                                            foreach (var registro in ListaRetencionesCONFACT)
                                            {


                                                string valcodigoRetencion1 = registro.codigo.ToString();
                                                switch (valcodigoRetencion1)
                                                {
                                                    case "1":
                                                        valcodigoRetencion1 = "Fuente";
                                                        break;
                                                    case "2":
                                                        valcodigoRetencion1 = "IVA";
                                                        break;
                                                }



                                                string valporcentajeRetener = registro.porcentajeRetener.ToString(CultureInfo.InvariantCulture);

                                                // Usar InvariantCulture para asegurar que el parseo sea independiente de la configuración regional
                                                if (double.TryParse(valporcentajeRetener, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
                                                {
                                                    // Asegurar que el número tenga solo hasta dos decimales
                                                    valporcentajeRetener = num.ToString("0.00", CultureInfo.InvariantCulture);
                                                }

                                                SAPbobsCOM.Recordset oRecordSet20 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                string sqlstring = "select \"CreditCard\" from " + Database.DB_NAME + ".\"OCRC\" where \"Phone\" = '" + valcodigoRetencion1 + "' and \"CompanyId\"= '" + valporcentajeRetener + "'";
                                                oRecordSet20.DoQuery(sqlstring);
                                                if (!oRecordSet20.EoF)
                                                {
                                                    // Obtener el valor del campo "CreditCard" del primer registro (asumiendo que solo esperas un resultado)
                                                    string valorCreditCard = oRecordSet20.Fields.Item("CreditCard").Value.ToString();
                                                    oDocumento2.CreditCards.CreditCard = Int32.Parse(valorCreditCard);
                                                }
                                                //string sec = registro.sec.ToString();
                                                oDocumento2.CreditCards.VoucherNum = referencia;
                                                oDocumento2.CreditCards.CardValidUntil = DateTime.Now;
                                                oDocumento2.CreditCards.CreditCardNumber = secuencial;
                                                string valorRetenido = registro.valorRetenido.ToString();
                                                oDocumento2.CreditCards.CreditSum = double.Parse(valorRetenido, CultureInfo.InvariantCulture);



                                                // --- Base Imponible (Campo de usuario opcional) ---
                                                string baseImponible = registro.baseImponible?.ToString() ?? "0";

                                                if (double.TryParse(baseImponible, NumberStyles.Any, CultureInfo.InvariantCulture, out double montoBase))
                                                {
                                                    try
                                                    {
                                                        // Validar si el campo U_MONTO_BASE existe antes de asignar
                                                        bool existeCampo = false;
                                                        SAPbobsCOM.UserFields userFields = oDocumento2.CreditCards.UserFields;

                                                        for (int i = 0; i < userFields.Fields.Count; i++)
                                                        {
                                                            if (userFields.Fields.Item(i).Name == "U_MONTO_BASE")
                                                            {
                                                                existeCampo = true;
                                                                break;
                                                            }
                                                        }

                                                        if (existeCampo)
                                                        {
                                                            userFields.Fields.Item("U_MONTO_BASE").Value = montoBase;
                                                        }
                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        // Si el campo no existe o falla, solo registrar sin detener el flujo
                                                        Console.WriteLine($"Advertencia: No se pudo asignar U_MONTO_BASE. {ex.Message}");
                                                    }
                                                }


                                                oDocumento2.CreditCards.Add();
                                            }
                                            
                                        }
                                        var x = oDocumento2.Add();
                                        int irrcode;
                                        string errmsg;
                                        if (x != 0)
                                        {
                                            oCompany.GetLastError(out irrcode, out errmsg);
                                            EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, errmsg, DateTime.Now));
                                            break;
                                        }
                                        else
                                        {
                                            var y = generalService.Add(generalData);
                                            System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento2);
                                            MoverArchivo(file, folderPath, "procesados");
                                            EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Procesado Exitosamente ", DateTime.Now));
                                        }
                                    }
                                }
                                catch (Exception e)
                                {
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, e, DateTime.Now));
                                }
                            }
                            else if (oRecordSet11.RecordCount == 0 && cardCodeSocioNeg != "" && (claveAccesoRet == "" || claveAccesoRet == "0") && ListaRetencionesSINFACT.Count > 0)
                            {
                                try
                                {
                                    contRET++;
                                    nombreRET = nombreRET + contRET.ToString();
                                    

                                    if (esPagoFinal)
                                    {
                                        oDocumento2 = (SAPbobsCOM.Payments)oCompany.GetBusinessObject(
                                            SAPbobsCOM.BoObjectTypes.oIncomingPayments);
                                    }
                                    else
                                    {
                                        oDocumento2 = (SAPbobsCOM.Payments)oCompany.GetBusinessObject(
                                            SAPbobsCOM.BoObjectTypes.oPaymentsDrafts);

                                        oDocumento2.DocObjectCode = BoPaymentsObjectType.bopot_IncomingPayments;
                                    }

                                    if (seriePago.HasValue)
                                    {
                                        oDocumento2.Series = seriePago.Value;
                                    }




                                    oDocumento2.DocDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);


                                    string referencia = "";

                                    // Validar que al menos uno tenga valor
                                    if (!string.IsNullOrEmpty(estab) &&
                                        !string.IsNullOrEmpty(ptoEmi) &&
                                        !string.IsNullOrEmpty(secuencial))
                                    {
                                        // Formatear secuencial a 9 dígitos
                                        string secuencialFormateado = secuencial.PadLeft(9, '0');

                                        referencia = $"{estab}-{ptoEmi}-{secuencialFormateado}";
                                    }
                                    else
                                    {
                                        // fallback por si viene incompleto (opcional)
                                        referencia = $"{estab}-{ptoEmi}-{secuencial}";
                                    }

                                    // 🔥 Asignar al campo nativo SAP
                                    //oDocumento.Reference2 = referencia;


                                    oDocumento2.CounterReference = referencia;


                                    var oCompanyService = oCompany.GetCompanyService();
                                    var generalService = oCompanyService.GetGeneralService("LVS_INV_DOC"); //Poner nombre del UDO
                                                                                                           //oDocumento2.Series = 21;
                                    var generalData = (SAPbobsCOM.GeneralData)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                    var generalParams = (SAPbobsCOM.GeneralDataParams)generalService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                    generalData.SetProperty("Code", contRET.ToString());
                                    generalData.SetProperty("Name", nombreRET);
                                    oDocumento2.UserFields.Fields.Item("U_SYP_TIPO_EMIS").Value = "E";//SOLO DOCUMENTOS ELECTRONICOS
                                    if (razonSocial.Length > 50)
                                    {
                                        string razonSocial50 = razonSocial.Substring(0, 50);
                                        oDocumento2.UserFields.Fields.Item("U_SYP_NOMBRESN").Value = razonSocial50;
                                    }
                                    else
                                    {
                                        oDocumento2.UserFields.Fields.Item("U_SYP_NOMBRESN").Value = razonSocial;
                                    }
                                    if (claveAcceso != "")
                                    {
                                        oDocumento2.UserFields.Fields.Item("U_SYP_CR_NAUTORIZ").Value = claveAcceso;
                                        generalData.SetProperty("U_NroAutorizacion", claveAcceso);

                                        if (codDoc != "")
                                        {
                                            generalData.SetProperty("U_TipoDoc", codDoc);
                                        }

                                        if (estab != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_SUCRET").Value = estab; //SYPSOFT
                                            generalData.SetProperty("U_Establecimiento", estab);
                                        }
                                        if (ptoEmi != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_PTSC").Value = ptoEmi; //EXXIS
                                            generalData.SetProperty("U_PuntoEmi", ptoEmi);
                                        }
                                        if (secuencial != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_PTCC").Value = secuencial;//EXXIS
                                            generalData.SetProperty("U_Secuencial", secuencial);
                                        }
                                        if (fechaEmision != "")
                                        {
                                            oDocumento2.TaxDate = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            oDocumento2.UserFields.Fields.Item("U_SYP_FECHARET").Value = DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture);//EXXIS
                                            generalData.SetProperty("U_FechaEmi", DateTime.ParseExact(fechaEmision, "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                        }
                                        if (fechaAutorizacion != "")
                                        {
                                            oDocumento2.UserFields.Fields.Item("U_SYP_FECHAUTOR").Value = DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture);
                                            generalData.SetProperty("U_FechaAutorizacion", DateTime.ParseExact(fechaAutorizacion, "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture));
                                        }

                                        if (ruc != "")
                                        {
                                            oDocumento2.CardCode = cardCodeSocioNeg;
                                            oDocumento2.UserFields.Fields.Item("U_SYP_IDSN").Value = cardCodeSocioNeg;
                                            oDocumento2.UserFields.Fields.Item("U_SYP_CIRUC").Value = ruc;
                                            generalData.SetProperty("U_RUC", ruc);
                                        }
                                        //LOGICA DE DETALLES factura

                                        if (ListaRetencionesSINFACT.Count != 0)
                                        {
                                            //double valretenido = 0;

                                            foreach (var registro in ListaRetencionesSINFACT)
                                            {

                                                string valcodigoRetencion1 = registro.codigo.ToString();
                                                switch (valcodigoRetencion1)
                                                {
                                                    case "1":
                                                        valcodigoRetencion1 = "Fuente";
                                                        break;
                                                    case "2":
                                                        valcodigoRetencion1 = "IVA";
                                                        break;
                                                }
                                                string valporcentajeRetener = registro.porcentajeRetener.ToString(CultureInfo.InvariantCulture);

                                                // Usar InvariantCulture para asegurar que el parseo sea independiente de la configuración regional
                                                if (double.TryParse(valporcentajeRetener, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
                                                {
                                                    // Asegurar que el número tenga solo hasta dos decimales
                                                    valporcentajeRetener = num.ToString("0.00", CultureInfo.InvariantCulture);
                                                }

                                                SAPbobsCOM.Recordset oRecordSet20 = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                oRecordSet20.DoQuery("select \"CreditCard\" from " + Database.DB_NAME + ".\"OCRC\" where \"Phone\" = '" + valcodigoRetencion1 + "' and \"CompanyId\"= '" + valporcentajeRetener + "'");
                                                if (!oRecordSet20.EoF)
                                                {
                                                    // Obtener el valor del campo "CreditCard" del primer registro (asumiendo que solo esperas un resultado)
                                                    string valorCreditCard = oRecordSet20.Fields.Item("CreditCard").Value.ToString();

                                                    oDocumento2.CreditCards.CreditCard = Int32.Parse(valorCreditCard);
                                                }
                                                //string sec = registro.sec.ToString();
                                                oDocumento2.CreditCards.VoucherNum = referencia;
                                                oDocumento2.CreditCards.CardValidUntil = DateTime.Now;
                                                oDocumento2.CreditCards.CreditCardNumber = secuencial;
                                                string valorRetenido = registro.valorRetenido.ToString();
                                                oDocumento2.CreditCards.CreditSum = double.Parse(valorRetenido, CultureInfo.InvariantCulture);

                                                // --- Base Imponible (Campo de usuario opcional) ---
                                                string baseImponible = registro.baseImponible?.ToString() ?? "0";

                                                if (double.TryParse(baseImponible, NumberStyles.Any, CultureInfo.InvariantCulture, out double montoBase))
                                                {
                                                    try
                                                    {
                                                        // Validar si el campo U_MONTO_BASE existe antes de asignar
                                                        bool existeCampo = false;
                                                        SAPbobsCOM.UserFields userFields = oDocumento2.CreditCards.UserFields;

                                                        for (int i = 0; i < userFields.Fields.Count; i++)
                                                        {
                                                            if (userFields.Fields.Item(i).Name == "U_MONTO_BASE")
                                                            {
                                                                existeCampo = true;
                                                                break;
                                                            }
                                                        }

                                                        if (existeCampo)
                                                        {
                                                            userFields.Fields.Item("U_MONTO_BASE").Value = montoBase;
                                                        }
                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        // Si el campo no existe o falla, solo registrar sin detener el flujo
                                                        Console.WriteLine($"Advertencia: No se pudo asignar U_MONTO_BASE. {ex.Message}");
                                                    }
                                                }

                                                oDocumento2.CreditCards.Add();
                                            }



                                        }
                                        var x = oDocumento2.Add();
                                        int irrcode;
                                        string errmsg;


                                        if (x != 0)
                                        {
                                            oCompany.GetLastError(out irrcode, out errmsg);
                                            EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, errmsg, DateTime.Now));
                                            break;
                                        }
                                        else
                                        {
                                            var y = generalService.Add(generalData);
                                        }

                                    }
                                }
                                catch (Exception ex)
                                {
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, ex, DateTime.Now));
                                }
                                System.Runtime.InteropServices.Marshal.ReleaseComObject(oDocumento2);
                                MoverArchivo(file, folderPath, "procesados");
                                EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Procesado Exitosamente ", DateTime.Now));
                                //Application.SBO_Application.MessageBox("Las facturas fueron cargadas en Documentos Preliminares ");
                            }
                            else
                            {      //revisar bien las salidas de logs 
                                   //if()que controle me mando los que no se procesaron a otra carpeta
                                if (cardCodeSocioNeg == "")
                                {
                                    MoverArchivo(file, folderPath, "NoRegistradoSAP");
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "RUC Proveedor ", ruc, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Los datos del proveedor no estan registrados en SAP o el RUC no es tipo Cliente ", DateTime.Now));
                                    //Application.SBO_Application.MessageBox("Los datos del proveedor no estan registrados en SAP");

                                }
                                else if (ListaRetencionesCONFACT.Count == 0 && ListaRetencionesSINFACT.Count == 0)
                                {
                                    MoverArchivo(file, folderPath, "Retencion0");
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Este documento tiene retencion al 0 porciento y no se procesa", DateTime.Now));
                                }
                                else
                                {
                                    //Application.SBO_Application.MessageBox("La Retencion con Nro. Autorización: " + claveAcceso + " ya esta creada. No es necesario cargarla.");
                                    MoverArchivo(file, folderPath, "procesadosSAP");
                                    EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Este documento ya fue procesado o registrado en SAP", DateTime.Now));
                                }
                            }
                        }
                        else
                        {
                            //Application.SBO_Application.MessageBox("La Retencion con Nro. Autorización: " + claveAcceso + " ya esta creada. No es necesario cargarla.");
                            MoverArchivo(file, folderPath, "procesadosSAP");
                            EscribirArchivoLog.WriteLog("Logs", String.Format("{0}  {1}   {2}   {3}   {4}   {5}   {6} -- {7}", "Retencion ", cardCodeSocioNeg, "Doc. Autorización ", claveAcceso, "Fecha Emisión ", fechaEmision, "Este documento ya fue procesado o registrado en SAP", DateTime.Now));
                        }
                        Application.SBO_Application.StatusBar.SetText("Retenciones cargadas......", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        break;

                }
            }

        }

        private bool executionInProgress = false;

        private void Button0_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            if (executionInProgress)
            {
                Application.SBO_Application.MessageBox("La ejecución ya está en progreso, espere un momento por favor.");
                return;
            }

            // Marcar que la ejecución está en progreso
            executionInProgress = true;

            // Mostrar mensaje antes de iniciar la ejecución
            Application.SBO_Application.MessageBox("Subiendo los documentos a SAP...");

            // Ejecutar la función asincrónica en segundo plano
            Task.Run(() =>
            {
                RunLongRunningFunction();

                // Mostrar mensaje al finalizar la ejecución en el hilo de la interfaz de usuario
                Application.SBO_Application.MessageBox("Los documentos fueron cargados en  Preliminares. ");

                // Marcar que la ejecución ha terminado
                executionInProgress = false;
            });




        }

        private static void MoverArchivo(string file, string folderPath, string destino)
        {


            string dir = folderPath.Substring(0, folderPath.Length - 4);
            string procesadosPath = dir + destino;
            var folderUri = new Uri(folderPath);
            var fileUri = new Uri(file);
            string relativePath = Uri.UnescapeDataString(folderUri.MakeRelativeUri(fileUri).ToString());
            string destinationPath = Path.Combine(procesadosPath, relativePath);
            try
            {
                string directory = Path.GetDirectoryName(destinationPath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }
                File.Move(file, destinationPath);
            }
            catch (Exception ex)
            {

            }
        }

        private SAPbouiCOM.StaticText StaticText0;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.Button Button1;

        private void Button1_ClickBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                Thread t = new Thread(() =>
                {
                    try
                    {
                        using (var auxForm = new Form())
                        {
                            auxForm.TopMost = true;
                            auxForm.FormBorderStyle = FormBorderStyle.None;
                            auxForm.Size = new System.Drawing.Size(1, 1);
                            auxForm.Show();
                            auxForm.BringToFront();

                            using (FolderBrowserDialog folderBrowserDialog1 = new FolderBrowserDialog())
                            {
                                if (folderBrowserDialog1.ShowDialog(auxForm) == DialogResult.OK)
                                {
                                    EditText1.Value = folderBrowserDialog1.SelectedPath;
                                }
                            }

                            auxForm.Close();
                        }
                    }
                    catch (Exception ex)
                    {
                        Application.SBO_Application.StatusBar.SetText($"Error: {ex.Message}",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    }
                });

                t.SetApartmentState(ApartmentState.STA);
                t.Start();
                t.Join();
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText($"Error: {ex.Message}",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }


    }
}
