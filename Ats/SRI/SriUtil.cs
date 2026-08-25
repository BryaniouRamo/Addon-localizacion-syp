using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Text;
using System.Threading;
using SeleniumExtras.WaitHelpers;
using System.IO;
using System.Text.RegularExpressions;
using System.Net.Http;
using System.Xml;
using System.Configuration;
using System.Net;
using Cookie = System.Net.Cookie;
using System.Windows.Forms;

namespace Ats.SRI
{
    public class SriUtil : SriUtilAbs
    {
        public override bool DescargarComprobantesElectronicosRecibidos(string sAno, string sMes, string sDia, string sTipoComprobante)
        {
            throw new NotImplementedException();
        }

        public override bool DescargarComprobantesRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision)
        {
            throw new NotImplementedException();
        }

        public string sSriUsuario { get; set; }
        public override bool DescargarComprobantesRecibidos(string sAno, string sMes, string sDia, string sTipoComprobante, string UserDataDir, string ProfileDirectory)
        {


            
            if (string.IsNullOrEmpty(this.sSriUsuario))
            {
                this.sErrorMessage = "Ingrese su identificación.";
                return false;
            }

            if (string.IsNullOrEmpty(this.sSriPassword))
            {
                this.sErrorMessage = "Ingrese su clave.";
                return false;
            }

            if (string.IsNullOrEmpty(sAno))
            {
                this.sErrorMessage = "Ingrese el año de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sMes))
            {
                this.sErrorMessage = "Ingrese el mes de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sDia))
            {
                this.sErrorMessage = "Ingrese el día de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sTipoComprobante))
            {
                this.sErrorMessage = "Ingrese el tipo de comprobante.";
                return false;
            }

            this.sIdentificacionReceptor = sSriUsuario;
            this.itotalComprobantes = 0;
            IWebDriver driver = null;
            try
            {
                this.FinalizarProceso("chromedriver.exe");
                ChromeOptions chromeOptions = new ChromeOptions();

                string appPath = System.Windows.Forms.Application.StartupPath;

                string chromePortablePath = Path.Combine(appPath, "GoogleChromePortable");

                string chromeBinaryPath = Path.Combine(chromePortablePath, "App", "Chrome-bin", "chrome.exe");


                chromeOptions.BinaryLocation = chromeBinaryPath;

                chromeOptions.AddExcludedArgument("enable-automation");
                chromeOptions.AddAdditionalOption("useAutomationExtension", false);

                chromeOptions.AddArgument("--disable-gpu");
                chromeOptions.AddArgument("--no-sandbox");
                chromeOptions.AddArgument("--disable-dev-shm-usage");
                chromeOptions.AddArgument("--remote-debugging-port=9222");


                ChromeDriverService chromeDriverService;

                chromeDriverService = ChromeDriverService.CreateDefaultService(chromePortablePath);

                chromeDriverService.HideCommandPromptWindow = true;
                driver = new ChromeDriver(chromeDriverService, chromeOptions);

                Thread.Sleep(500); // deja que Windows le dé foco

                driver.Manage().Window.Maximize();

                driver.Manage().Timeouts().PageLoad = TimeSpan.FromSeconds(60);
                driver.Navigate().GoToUrl("https://srienlinea.sri.gob.ec/");
                Thread.Sleep(500);

                string sUrl = "https://srienlinea.sri.gob.ec/tuportal-internet/accederAplicacion.jspa?redireccion=57&idGrupo=55";
                driver.Navigate().GoToUrl(sUrl);
                Thread.Sleep(3000);

                IWebElement elementUsuario = driver.FindElement(By.Id("usuario"));
                elementUsuario.SendKeys(sSriUsuario);
                Thread.Sleep(3000);

                if (this.sSriCiAdicional != "0")
                {
                    IWebElement elementciAdicional = driver.FindElement(By.Id("ciAdicional"));
                    elementciAdicional.SendKeys(sSriCiAdicional);
                }

                IWebElement elementpassword = driver.FindElement(By.Id("password"));
                elementpassword.SendKeys(sSriPassword);
                Thread.Sleep(3000);

                IWebElement elementlogin = driver.FindElement(By.Name("login"));
                elementlogin.Click();
                Thread.Sleep(3000);


                IList<IWebElement> elements = driver.FindElements(By.XPath("//*[@id=\"kc-content-wrapper\"]/div[1]/div/span"));
                int numElementos = elements.Count;
                if (numElementos > 0)
                {
                    this.sErrorMessage = elements.ElementAt(0).Text;
                    driver.Quit();
                    return false;
                }

                string _mes, _dia;
                _mes = int.Parse(sMes).ToString();
                _dia = int.Parse(sDia).ToString();

                sMes = _mes;
                sDia = _dia;

                IWebElement elementSelectfrmPrincipalano = driver.FindElement(By.Name("frmPrincipal:ano"));
                SelectElement selectElementano = new SelectElement(elementSelectfrmPrincipalano);
                selectElementano.SelectByValue(sAno);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipalmes = driver.FindElement(By.Name("frmPrincipal:mes"));
                SelectElement selectElementmes = new SelectElement(elementSelectfrmPrincipalmes);
                selectElementmes.SelectByValue(sMes);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipaldia = driver.FindElement(By.Name("frmPrincipal:dia"));
                SelectElement selectElementdia = new SelectElement(elementSelectfrmPrincipaldia);
                selectElementdia.SelectByValue(sDia);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipalcmbTipoComprobante = driver.FindElement(By.Name("frmPrincipal:cmbTipoComprobante"));
                SelectElement selectElementfrmPrincipalcmbTipoComprobante = new SelectElement(elementSelectfrmPrincipalcmbTipoComprobante);
                selectElementfrmPrincipalcmbTipoComprobante.SelectByValue(sTipoComprobante);
                Thread.Sleep(2000);

                //--------Intentar esta rutina una vez mas si no funciona a la primera-------//
                var cargardatos = false;
                int intentos = 0;
                int intElementos = 0;
                string errorMsg = "";

                // Verificar si el botón del CAPTCHA está presente
                bool existeCaptcha = driver.FindElements(By.Id("btnRecaptcha")).Count > 0;

                while (!cargardatos)
                {
                    if (existeCaptcha)
                    {
                        // Si el CAPTCHA está presente, hacer hasta 2 intentos
                        IWebElement elementbtnRecaptcha = driver.FindElement(By.Id("btnRecaptcha"));
                        elementbtnRecaptcha.Click();
                        Thread.Sleep(2000);

                        // Esperar proceso emergente
                        var enproceso = true;
                        int i = 0;
                        while (enproceso)
                        {
                            IWebElement elementDivWait = driver.FindElement(By.Id("dlgpopStatusPrime"));
                            var visible = elementDivWait.Displayed;
                            enproceso = visible;
                            if (visible)
                            {
                                Thread.Sleep(15000);
                                i++;
                                if (i == 10) enproceso = false; // Limitar tiempo máximo de espera
                            }
                        }

                        IList<IWebElement> elementsspan = driver.FindElements(By.XPath("//*[@id=\"formMessages:messages\"]/div/ul/li/span"));
                        intElementos = elementsspan.Count;
                        if (intElementos > 0)
                        {
                            intentos++;
                            if (intentos == 2)
                            {
                                errorMsg = elementsspan.ElementAt(0).Text;
                                cargardatos = true;
                            }
                        }
                        else
                        {
                            cargardatos = true; // Salir del bucle si no hay mensajes de error
                        }
                    }
                    else
                    {
                        // Si el CAPTCHA no está presente, continuar directamente
                        cargardatos = true;
                    }
                }

                // Validar si hubo mensajes de error
                if (intElementos > 0)
                {
                    this.sErrorMessage = errorMsg;
                    driver.Quit();
                    return false;
                }

                MessageBox.Show(
                          "Por favor presione el botón CONSULTAR manualmente\n" +
                          "y espere a que se cargue la información."
                        );
                //IWebElement btnConsultar = driver.FindElement(By.Id("frmPrincipal:btnConsultar"));
                //btnConsultar.Click();



                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(180));
                IWebElement elementSpan3 = wait.Until(ExpectedConditions.ElementExists(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]")));

                //Leer los datos de la tabla
                IWebElement element = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]"));
                string stotalPagOf = element.Text.Trim();
                string[] atotalPagOf = stotalPagOf.Split(' ');
                string scurrentPag = "", stotalPag = "";
                int intcurrentPag = 0;
                if (atotalPagOf.Length > 0)
                {
                    scurrentPag = atotalPagOf[0].Replace("(", "");
                    intcurrentPag = int.Parse(scurrentPag);
                    stotalPag = atotalPagOf[2].Replace(")", "");
                }

                //Filas
                //IList<IWebElement> elementsrows = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr"));
                //int rows = elementsrows.Count;

                //Columnas
                IList<IWebElement> elementscol = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr[1]/td"));
                int col = elementscol.Count;

                IWebElement elementjavaxfacesViewState = driver.FindElement(By.Id("javax.faces.ViewState"));
                string sjavaxfacesViewStateValue = elementjavaxfacesViewState.GetAttribute("value");

                //var cookiees = driver.Manage().Cookies.AllCookies;
                ReadOnlyCollection<OpenQA.Selenium.Cookie> cookies = driver.Manage().Cookies.AllCookies;
                string strcookiesString = this.GetCookieString(cookies);

                bool flag = true;


                string snumero = "", sruc = "", srazonsocial = "", stipo_serie_comprobante = "", sclave_acceso = "",/* snumero_autorizacion = "",*/ sfecha_autorizacion = "", sfecha_emision = "", ValSinImpuestos = "", iva = "", ImporteTotal = "", stipo_emision = "";
                while (flag)
                {
                    IList<IWebElement> elementsrows = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr"));
                    int rows = elementsrows.Count;
                    for (int j = 1; j <= rows; j++)
                    {
                        var elementsSel = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr[" + j + "]"));
                        foreach (var elementSel in elementsSel)
                        {
                            string[] MyArray = elementSel.Text.Trim().Split(new Char[] { '\n' });

                            if (MyArray.Length > 0)
                            {
                                snumero = MyArray[0].Trim();
                                sruc = MyArray[1].Trim(); // arreglar
                                srazonsocial = MyArray[2].Trim().Replace("?", ""); // arreglarç
                                srazonsocial = srazonsocial.Length > 66 ? srazonsocial.Substring(0, 66) : srazonsocial;

                                stipo_serie_comprobante = MyArray[3].Trim();
                                sclave_acceso = MyArray[4].Trim().Replace("CA-NA:", "");
                                //snumero_autorizacion = MyArray[5].Trim().Replace("NA:", "");
                                sfecha_autorizacion = MyArray[5].Trim();
                                sfecha_emision = MyArray[6].Trim();
                                ValSinImpuestos = MyArray[7].Trim();
                                iva = MyArray[8].Trim();
                                ImporteTotal = MyArray[9].Trim();

                                //string strcookiesString = this.GetCookieString(cookies);

                                this.itotalComprobantes++;
                                var rowXml = (int.Parse(snumero) - 1);
                                //
                                var sTipoDeComprobante = sclave_acceso.Substring(8, 2);
                                var sdirectorio = "";
                                var strTipoDoc = "";
                                switch (sTipoDeComprobante)
                                {
                                    case "01":
                                        sdirectorio = "Facturas"; // FACTURA
                                        strTipoDoc = "FACTURA";
                                        break;

                                    case "04":
                                        sdirectorio = "Nota de Credito"; // NOTA DE CRÉDITO
                                        strTipoDoc = "NOTA DE CREDITO";
                                        break;

                                    case "05":
                                        sdirectorio = "Nota de Debito"; // NOTA DE DÉBITO
                                        strTipoDoc = "NOTA DE DEBITO";
                                        break;

                                    case "06":
                                        sdirectorio = "Guias"; // GUÍA DE REMISIÓN
                                        strTipoDoc = "GUIA";
                                        break;

                                    case "07":
                                        sdirectorio = "Retenciones"; // COMPROBANTE DE RETENCIÓN
                                        strTipoDoc = "RETENCION";
                                        break;

                                    default:
                                        sdirectorio = "Facturas"; // FACTURA
                                        strTipoDoc = "FACTURA";
                                        break;
                                }
                                var strDirectorioDescarga = this.sPathDownload + "\\" + this.sIdentificacionReceptor + "\\" + sdirectorio;
                                if (!Directory.Exists(strDirectorioDescarga))
                                {
                                    Directory.CreateDirectory(strDirectorioDescarga);
                                }

                                var sNombreArchivo = "";
                                if (this.bFormatoLargo) // Formato de Nombre de archivo largo
                                {
                                    var strano = sfecha_emision.Substring(6, 4);
                                    var strmes = sfecha_emision.Substring(3, 2);
                                    var strdia = sfecha_emision.Substring(0, 2);
                                    var strfecha_emision = strano + "-" + strmes + "-" + strdia;

                                    var stridentificacionComprador = sIdentificacionReceptor;
                                    var strserie_numero = sclave_acceso.Substring(24, 15);

                                    var srazonsocial1 = (srazonsocial.Length > 255) ? srazonsocial.Substring(0, 255) : srazonsocial;
                                    byte[] utf8BytesRSE = Encoding.UTF8.GetBytes(srazonsocial1.ToUpper());
                                    var strsrazonsocial_emisor = Encoding.UTF8.GetString(utf8BytesRSE);

                                    //var sNombreArchivo1 = strfecha_emision + "-" + stridentificacionComprador + "-" + strTipoDoc + "-" + strserie_numero + "-" + sruc + "-" + strsrazonsocial_emisor;
                                    var sNombreArchivo1 = strfecha_emision + "-" + strTipoDoc + "-" + strserie_numero + "-" + sruc + "-" + strsrazonsocial_emisor;
                                    Regex regex = new Regex("[;\\\\/:*?\"<>|&']");
                                    //sNombreArchivo = regex.Replace(sNombreArchivo1, string.Empty);
                                    var sNombreArchivo2 = regex.Replace(sNombreArchivo1, string.Empty);
                                    sNombreArchivo = (sNombreArchivo2.Length > 255) ? sNombreArchivo2.Substring(0, 255) : sNombreArchivo2;

                                }
                                else
                                {
                                    sNombreArchivo = sclave_acceso;
                                }

                                //
                                //Descargar Xml
                                if (this.bdescargarXml)
                                {
                                    //var sfileName = this.sPathDownload + "\\" + sclave_acceso + ".xml";
                                    //var sfileName = strDirectorioDescarga + "\\" + sclave_acceso + ".xml";
                                    //var sfileNameAut = strDirectorioDescarga + "\\" + sclave_acceso + "_Aut.xml";

                                    var sfileName = strDirectorioDescarga + "\\" + sNombreArchivo + ".xml";
                                    var sfileNameAut = strDirectorioDescarga + "\\" + sNombreArchivo + "_Aut.xml";

                                    this.DownloadXml(sAno, sMes, sDia, sTipoComprobante, strcookiesString, sjavaxfacesViewStateValue, rowXml.ToString(), sfileName, sfileNameAut);
                                }

                                if (bDescargarPdf)
                                {
                                    //Descargar RIDE
                                    //var sfileNamePdf = this.sPathDownload + "\\" + sclave_acceso + ".pdf";
                                    //var sfileNamePdf = strDirectorioDescarga + "\\" + sclave_acceso + ".pdf";
                                    var sfileNamePdf = strDirectorioDescarga + "\\" + sNombreArchivo + ".pdf";
                                    if (!File.Exists(sfileNamePdf))
                                    {
                                        this.DownloadPdf(sAno, sMes, sDia, sTipoComprobante, strcookiesString, sjavaxfacesViewStateValue, rowXml.ToString(), sfileNamePdf);
                                    }
                                }
                            }
                        }
                    }

                    string sattrClass = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[4]")).GetAttribute("class");
                    if (sattrClass.Contains("ui-state-disabled"))
                    {
                        flag = false;
                        break;
                    }
                    driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[4]")).Click();

                    //////
                    intcurrentPag++;
                    string strTexto = "(" + intcurrentPag.ToString() + " of " + stotalPag + ")";
                    //Esperar como máximo 10 segundos hasta que aparezca el elemento
                    WebDriverWait _webDriverWait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                    IWebElement elementSpan = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]"));
                    _webDriverWait.Until(ExpectedConditions.TextToBePresentInElement(elementSpan, strTexto));

                }

                driver.Manage().Cookies.DeleteAllCookies();
                driver.Quit();
                this.FinalizarProceso("chromedriver.exe");
            }
            catch (NoSuchElementException ex)
            {
                this.sErrorMessage = ex.Message.ToString();
                return false;
            }
            catch (Exception ex)
            {

                //throw;
                this.sErrorMessage = ex.Message.ToString();
                this.FinalizarProceso("chromedriver.exe");
                return false;
            }
            return true;
        }

        public override bool DescargarComprobantesRecibidos_Captchat(string sAno, string sMes, string sDia, string sTipoComprobante, string UserDataDir, string ProfileDirectory)
        {


            
            if (string.IsNullOrEmpty(this.sSriUsuario))
            {
                this.sErrorMessage = "Ingrese su identificación.";
                return false;
            }

            if (string.IsNullOrEmpty(this.sSriPassword))
            {
                this.sErrorMessage = "Ingrese su clave.";
                return false;
            }

            if (string.IsNullOrEmpty(sAno))
            {
                this.sErrorMessage = "Ingrese el año de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sMes))
            {
                this.sErrorMessage = "Ingrese el mes de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sDia))
            {
                this.sErrorMessage = "Ingrese el día de emisión";
                return false;
            }

            if (string.IsNullOrEmpty(sTipoComprobante))
            {
                this.sErrorMessage = "Ingrese el tipo de comprobante.";
                return false;
            }

            this.sIdentificacionReceptor = sSriUsuario;
            this.itotalComprobantes = 0;
            IWebDriver driver = null;
            try
            {
                this.FinalizarProceso("chromedriver.exe");
                ChromeOptions chromeOptions = new ChromeOptions();

                string appPath = System.Windows.Forms.Application.StartupPath;

                string chromePortablePath = Path.Combine(appPath, "GoogleChromePortable");

                string chromeBinaryPath = Path.Combine(chromePortablePath, "App", "Chrome-bin", "chrome.exe");

                //chromeOptions.BinaryLocation = @"C:\LS\GooglePortable\GoogleChromePortable\App\Chrome-bin\chrome.exe";

                chromeOptions.BinaryLocation = chromeBinaryPath;

                if (!this.bshowChrome)
                {
                    chromeOptions.AddArgument("--headless");
                }
                //chromeOptions.AddArgument("--headless");
                chromeOptions.AddArgument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/92.0.4515.107 Safari/537.36");
                //chromeOptions.AddArgument("start-maximized");
                chromeOptions.AddArgument("--disable-blink-features=AutomationControlled");

                // Usando ChromeDriverService
                ChromeDriverService chromeDriverService;
                //string ChromeDriver = ConfigurationManager.AppSettings["ChromeDriver"];

                chromeDriverService = ChromeDriverService.CreateDefaultService(chromePortablePath);
                //chromeDriverService = ChromeDriverService.CreateDefaultService(ChromeDriver);

                chromeDriverService.HideCommandPromptWindow = true;
                //IWebDriver driver = new ChromeDriver(chromeOptions);
                driver = new ChromeDriver(chromeDriverService, chromeOptions);

                string sUrlGoogle = "https://www.google.com/";
                driver.Navigate().GoToUrl(sUrlGoogle);
                Thread.Sleep(500);

                string sUrl = "https://srienlinea.sri.gob.ec/tuportal-internet/accederAplicacion.jspa?redireccion=57&idGrupo=55";
                driver.Navigate().GoToUrl(sUrl);
                Thread.Sleep(3000);

                IWebElement elementUsuario = driver.FindElement(By.Id("usuario"));
                elementUsuario.SendKeys(sSriUsuario);
                Thread.Sleep(3000);

                if (this.sSriCiAdicional != "0")
                {
                    IWebElement elementciAdicional = driver.FindElement(By.Id("ciAdicional"));
                    elementciAdicional.SendKeys(sSriCiAdicional);
                }

                IWebElement elementpassword = driver.FindElement(By.Id("password"));
                elementpassword.SendKeys(sSriPassword);
                Thread.Sleep(3000);

                IWebElement elementlogin = driver.FindElement(By.Name("login"));
                elementlogin.Click();
                Thread.Sleep(3000);

                
                IList<IWebElement> elements = driver.FindElements(By.XPath("//*[@id=\"kc-content-wrapper\"]/div[1]/div/span"));
                int numElementos = elements.Count;
                if (numElementos > 0)
                {
                    this.sErrorMessage = elements.ElementAt(0).Text;
                    driver.Quit();
                    return false;
                }

                string _mes, _dia;
                _mes = int.Parse(sMes).ToString();
                _dia = int.Parse(sDia).ToString();

                sMes = _mes;
                sDia = _dia;

                IWebElement elementSelectfrmPrincipalano = driver.FindElement(By.Name("frmPrincipal:ano"));
                SelectElement selectElementano = new SelectElement(elementSelectfrmPrincipalano);
                selectElementano.SelectByValue(sAno);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipalmes = driver.FindElement(By.Name("frmPrincipal:mes"));
                SelectElement selectElementmes = new SelectElement(elementSelectfrmPrincipalmes);
                selectElementmes.SelectByValue(sMes);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipaldia = driver.FindElement(By.Name("frmPrincipal:dia"));
                SelectElement selectElementdia = new SelectElement(elementSelectfrmPrincipaldia);
                selectElementdia.SelectByValue(sDia);
                Thread.Sleep(2000);

                IWebElement elementSelectfrmPrincipalcmbTipoComprobante = driver.FindElement(By.Name("frmPrincipal:cmbTipoComprobante"));
                SelectElement selectElementfrmPrincipalcmbTipoComprobante = new SelectElement(elementSelectfrmPrincipalcmbTipoComprobante);
                selectElementfrmPrincipalcmbTipoComprobante.SelectByValue(sTipoComprobante);
                Thread.Sleep(2000);
                //--------Intentar esta rutina una vez mas si no funciona a la primera-------//
                var cargardatos = false;
                int intentos = 0;
                int intElementos = 0;
                string errorMsg = "";
                while (!cargardatos)
                {
                    IWebElement elementbtnRecaptcha = driver.FindElement(By.Id("btnRecaptcha"));
                    elementbtnRecaptcha.Click();
                    Thread.Sleep(2000);

                    //Elemento emergente de espera de proceso
                    var enproceso = true;
                    int i = 0;
                    while (enproceso)
                    {
                        IWebElement elementDivWait = driver.FindElement(By.Id("dlgpopStatusPrime"));
                        var visible = elementDivWait.Displayed;
                        enproceso = visible;
                        if (visible)
                        {
                            Thread.Sleep(15000);
                            i++;
                            if (i == 10) enproceso = false;
                        }
                    }

                    IList<IWebElement> elementsspan = driver.FindElements(By.XPath("//*[@id=\"formMessages:messages\"]/div/ul/li/span"));
                    intElementos = elementsspan.Count;
                    if (intElementos > 0)
                    {
                        intentos++;
                        if (intentos == 2)
                        {
                            errorMsg = elementsspan.ElementAt(0).Text;
                            cargardatos = true;
                        }
                    }
                    else cargardatos = true;
                }
                if (intElementos > 0)
                {
                    this.sErrorMessage = errorMsg;
                    driver.Quit();
                    return false;
                }

              
                WebDriverWait wait = new WebDriverWait(driver, TimeSpan.FromSeconds(180));
                IWebElement elementSpan3 = wait.Until(ExpectedConditions.ElementExists(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]")));

                //Leer los datos de la tabla
                IWebElement element = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]"));
                string stotalPagOf = element.Text.Trim();
                string[] atotalPagOf = stotalPagOf.Split(' ');
                string scurrentPag = "", stotalPag = "";
                int intcurrentPag = 0;
                if (atotalPagOf.Length > 0)
                {
                    scurrentPag = atotalPagOf[0].Replace("(", "");
                    intcurrentPag = int.Parse(scurrentPag);
                    stotalPag = atotalPagOf[2].Replace(")", "");
                }

                //Filas
                //IList<IWebElement> elementsrows = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr"));
                //int rows = elementsrows.Count;

                //Columnas
                IList<IWebElement> elementscol = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr[1]/td"));
                int col = elementscol.Count;

                IWebElement elementjavaxfacesViewState = driver.FindElement(By.Id("javax.faces.ViewState"));
                string sjavaxfacesViewStateValue = elementjavaxfacesViewState.GetAttribute("value");

                //var cookiees = driver.Manage().Cookies.AllCookies;
                ReadOnlyCollection<OpenQA.Selenium.Cookie> cookies = driver.Manage().Cookies.AllCookies;
                string strcookiesString = this.GetCookieString(cookies);

                bool flag = true;
                

                string snumero = "", sruc = "", srazonsocial = "", stipo_serie_comprobante = "", sclave_acceso = "",/* snumero_autorizacion = "",*/ sfecha_autorizacion = "", sfecha_emision = "", ValSinImpuestos = "", iva = "", ImporteTotal = "", stipo_emision = "";
                while (flag)
                {
                    IList<IWebElement> elementsrows = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr"));
                    int rows = elementsrows.Count;
                    for (int j = 1; j <= rows; j++)
                    {
                        var elementsSel = driver.FindElements(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_data\"]/tr[" + j + "]"));
                        foreach (var elementSel in elementsSel)
                        {
                            string[] MyArray = elementSel.Text.Trim().Split(new Char[] { '\n' });

                            if (MyArray.Length > 0)
                            {
                                snumero = MyArray[0].Trim();
                                sruc = MyArray[1].Trim(); // arreglar
                                srazonsocial = MyArray[2].Trim().Replace("?", ""); // arreglarç
                                srazonsocial = srazonsocial.Length > 66 ? srazonsocial.Substring(0, 66) : srazonsocial;

                                stipo_serie_comprobante = MyArray[3].Trim();
                                sclave_acceso = MyArray[4].Trim().Replace("CA-NA:", "");
                                //snumero_autorizacion = MyArray[5].Trim().Replace("NA:", "");
                                sfecha_autorizacion = MyArray[5].Trim();
                                sfecha_emision = MyArray[6].Trim();
                                ValSinImpuestos = MyArray[7].Trim();
                                iva = MyArray[8].Trim();
                                ImporteTotal = MyArray[9].Trim();

                                //string strcookiesString = this.GetCookieString(cookies);

                                this.itotalComprobantes++;
                                var rowXml = (int.Parse(snumero) - 1);
                                //
                                var sTipoDeComprobante = sclave_acceso.Substring(8, 2);
                                var sdirectorio = "";
                                var strTipoDoc = "";
                                switch (sTipoDeComprobante)
                                {
                                    case "01":
                                        sdirectorio = "Facturas"; // FACTURA
                                        strTipoDoc = "FACTURA";
                                        break;

                                    case "04":
                                        sdirectorio = "Nota de Credito"; // NOTA DE CRÉDITO
                                        strTipoDoc = "NOTA DE CREDITO";
                                        break;

                                    case "05":
                                        sdirectorio = "Nota de Debito"; // NOTA DE DÉBITO
                                        strTipoDoc = "NOTA DE DEBITO";
                                        break;

                                    case "06":
                                        sdirectorio = "Guias"; // GUÍA DE REMISIÓN
                                        strTipoDoc = "GUIA";
                                        break;

                                    case "07":
                                        sdirectorio = "Retenciones"; // COMPROBANTE DE RETENCIÓN
                                        strTipoDoc = "RETENCION";
                                        break;

                                    default:
                                        sdirectorio = "Facturas"; // FACTURA
                                        strTipoDoc = "FACTURA";
                                        break;
                                }
                                var strDirectorioDescarga = this.sPathDownload + "\\" + this.sIdentificacionReceptor + "\\" + sdirectorio;
                                if (!Directory.Exists(strDirectorioDescarga))
                                {
                                    Directory.CreateDirectory(strDirectorioDescarga);
                                }

                                var sNombreArchivo = "";
                                if (this.bFormatoLargo) // Formato de Nombre de archivo largo
                                {
                                    var strano = sfecha_emision.Substring(6, 4);
                                    var strmes = sfecha_emision.Substring(3, 2);
                                    var strdia = sfecha_emision.Substring(0, 2);
                                    var strfecha_emision = strano + "-" + strmes + "-" + strdia;

                                    var stridentificacionComprador = sIdentificacionReceptor;
                                    var strserie_numero = sclave_acceso.Substring(24, 15);

                                    var srazonsocial1 = (srazonsocial.Length > 255) ? srazonsocial.Substring(0, 255) : srazonsocial;
                                    byte[] utf8BytesRSE = Encoding.UTF8.GetBytes(srazonsocial1.ToUpper());
                                    var strsrazonsocial_emisor = Encoding.UTF8.GetString(utf8BytesRSE);

                                    //var sNombreArchivo1 = strfecha_emision + "-" + stridentificacionComprador + "-" + strTipoDoc + "-" + strserie_numero + "-" + sruc + "-" + strsrazonsocial_emisor;
                                    var sNombreArchivo1 = strfecha_emision + "-" + strTipoDoc + "-" + strserie_numero + "-" + sruc + "-" + strsrazonsocial_emisor;
                                    Regex regex = new Regex("[;\\\\/:*?\"<>|&']");
                                    //sNombreArchivo = regex.Replace(sNombreArchivo1, string.Empty);
                                    var sNombreArchivo2 = regex.Replace(sNombreArchivo1, string.Empty);
                                    sNombreArchivo = (sNombreArchivo2.Length > 255) ? sNombreArchivo2.Substring(0, 255) : sNombreArchivo2;

                                }
                                else
                                {
                                    sNombreArchivo = sclave_acceso;
                                }

                                //
                                //Descargar Xml
                                if (this.bdescargarXml)
                                {
                                    //var sfileName = this.sPathDownload + "\\" + sclave_acceso + ".xml";
                                    //var sfileName = strDirectorioDescarga + "\\" + sclave_acceso + ".xml";
                                    //var sfileNameAut = strDirectorioDescarga + "\\" + sclave_acceso + "_Aut.xml";

                                    var sfileName = strDirectorioDescarga + "\\" + sNombreArchivo + ".xml";
                                    var sfileNameAut = strDirectorioDescarga + "\\" + sNombreArchivo + "_Aut.xml";

                                    this.DownloadXml(sAno, sMes, sDia, sTipoComprobante, strcookiesString, sjavaxfacesViewStateValue, rowXml.ToString(), sfileName, sfileNameAut);
                                }

                                if (bDescargarPdf)
                                {
                                    //Descargar RIDE
                                    //var sfileNamePdf = this.sPathDownload + "\\" + sclave_acceso + ".pdf";
                                    //var sfileNamePdf = strDirectorioDescarga + "\\" + sclave_acceso + ".pdf";
                                    var sfileNamePdf = strDirectorioDescarga + "\\" + sNombreArchivo + ".pdf";
                                    if (!File.Exists(sfileNamePdf))
                                    {
                                        this.DownloadPdf(sAno, sMes, sDia, sTipoComprobante, strcookiesString, sjavaxfacesViewStateValue, rowXml.ToString(), sfileNamePdf);
                                    }
                                }
                            }
                        }
                    }

                    string sattrClass = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[4]")).GetAttribute("class");
                    if (sattrClass.Contains("ui-state-disabled"))
                    {
                        flag = false;
                        break;
                    }
                    driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[4]")).Click();

                    //////
                    intcurrentPag++;
                    string strTexto = "(" + intcurrentPag.ToString() + " of " + stotalPag + ")";
                    //Esperar como máximo 10 segundos hasta que aparezca el elemento
                    WebDriverWait _webDriverWait = new WebDriverWait(driver, TimeSpan.FromSeconds(10));
                    IWebElement elementSpan = driver.FindElement(By.XPath("//*[@id=\"frmPrincipal:tablaCompRecibidos_paginator_bottom\"]/span[3]"));
                    _webDriverWait.Until(ExpectedConditions.TextToBePresentInElement(elementSpan, strTexto));
                    
                }

                driver.Manage().Cookies.DeleteAllCookies();
                driver.Quit();
                this.FinalizarProceso("chromedriver.exe");
            }
            catch (NoSuchElementException ex)
            {
                this.sErrorMessage = ex.Message.ToString();
                return false;
            }
            catch (Exception ex)
            {

                //throw;
                this.sErrorMessage = ex.Message.ToString();
                this.FinalizarProceso("chromedriver.exe");
                return false;
            }
            return true;
        }


        public override bool DescargarComprobantesRecibidosTXT(string sAno, string sMes, string sDia, string sTipoComprobante)
        {
            throw new NotImplementedException();
        }

        protected override void DownloadPdf(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName)
        {
            throw new NotImplementedException();
        }

        protected override void DownloadPdfRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sTabla)
        {
            throw new NotImplementedException();
        }

        protected override bool DownloadTXT(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue)
        {
            throw new NotImplementedException();
        }

        protected override void DownloadXml(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sfileNameAut)
        {
            try
            {
                string sUrl = "https://srienlinea.sri.gob.ec/comprobantes-electronicos-internet/pages/consultas/recibidos/comprobantesRecibidos.jsf";
                var values = new Dictionary<string, string>
                {
                    { "frmPrincipal", "frmPrincipal" },
                    { "frmPrincipal:opciones", "ruc" },
                    { "frmPrincipal:ano", sAno },
                    { "frmPrincipal:mes", sMes },
                    { "frmPrincipal:dia", sDia },
                    { "frmPrincipal:cmbTipoComprobante", sTipoComprobante },
                    { "g-recaptcha-response", "" },
                    { "javax.faces.ViewState", sjavaxfacesViewStateValue },
                    { "frmPrincipal:tablaCompRecibidos:" + srowXml + ":lnkXml", "frmPrincipal:tablaCompRecibidos:" + srowXml + ":lnkXml" }
                };
                var data = new FormUrlEncodedContent(values);

                HttpClient httpClient1 = new HttpClient(new HttpClientHandler { UseCookies = false });
                httpClient1.DefaultRequestHeaders.Add("Cookie", scookiesString);
                httpClient1.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/92.0.4515.107 Safari/537.36");
                //HttpResponseMessage response = httpClient1.PostAsync(sUrl, (HttpContent)stringContent).Result;
                HttpResponseMessage response = httpClient1.PostAsync(sUrl, data).Result;
                string result1 = response.Content.ReadAsStringAsync().Result;
                var statusCode = (int)response.StatusCode;
                if (statusCode == 200) //
                {
                    if (this.bComprobanteAutXml)
                    {
                        if (!File.Exists(sfileNameAut))
                        {
                            File.WriteAllText(sfileNameAut, result1);
                        }
                    }

                    if (this.bComprobanteXml)
                    {
                        if (!File.Exists(sfileName))
                        {
                            string strXml = this.getComprobanteXml(result1);
                            if (!strXml.Equals("Error") && strXml.Trim().Length > 0)
                            {
                                File.WriteAllText(sfileName, strXml);
                            }
                        }
                    }
                }
                else
                {
                    sErrorMessage = "Error: " + statusCode.ToString();
                }

            }
            catch (Exception ex)
            {

                throw;
            }
        }

        protected override void DownloadXmlRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sfileNameAut, string sTabla)
        {
            throw new NotImplementedException();
        }

        protected override string getComprobanteXml(string sXml)
        {
            String strnumeroAutorizacion = "", strfechaAutorizacion = "", strcomprobanteXml = "";
            try
            {
                XmlDocument Document = new XmlDocument();
                Document.LoadXml(sXml);

                strnumeroAutorizacion = Document.GetElementsByTagName("numeroAutorizacion").Item(0).InnerText;
                strfechaAutorizacion = Document.GetElementsByTagName("fechaAutorizacion").Item(0).InnerText;
                strcomprobanteXml = Document.GetElementsByTagName("comprobante").Item(0).InnerText;
            }
            catch (Exception ex)
            {

                //throw;
                strcomprobanteXml = "Error";
            }
            return strcomprobanteXml;
        }

        protected override string GetCookieString(ReadOnlyCollection<OpenQA.Selenium.Cookie> cookies)
        {
            StringBuilder sb = new StringBuilder();
            string cookiesString = "";
            try
            {
                foreach (var cookie in cookies)
                {
                    //cookiesString = cookiesString + cookie.Name + "=" + cookie.Value + ";";
                    cookiesString += cookie.Name + "=" + cookie.Value + ";";
                    //sb.Append(cookie.Name + "=" + cookie.Value + ";");
                }
            }
            catch (Exception ex)
            {

                throw;
            }
            return cookiesString;
            //return sb.ToString();
        }
    }
}
