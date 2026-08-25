using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Ats.SRI
{
    public abstract class SriUtilAbs
    {
        public string sSriPassword { get; set; } = "";
        public string sSriCiAdicional { get; set; } = "";
        public string sPathActual { get; set; } = "";
        public string sPathDownload { get; set; } = "";
        public string sPathChrome { get; set; } = "";
        public string sPathChromeDriver { get; set; } = "";
        public int itotalComprobantes { get; set; } = 0;
        public bool bdescargarXml { get; set; } = true;
        public bool bDescargarPdf { get; set; } = false;
        public bool bComprobanteXml { get; set; } = true;
        public bool bComprobanteAutXml { get; set; } = false;
        public bool bshowChrome { get; set; } = false;
        public bool bFormatoLargo { get; set; } = false;
        public string sMessage { get; set; } = "";
        public string sErrorMessage { get; set; }
        public string sFileTXT { get; set; } = "";
        protected string sIdentificacionReceptor = "";
        public SriUtilAbs()
        {

        }

        protected void setDirectoryActual()
        {
            if (string.IsNullOrEmpty(this.sPathActual))
            {
                //this.sPathActual = Directory.GetCurrentDirectory();
                this.sPathActual = Environment.CurrentDirectory;
            }
        }

        public void setDirectoryDownload(string sPath = "")
        {
            if (string.IsNullOrEmpty(sPath))
            {
                this.sPathDownload = this.sPathActual + @"\data\sri\download";
            }
            else
            {
                this.sPathDownload = sPath;
            }

            if (!Directory.Exists(this.sPathDownload))
            {
                Directory.CreateDirectory(this.sPathDownload);
            }
        }

        public abstract bool DescargarComprobantesRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision);
        public abstract bool DescargarComprobantesRecibidos(string sAno, string sMes, string sDia, string sTipoComprobante, string UserDataDir, string ProfileDirectory);
        public abstract bool DescargarComprobantesRecibidosTXT(string sAno, string sMes, string sDia, string sTipoComprobante);
        public abstract bool DescargarComprobantesRecibidos_Captchat(string sAno, string sMes, string sDia, string sTipoComprobante, string UserDataDir, string ProfileDirectory);
        public abstract bool DescargarComprobantesElectronicosRecibidos(string sAno, string sMes, string sDia, string sTipoComprobante);
        protected abstract string GetCookieString(ReadOnlyCollection<OpenQA.Selenium.Cookie> cookies);
        protected abstract void DownloadXmlRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sfileNameAut, string sTabla);
        protected abstract void DownloadPdfRecEmitidos(string sFechaEmision, string sOrigen, string sEstadoAutorizacion, string sTipoComprobante, string sEstablecimiento, string sPuntoEmision, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sTabla);
        protected abstract void DownloadXml(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName, string sfileNameAut);
        protected abstract void DownloadPdf(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue, string srowXml, string sfileName);
        protected abstract string getComprobanteXml(string sXml);
        protected abstract bool DownloadTXT(string sAno, string sMes, string sDia, string sTipoComprobante, string scookiesString, string sjavaxfacesViewStateValue);

        protected void FinalizarProceso(string sNombreproceso)
        {
            foreach (Process p in Process.GetProcesses())
            {
                if (p.ProcessName == sNombreproceso)
                {
                    p.Kill();
                    p.WaitForExit();
                }
            }
        }
    }
}
