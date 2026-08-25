using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Serialization;

namespace Ats.Entities
{
    [XmlRoot("detalleExportaciones")]
    public class DetalleExportaciones
    {
        public string tpIdClienteEx { get; set; }
        public string idClienteEx { get; set; }
        public string parteRelExp { get; set; }
        public string tipoCli { get; set; }
        public string denoExpCli { get; set; }
        public string tipoRegi { get; set; }
        public string paisEfecPagoGen { get; set; }
        public string paisEfecExp { get; set; }
        public string exportacionDe { get; set; }
        public string tipIngExt { get; set; }
        public string ingExtGravOtroPais { get; set; }
        public string tipoComprobante { get; set; }
        public string distAduanero { get; set; }
        public string anio { get; set; }
        public string regimen { get; set; }
        public string correlativo { get; set; }
        public string docTransp { get; set; }
        public string fechaEmbarque { get; set; }
        public string valorFOB { get; set; }
        public string valorFOBComprobante { get; set; }
        public string establecimiento { get; set; }
        public string puntoEmision { get; set; }
        public string secuencial { get; set; }
        public string autorizacion { get; set; }
        public string fechaEmision { get; set; }

    }
}
