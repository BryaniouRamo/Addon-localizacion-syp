using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Serialization;

namespace Ats.Entities
{
    [XmlRoot("detalleVentas")]
    public class DetalleVentas
    {
        public string tpIdCliente { get; set; }
        public string idCliente { get; set; }
        public string parteRelVtas { get; set; }
        public string tipoCliente { get; set; }
        public string denoCli { get; set; }
        public string tipoComprobante { get; set; }
        public string tipoEmision { get; set; }
        public string numeroComprobantes { get; set; }
        public string baseNoGraIva { get; set; }
        public string baseImponible { get; set; }
        public string baseImpGrav { get; set; }
        public string montoIva { get; set; }
        public string montoIce { get; set; }
        public string valorRetIva { get; set; }
        public string valorRetRenta { get; set; }
        [XmlIgnore]
        public string totalVenta { get; set; }
        [XmlIgnore]
        public string totalVentaFisica { get; set; }
        [XmlIgnore]
        public string establecimiento { get; set; }
        public FormasDePago formasDePago { get; set; }
    }
}
