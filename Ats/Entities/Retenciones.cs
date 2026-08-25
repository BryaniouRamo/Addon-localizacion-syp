using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Ats.Entities
{
    public class Retenciones
    {
        public string codigo { get; set; }
        public string codigoRetencion { get; set; }
        public string baseImponible { get; set; }
        public string porcentajeRetener { get; set; }
        public string valorRetenido { get; set; }
        public string codDocSustento { get; set; }
        public string numDocSustentoImp { get; set; }
        public string fechaEmisionDocSustento { get; set; }
        public string establecimiento { get; set; }
        public string ptoEmision { get; set; }
        public string sec { get; set; }
        public string numAutDocSustento { get; set; }
        public string DocEntry { get; set; }
    }
}
