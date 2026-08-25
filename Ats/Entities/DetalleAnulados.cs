using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Serialization;

namespace Ats.Entities
{
    public class DetalleAnulados
    {
        public string tipoComprobante { get; set; }
        public string establecimiento { get; set; }
        public string puntoEmision { get; set; }
        public string secuencialInicio { get; set; }
        public string secuencialFin { get; set; }
        public string autorizacion { get; set; }
        /*public string autorizacion {
            get
            {
                if (string.IsNullOrEmpty(_autorizacion))
                    return " ";
                else
                    return _autorizacion;
            }
            set
            {
                _autorizacion = value;
            }
        }*/
    }
}

