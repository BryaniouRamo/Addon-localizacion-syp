using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Ats.Utils
{
    public static class TiposDocs
    {
        public static string ObtenerDirectorioPorTipo(string sTipoComprobante)
        {
            switch (sTipoComprobante)
            {
                case "1":
                    return "Facturas";

                case "3":
                    return "Nota de Credito";

                case "4":
                    return "Nota de Debito";

                case "6":
                    return "Retenciones";

                default:
                    return "Facturas";
            }
        }

    }
}
