using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Ats.Entities
{
    public class PagoExterior
    {
        public string pagoLocExt { get; set; }
        public string tipoRegi { get; set; }
        public string paisEfecPagoGen { get; set; }
        public string paisEfecPagoParFis { get; set; }
        public string denopago { get; set; }
        public string paisEfecPago { get; set; }
        public string aplicConvDobTrib { get; set; }
        public string pagExtSujRetNorLeg { get; set; }
        public string pagoRegFis { get; set; }

        public PagoExterior()
        {
            pagoLocExt = "01";
            /*tipoRegi = "NA";
            paisEfecPagoGen = "NA";
            paisEfecPagoParFis = "NA";
            denopago = "NA";*/
            paisEfecPago = "NA";
            aplicConvDobTrib = "NA";
            pagExtSujRetNorLeg = "NA";
            //pagoRegFis = "NA";
        }
        public PagoExterior(string paisPago, string XtipoRegi, string XpaisEfecPagoGen, string XpaisEfecPagoParFis, string Xdenopago, string dobleTrib, string extSuj, string XpagoRegFis)
        {
            pagoLocExt = "02";
            tipoRegi = XtipoRegi;
            if (tipoRegi == "01")
            {
                paisEfecPagoGen = XpaisEfecPagoGen;
                //paisEfecPagoParFis = "NA";
            }
            else
            {
                if (tipoRegi == "02")
                {
                    //paisEfecPagoGen = "NA";
                    paisEfecPagoParFis = XpaisEfecPagoParFis;
                }
                else
                {
                    //paisEfecPagoGen = "NA";
                    //paisEfecPagoParFis = "NA";
                }
            }
            //denopago = Xdenopago;
            paisEfecPago = paisPago;
            aplicConvDobTrib = dobleTrib;
            if (aplicConvDobTrib == "NO")
            {
                pagExtSujRetNorLeg = extSuj;
            }
            else
            {
                //pagExtSujRetNorLeg = "NA";
            }
            if (paisEfecPagoGen == "02") {
                pagoRegFis = XpagoRegFis;
            }
            else
            {
                //pagoRegFis = "NA";
            }
        }
    }
}
