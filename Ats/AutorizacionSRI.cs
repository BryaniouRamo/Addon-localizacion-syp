using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;

namespace Ats
{
   public class AutorizacionSRI
    {
        public struct wsEnvioMensaje
        {
            public string identificador;
            public string mensaje;
            public string informacionAdicional;
            public string tipo;

            public wsEnvioMensaje(XmlNode data)
            {
                XmlNodeList nodes = data.ChildNodes;
                if (data.ChildNodes.Count == 4)
                {
                    identificador = nodes[0].FirstChild.Value;
                    mensaje = nodes[1].FirstChild.Value;
                    informacionAdicional = nodes[2].FirstChild.Value;
                    tipo = nodes[3].FirstChild.Value;
                }
                else
                {
                    identificador = nodes[0].FirstChild.Value;
                    mensaje = nodes[1].FirstChild.Value;
                    informacionAdicional = mensaje;
                    tipo = nodes[2].FirstChild.Value;
                }


            }
        }
        public struct wsComprobanteAutorizacion
        {
            public string estado;
            public string autorizacion;
            public string fechaAutorizacion;
            public string ambiente;
            public string comprobante;
            public wsEnvioMensaje[] mensajes;

            public wsComprobanteAutorizacion(XmlNode data)
            {
                XmlNodeList nodes = data.ChildNodes;
                if (data.ChildNodes.Count == 6)
                {
                    estado = nodes[0].FirstChild.Value;
                    autorizacion = nodes[1].FirstChild.Value;
                    fechaAutorizacion = nodes[2].FirstChild.Value;
                    ambiente = nodes[3].FirstChild.Value;
                    comprobante = nodes[4].InnerText;
                    mensajes = null;
                }
                else
                {
                    estado = nodes[0].FirstChild.Value;
                    autorizacion = "";
                    fechaAutorizacion = nodes[1].FirstChild.Value;
                    ambiente = nodes[2].FirstChild.Value;
                    comprobante = nodes[3].InnerText;
                    XmlNodeList msj = nodes[4].ChildNodes;
                    mensajes = new wsEnvioMensaje[1];

                    mensajes[0] = new wsEnvioMensaje(msj[0]);
                }

            }
        }

        public struct wsRespuestaAutorizacion
        {
            public string claveAccesoConsultada;
            public int numeroComprobantes;


            public wsComprobanteAutorizacion[] autorizaciones;

            public wsRespuestaAutorizacion(XmlNode[] data)
            {
                claveAccesoConsultada = data[0].FirstChild.Value;
                numeroComprobantes = int.Parse(data[1].FirstChild.Value);
                XmlNode nodoComp = data[2];
                autorizaciones = new wsComprobanteAutorizacion[nodoComp.ChildNodes.Count];
                for (int i = 0; i < nodoComp.ChildNodes.Count; i++)
                    autorizaciones[i] = new wsComprobanteAutorizacion(nodoComp.ChildNodes[i]);
            }
        }

        public static string VerAutorizacion(string claveAcceso, out string codigo, out string autorizacion, out DateTime fechaAutorizacion)
        {
            autorizacion = "";
            fechaAutorizacion = DateTime.Now;

            try
            {

                if (claveAcceso.Length < 49)
                {
                    codigo = "01";
                    return "clave de acceso incorrecta";
                }


                //pruebas
                //wsAutorizacion.AutorizacionComprobantesOfflineClient wsAut = new wsAutorizacion.AutorizacionComprobantesOfflineClient();

                //produccion
                wsAutorizacionProd.AutorizacionComprobantesOfflineClient wsAut = new wsAutorizacionProd.AutorizacionComprobantesOfflineClient();


                XmlNode[] resp = (XmlNode[])wsAut.autorizacionComprobante(claveAcceso);

                wsRespuestaAutorizacion r = new wsRespuestaAutorizacion(resp);
                int numeroComprobantes = r.numeroComprobantes;


                if (numeroComprobantes != 0)
                {
                    string mensaje = r.autorizaciones[0].estado == "AUTORIZADO" ? "" : r.autorizaciones[0].mensajes[0].informacionAdicional;

                    if (r.autorizaciones[0].estado == "AUTORIZADO")
                    {
                        codigo = "200";
                        fechaAutorizacion = DateTime.Parse(r.autorizaciones[0].fechaAutorizacion);
                        autorizacion = r.autorizaciones[0].autorizacion;

                        return r.autorizaciones[0].estado;
                    }
                    else
                    {
                        codigo = "01";
                        return mensaje;
                    }



                }
                else
                {
                    codigo = "01";
                    return "No se encuentran autorizaciones para dicho documento";
                }

            }
            catch (Exception ex)
            {
                throw new Exception("Error al Revisar Autorizacion: " + ex.Message);
            }
        }
    }
}
