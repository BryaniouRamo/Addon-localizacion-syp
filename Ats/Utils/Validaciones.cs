using Ats.Entities;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;

namespace Ats.Utils
{
    public static class Validaciones
    {
        public static void ValidarFactura(
    SAPbobsCOM.Company oCompany,
    Retenciones retenciones,
    List<Retenciones> ListaRetencionesCONFACT,
    List<Retenciones> ListaRetencionesSINFACT)
        {
            SAPbobsCOM.Recordset rs =
                (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            // Primer select
            string sql1 = $@"
        SELECT ""DocEntry"", ""DocStatus""
        FROM {Database.DB_NAME}.""OINV""
        WHERE ""U_SYP_SERIESUC"" = '{retenciones.establecimiento}'
          AND ""U_SYP_MDSD"" = '{retenciones.ptoEmision}'
          AND ""U_SYP_MDCD"" = '{retenciones.sec}'";

            rs.DoQuery(sql1);

            string docEntry = rs.Fields.Item("DocEntry")?.Value.ToString() ?? "0";
            string docStatus = rs.Fields.Item("DocStatus")?.Value.ToString() ?? "";

            // Segundo select por número de autorización
            if (docEntry == "0" && !string.IsNullOrEmpty(retenciones.numAutDocSustento))
            {
                string sql2 = $@"
            SELECT ""DocEntry"", ""DocStatus""
            FROM {Database.DB_NAME}.""OINV""
            WHERE ""U_SYP_NROAUTO"" = '{retenciones.numAutDocSustento}'";

                rs.DoQuery(sql2);

                docEntry = rs.Fields.Item("DocEntry")?.Value.ToString() ?? "0";
                docStatus = rs.Fields.Item("DocStatus")?.Value.ToString() ?? "";
            }

            // Clasificación final
            if (docEntry != "0")
            {
                if (docStatus == "C")
                {
                    ListaRetencionesSINFACT.Add(retenciones); // Cerrada
                }
                else
                {
                    retenciones.DocEntry = docEntry;          // Abierta
                    ListaRetencionesCONFACT.Add(retenciones);
                }
            }
            else
            {
                ListaRetencionesSINFACT.Add(retenciones);      // No existe
            }
        }

        public static bool ExisteCampoUDO(SAPbobsCOM.Company company, string tabla, string campo)
        {
            SAPbobsCOM.Recordset rs = null;

            try
            {
                rs = (SAPbobsCOM.Recordset)company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string query = $@"
            SELECT COUNT(*) AS ""Existe""
            FROM CUFD
            WHERE ""TableID"" = '{tabla}'
              AND ""AliasID"" = '{campo.Replace("U_", "")}'";

                rs.DoQuery(query);

                return Convert.ToInt32(rs.Fields.Item("Existe").Value) > 0;
            }
            catch
            {
                return false;
            }
            finally
            {
                if (rs != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
            }
        }

    }
}
