using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;


namespace Ats.Utils
{
    public class EscribirArchivoLog
    {
        public static bool WriteLog(string strFileName, string strMessage)
        {
            try
            {
                // Ruta del directorio de logs
                string dirLog = Path.Combine("C:\\Users", Environment.UserName, "Documents\\LVS\\CargaXML\\logs");

                // Crear el directorio si no existe
                if (!Directory.Exists(dirLog))
                {
                    Directory.CreateDirectory(dirLog);
                }

                // Ruta completa del archivo
                string filePath = Path.Combine(dirLog, strFileName);

                // Abrir el archivo en modo de escritura
                using (FileStream objFilestream = new FileStream(filePath, FileMode.Append, FileAccess.Write))
                using (StreamWriter objStreamWriter = new StreamWriter(objFilestream))
                {
                    objStreamWriter.WriteLine(strMessage);
                }

                return true;
            }
            catch (Exception ex)
            {
                // Puedes agregar más detalles del error aquí si lo necesitas
                return false;
            }
        }

    }
}
