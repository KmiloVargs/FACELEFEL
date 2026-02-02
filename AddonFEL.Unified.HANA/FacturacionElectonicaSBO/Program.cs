using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;
using System.Data;
using System.IO;
using System.Windows.Forms;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Net;

namespace FacturacionElectonicaSBO
{
    static class Program
    {
        
        /// <summary>
        /// Punto de entrada principal para la aplicación.
        /// </summary>
        [STAThread]
        static void Main()
        {
            Conexion_SBO oConexion = null;
            oConexion = new Conexion_SBO();
            Eventos_SBO oEvent = null;
            oEvent = new Eventos_SBO();

            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;

            Application.Run();
        }
    }
}
