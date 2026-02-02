using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;
using System.Xml.Linq;
using System.Windows.Forms;
using System.Threading;
using System.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;
using System.Data;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using FacturacionElectonicaSBO.Conexiones;
using System.Globalization;

using System.Diagnostics;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormIdSeguimiento
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        private static String TokenConfig;
        private static String AmbienteConfig;


        public SEI_FormIdSeguimiento(String FormUID)
        {
            CargarXML();
           // traerDatos();
        }

        private void CargarXML()
        {
            XmlDocument oXmlDoc = null;
            try
            {
                oXmlDoc = new XmlDocument();

                String xml = "";
                xml = Application.StartupPath.ToString();
                xml += "\\";
                xml = xml + "Formularios\\" + "FormIdSeguimiento.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_FLOG").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormIdSeguimiento.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;
            SAPbouiCOM.EditText IdSeguimiento = null;
            ResultMessage result = new ResultMessage();

            try
            {
                if (pVal.BeforeAction == false)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);

                        if (pVal.ItemUID.Equals("Item_1"))
                        {
                            IdSeguimiento = (SAPbouiCOM.EditText)oForm.Items.Item("Item_4").Specific;

                            if (!String.IsNullOrEmpty(IdSeguimiento.Value))
                            {
                                result = FuncionesComunes.VerificarLog(IdSeguimiento.Value);
                                Conexion_SBO.m_SBO_Appl.MessageBox(result.Mensaje, 1);
                            }
                            else
                            {
                                Conexion_SBO.m_SBO_Appl.MessageBox("Se debe completar Id de Seguimiento.", 1);
                            }
                            
                        }
                    }
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }



    }
}
