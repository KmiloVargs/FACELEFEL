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
using System.Globalization;

using System.Diagnostics;
using RestSharp;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormTicketFebos
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        private static String FebosId;
        private static String IdSeguimiento;


        public SEI_FormTicketFebos(String FormUID, String _FebosID, String _IdSeguimiento)
        {
            CargarXML();
            FebosId = _FebosID;
            IdSeguimiento = _IdSeguimiento;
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
                xml = xml + "Formularios\\" + "FormTicketAutomatico.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_TICK").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormTicketFebos.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;

            try
            {
                if (pVal.BeforeAction == false)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);

                        if (pVal.ItemUID.Equals("Item_3"))
                        {
                            CrearTicketFebos(oForm);
                        }
                       
                    }
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private static void CrearTicketFebos(SAPbouiCOM.Form _oForm)
        {
            SAPbouiCOM.EditText mensaje = null;
            SAPbouiCOM.EditText correo = null;
            SAPbouiCOM.EditText errorIngresado = null;

            try
            {
                mensaje = _oForm.Items.Item("Item_1").Specific;
                correo = _oForm.Items.Item("Item_5").Specific;
                errorIngresado = _oForm.Items.Item("Item_7").Specific;

                if (FuncionesComunes.IsValidEmail(correo.Value))
                {
                    FuncionesComunes.CrearTicketFebos(FebosId, IdSeguimiento, correo.Value, errorIngresado.Value, mensaje.Value,0);
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Error: " + "El Correo ingresado no es valido", 1);
                }

            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.MessageBox("Error: " + e.Message, 1);
            }
        }  

    }
}
