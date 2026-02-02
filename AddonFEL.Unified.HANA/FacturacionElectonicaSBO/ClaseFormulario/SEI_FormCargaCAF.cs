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

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormCargaCAF
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();

        public SEI_FormCargaCAF(String FormUID)
        {
            CargarXML();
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
                xml = xml + "Formularios\\" + "FormCargaCAF.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_CAF").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormCargaCAF.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;
            int iResponse;
            string nArchivo = "";

            try
            {
                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                if (pVal.BeforeAction == false)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                    {
                        if (pVal.ItemUID.Equals("18"))
                        {
                            System.Windows.Forms.Form form = new System.Windows.Forms.Form();
                            form.TopMost = true;
                            // Displays an OpenFileDialog so the user can select a Cursor.
                            OpenFileDialog openFileDialog1 = new OpenFileDialog();
                            //openFileDialog1.Filter = "Archivos Texto|*.txt";
                            openFileDialog1.Title = "Seleccione un archivo de cartola";

                            Thread thread = new Thread(() =>
                            {
                                try
                                {
                                    if (openFileDialog1.ShowDialog(form) == DialogResult.OK)
                                    {
                                        ((SAPbouiCOM.EditText)oForm.Items.Item("4").Specific).String = openFileDialog1.FileName;
                                    }
                                }
                                catch (Exception e)
                                { iResponse = Conexion_SBO.m_SBO_Appl.MessageBox("Error al cargar FileOpenBox", 1, "OK"); }
                            });
                            thread.SetApartmentState(ApartmentState.STA);
                            thread.Start();
                        }
                        else if (pVal.ItemUID.Equals("11"))
                        {
                            oForm.Close();
                        }

                        else if (pVal.ItemUID.Equals("10"))
                        {
                            // Primero Valida
                            nArchivo = ((SAPbouiCOM.EditText)oForm.Items.Item("4").Specific).Value;

                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Verificando, Por Favor espere ...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            // --- Carga Documentos en Matriz -----

                            if (File.Exists(nArchivo))
                            {
                                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_CAF");

                                StreamReader objReader = new StreamReader(nArchivo);
                                string sLine = "";
                                sLine = objReader.ReadToEnd();
                                objReader.Close();

                                //Comunes.CargaCAF.CargarCaf(sLine);

                            }
                            else
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("El Archivo no existe", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                        }

                    }
                }
            }
            catch
            { }
        }
    }
}
