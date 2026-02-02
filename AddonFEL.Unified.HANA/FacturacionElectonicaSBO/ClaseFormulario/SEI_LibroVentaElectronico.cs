using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml;
using System.Windows.Forms;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_LibroVentaElectronico
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();

        public SEI_LibroVentaElectronico(String FormUID)
        {
            CargarXML_AF();
            CargarFormulario(FormUID);
        }

        private void CargarFormulario(string FormUID)
        {
            String query = "";
            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
            //oForm = Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_LVE");
            query = "Select Code, Name From OFPR";
            FuncionesComunes.CrearCFL(oForm, query, "dbs_pct", "ct_pct", "4", "cfl_pct");
            Eventos_SBO.ValorValido[] valoresTipoLibro = new Eventos_SBO.ValorValido[]
                { 
                  new Eventos_SBO.ValorValido("MENSUAL", "MENSUAL"), 
                  new Eventos_SBO.ValorValido("ESPECIAL", "ESPECIAL"), 
                  new Eventos_SBO.ValorValido("RECTIFICA", "RECTIFICA") 
                };
            CargarComboBox(oForm, valoresTipoLibro, "6");
            Eventos_SBO.ValorValido[] valoresTipoVenta = new Eventos_SBO.ValorValido[] 
                { 
                  new Eventos_SBO.ValorValido("TOTAL", "TOTAL"), 
                  new Eventos_SBO.ValorValido("PARCIAL", "PARCIAL"), 
                  new Eventos_SBO.ValorValido("FINAL", "FINAL") 
                };

            CargarComboBox(oForm, valoresTipoVenta, "8");
        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            String query = "";
            SAPbouiCOM.ComboBox oCombobox = null;
            String valortipoVenta = "";
            SAPbouiCOM.Item oItem = null;
            try
            {
                if (pVal.BeforeAction == false)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST)
                    {
                        SAPbouiCOM.IChooseFromListEvent oCFLEvento = null; //Inicializa el CFL Event
                        oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));//Castea el evento del CFL a un CFL Event
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);//Se obtiene el formulario actual
                        string sCFL_ID = null;
                        sCFL_ID = oCFLEvento.ChooseFromListUID;
                        SAPbouiCOM.ChooseFromList oCFL = null;
                        oCFL = oForm.ChooseFromLists.Item(sCFL_ID);
                        if (oCFLEvento.BeforeAction == false)
                        {
                            SAPbouiCOM.DataTable oDataTable = null; //Inicializa un objeto DateTable
                            oDataTable = oCFLEvento.SelectedObjects;//El datateble obtiene el valor seleccionado en el CFL
                            string val = null;
                            try
                            {
                                val = System.Convert.ToString(oDataTable.GetValue(1, 0));//Se castea a String el valor del datatable en una posicion determinada
                            }
                            catch (Exception ex)
                            {

                            }
                            if (pVal.ItemUID == "4")
                            {
                                oForm.DataSources.UserDataSources.Item("dbs_pct").ValueEx = val;
                            }

                        }
                    }
                    else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                    {
                        SAPbouiCOM.EditText oEdittext = null;
                        String ct_percont = "";
                        String tp_libro = "";
                        String tp_venta = "";
                        String cod_rectifica = "";
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                        if (pVal.ItemUID.Equals("1"))
                        {
                            //    oEdittext = (SAPbouiCOM.EditText)oForm.Items.Item("4").Specific;
                            //    ct_percont = oEdittext.Value;
                            //    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("6").Specific;
                            //    tp_libro = oCombobox.Value;
                            //    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("8").Specific;
                            //    tp_venta = oCombobox.Value;
                            //    oEdittext = (SAPbouiCOM.EditText)oForm.Items.Item("9").Specific;
                            //    cod_rectifica = oEdittext.Value;
                            //    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Generando Libro de Venta...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            //    result=GenereDTE_LibroVenta.ConstruirDTE(ct_percont, tp_libro, tp_venta, cod_rectifica);
                            //    if (result!=null && result.Success)
                            //    {
                            //        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            //    }
                            //    else
                            //    {
                            //        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            //    }

                            //}
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                        {
                            //if (pVal.ItemUID.Equals("6"))
                            //{
                            //    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("6").Specific;
                            //    valortipoVenta = oCombobox.Value;
                            //    if (valortipoVenta.Equals("RECTIFICA"))
                            //    {
                            //        oItem = oForm.Items.Item("9");
                            //        oItem.Enabled = true;
                            //    }
                            //    else
                            //    {
                            //        oItem = oForm.Items.Item("9");
                            //        oItem.Enabled = false;
                            //        SAPbouiCOM.EditText oEdittext = (SAPbouiCOM.EditText)oForm.Items.Item("9").Specific;
                            //        oEdittext.Value = "";
                            //    }
                            //}
                        }
                    }

                }
            }
            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_LibroVentaElectronico.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        static public void CargarXML_AF()
        {
            SAPbouiCOM.Form oForm = null;
            XmlDocument oXmlDoc = null;
            try
            {

                oXmlDoc = new XmlDocument();

                //SAPbouiCOM.FormCreationParams creationPackage = null;
                //creationPackage = (SAPbouiCOM.FormCreationParams)Conexion_SBO.m_SBO_Appl.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams);
                //creationPackage.UniqueID = "SEI_LVE";
                //creationPackage.FormType = "SEI_LVE";
                //creationPackage.ObjectType = "SEI_LVE";

                String xml = "";
                //xml = System.IO.Directory.GetParent(Application.StartupPath).ToString();
                //xml = System.IO.Directory.GetParent(xml).ToString() + "\\";
                //xml = Application.StartupPath.ToString();
                xml = Application.StartupPath.ToString();
                xml += "\\";
                xml = xml + "Formularios\\" + "FormLibroVenta.xml";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_LVE").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
                //creationPackage.XmlData = sXML;

                //oForm.Visible = true;
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "CargarXML_AF > SEI_LibroVentaElectronico.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        public static void CargarComboBox(SAPbouiCOM.Form oForm, Eventos_SBO.ValorValido[] valores, String campoID)
        {
            SAPbouiCOM.ComboBox oCombobox = null;
            SAPbouiCOM.Item oItem = null;
            try
            {
                oItem = oForm.Items.Item(campoID);
                oItem.DisplayDesc = false;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                foreach (Eventos_SBO.ValorValido vv in valores)
                {
                    oCombobox.ValidValues.Add(vv.valor, vv.descripcion);
                }
            }
            catch (Exception ex)
            {

            }

        }
    }
}
