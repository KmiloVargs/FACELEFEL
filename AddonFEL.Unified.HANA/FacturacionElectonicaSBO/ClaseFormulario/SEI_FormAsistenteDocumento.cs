using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;


namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormAsistenteDocumento
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            int panelvl;
            try
            {
                if (pVal.BeforeAction == true)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
                    {
                        if (Eventos_SBO.activaform.Equals("133"))
                        {
                            SAPbouiCOM.ComboBox oCombobox = null;
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(Eventos_SBO.activaform_fact);
                            oForm.Freeze(true);
                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = 7;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                            oCombobox.Select("33", SAPbouiCOM.BoSearchKey.psk_ByValue);
                            oForm.PaneLevel = panelvl;
                            oForm.PaneLevel = FuncionesComunes.customPanel;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                            oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
                            oForm.PaneLevel = panelvl;
                            oForm.Freeze(false);

                        }
                        else if (Eventos_SBO.activaform.Equals("65304"))
                        {
                            SAPbouiCOM.ComboBox oCombobox = null;
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(Eventos_SBO.activaform_fact);
                            oForm.Freeze(true);
                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = 7;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                            oCombobox.Select("35", SAPbouiCOM.BoSearchKey.psk_ByValue);
                            oForm.PaneLevel = panelvl;
                            oForm.PaneLevel = FuncionesComunes.customPanel;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                            oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
                            oForm.PaneLevel = panelvl;
                            oForm.Freeze(false);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_FormAsistenteDocumento.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
    }
}
