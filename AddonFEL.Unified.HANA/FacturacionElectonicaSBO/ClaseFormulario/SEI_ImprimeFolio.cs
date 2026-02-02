using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_ImprimeFolio
    {

        #region Atributos
        public static SAPbouiCOM.Form oForm = null;
        #endregion

        #region Metodos publicos
        public static ResultMessage result = new ResultMessage();
        public static void m_SBO_Appl_dataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            int cod_documento = 0;
            SAPbobsCOM.Documents oDocument = null;
            try
            {
                if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE)
                {
                    if (BusinessObjectInfo.BeforeAction == false)
                    {
                        if (BusinessObjectInfo.ActionSuccess == true)
                        {
                            if (Eventos_SBO.validaimpresiondocument == true)
                            {
                                if (BusinessObjectInfo.Type.Equals("13"))
                                {
                                    oDocument = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                }
                                else if (BusinessObjectInfo.Type.Equals("14"))
                                {
                                    oDocument = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                                }
                                else if (BusinessObjectInfo.Type.Equals("15"))
                                {
                                    oDocument = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                                }


                                if (oDocument.Browser.GetByKeys(BusinessObjectInfo.ObjectKey))
                                {
                                    cod_documento = oDocument.DocEntry;

                                    if (oDocument.UserFields.Fields.Item("U_SEI_IMPR").Value.Equals("0"))
                                    {
                                        switch ((oDocument.Indicator))
                                        {
                                            case "33":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 13, 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                            case "61":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 14, 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                            case "52":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 15, 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                            case "34":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 13, 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                            case "56":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 13 , 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                            case "39":
                                                GeneraDTE.ConstruirDTE(cod_documento, oDocument.Indicator, 13, 0);
                                                Eventos_SBO.validaimpresiondocument = false;
                                                break;
                                        }
                                    }
                                }
                            }
                        }
                    }

                }
            }
            catch (Exception ex)
            { 
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_DataEvent() > SEI_DocumentoVenta.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
  
        }
        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction == false)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
                    {
                        if (pVal.FormTypeEx.Equals("65081") && pVal.ItemUID.Equals("4"))
                        {
                            Eventos_SBO.validaimpresiondocument = true;
                        }
                    }
                    else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                        oForm.Items.Item("7").Enabled = false;
                    }
                }
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_DocumentoVenta.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
        public static void m_SBO_Appl_PrintEvent(ref SAPbouiCOM.PrintEventInfo printEventInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;
            String valorindicador = "";
            ArrayList formatosvalidos = new ArrayList();
            formatosvalidos.AddRange(new string[] { "33", "61", "52" });
            try
            {
                if (printEventInfo.BeforeAction == true)
                {
                    oForm = Conexion_SBO.m_SBO_Appl.Forms.ActiveForm;
                    SAPbouiCOM.ComboBox oCombobox = null;
                    //oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(printEventInfo.FormUID);
                    String a = oForm.GetAsXML();
                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                    valorindicador = oCombobox.Value;

                    if (formatosvalidos.Contains(valorindicador))
                    {
                        BubbleEvent = false;
                    }

                }
                
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_DocumentoVenta.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }
        public static void m_SBO_Appl_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                oForm = Conexion_SBO.m_SBO_Appl.Forms.ActiveForm;
                switch (oForm.Type)
                {
                    case 133:
                        AsignarIndicadorDocumento("33");
                        break;
                    case 179:
                        AsignarIndicadorDocumento("61");
                        break;
                    case 140:
                        AsignarIndicadorDocumento("52");
                        break;
                    case 65303:
                        AsignarIndicadorDocumento("56");
                        break;
                    case 65304:
                        AsignarIndicadorDocumento("39");
                        break;
                    case 60004:
                        oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
                        break;
                }


            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_MenuEvent() > SEI_FormFactura.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
        #endregion

        #region Metodos privados
        private static void AsignarIndicadorDocumento(String indicator)
        {
            oForm = Conexion_SBO.m_SBO_Appl.Forms.ActiveForm;
            SAPbouiCOM.ComboBox oCombobox = null;
            int panelvl = -1;
            try
            {
                oForm.Freeze(true);
                panelvl = oForm.PaneLevel;
                oForm.PaneLevel = 7;
                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                oCombobox.Select(indicator, SAPbouiCOM.BoSearchKey.psk_ByValue);
                oForm.PaneLevel = panelvl;
                oForm.Freeze(false);
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_MenuEvent() > SEI_AsignarIndicadorDocumento.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }
        #endregion

    }
}
