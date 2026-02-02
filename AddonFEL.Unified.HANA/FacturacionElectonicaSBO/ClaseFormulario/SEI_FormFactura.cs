using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;
using System.Threading;
using System.ComponentModel;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormFactura
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        private static int idMB = 0;
        
        public static void m_SBO_Appl_dataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Documents oDocument = null;
            int cod_documento = 0;
            String query = "";
            int errorcode = 0;
            SAPbobsCOM.Documents oDoc = null;
            SAPbobsCOM.Recordset oRec = null;
            FuncionesComunes oFC = null;
            String QueryLimpiarFebosID = "";
            String QueryEnvioAutomatico = "";

            try
            {
                if (BusinessObjectInfo.BeforeAction == false)
                {
                    if (BusinessObjectInfo.ActionSuccess == true)
                    {
                        if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD)
                        {
                            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                            oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                            //Limpiar FebosId de documento anterior ("Copiar desde").
                            oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            QueryLimpiarFebosID = @"UPDATE OINV SET ""U_SEI_FEBOSID"" = '' WHERE ""DocEntry""= '" + oDoc.DocEntry.ToString() + "'";
                            oRec.DoQuery(QueryLimpiarFebosID);

                            //Verificar si el envio automatico esta habilitado.
                            if (Config.EnvioAutomatico())
                            {
                                ResultMessage result = btn_EnviarSII();
                            }

                            FuncionesComunes.LiberarObjetoGenerico(oDoc);
                            FuncionesComunes.LiberarObjetoGenerico(oRec);
                        }
                    }
                }
                else
                {
                    if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD)
                    {
                        //Validar direcciones antes de crear documento.
                        SAPbouiCOM.DBDataSource oDBDataSource = oForm.DataSources.DBDataSources.Item("INV12");
                        SAPbouiCOM.DBDataSource oDBDataSourceTabla = oForm.DataSources.DBDataSources.Item("OINV");
                        SAPbouiCOM.DBDataSource oDBDataLineTabla = oForm.DataSources.DBDataSources.Item("INV1");

                        String msjeError = String.Empty;
                        Boolean validacion = true;

                        String calleReceptor = String.Empty;
                        String comunaReceptor = String.Empty;
                        String ciudadReceptor = String.Empty;
                        String indicador = String.Empty;

                        calleReceptor = oDBDataSource.GetValue("StreetB", 0).Replace(" ", String.Empty);
                        comunaReceptor = oDBDataSource.GetValue("CountyB", 0).Replace(" ", String.Empty);
                        ciudadReceptor = oDBDataSource.GetValue("CityB", 0).Replace(" ", String.Empty);
                        indicador = oDBDataSourceTabla.GetValue("Indicator", 0);

                        if (!indicador.Equals("NA") && !indicador.Equals("NT"))
                        {
                            for (int i = 0; i < oDBDataLineTabla.Size; i++)
                            {
                                if (oDBDataLineTabla.GetValue("Dscription", i).Replace(" ", String.Empty).Equals(""))
                                {
                                    msjeError = "-Todos los articulos deben tener descripcion.";
                                    validacion = false;
                                    break;
                                }
                            }

                            if (calleReceptor.Equals(""))
                            {
                                msjeError = msjeError + "\n" + "-Debe completar la calle del destinatario de factura (Calle/Apartado de correos).";
                                validacion = false;
                            }

                            if (comunaReceptor.Equals(""))
                            {
                                msjeError = msjeError + "\n" + "-Debe completar la comuna del destinatario de factura (Condado).";
                                validacion = false;
                            }

                            if (ciudadReceptor.Equals(""))
                            {
                                msjeError = msjeError + "\n" + "-Debe completar la ciudad del destinatario de factura.";
                                validacion = false;
                            }

                            if (validacion == false)
                            {
                                Conexion_SBO.m_SBO_Appl.MessageBox(msjeError, 1);
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(msjeError, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                BubbleEvent = false;
                            }
                        }
 
                    }
                }
            }
            catch (Exception ex)
            {
                result = Msj_Appl.Errores(14, "m_SBO_Appl_dataEvent() > SEI_FormFactura.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            String valorindicador = "";
            String Serie = "";
            int i = 0;
            int panelvl;
            ArrayList formatosvalidos = new ArrayList();
            SAPbouiCOM.EditText oEditext = null;
            SAPbouiCOM.ComboBox oComboTipoImpr = null;
            String TipoImpresion = "";
            SAPbobsCOM.Recordset oRec = null;
            String febosId = "";
            String oBPLId = "";
            FuncionesComunes oFC = null;
            SAPbobsCOM.Documents oDoc = null;
            SAPbouiCOM.ComboBox oCombobox = null;
            ResultMessage result = null;
            String rutaPDF = "";
            String rutaDescargaPDF = "";

            try
            {
                
                if (pVal.FormTypeEx.Equals("133"))
                {
                    if (pVal.BeforeAction == true)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK || (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED))
                        {
                           
                            if (pVal.ItemUID.Equals("1"))
                            {
                                if (pVal.FormMode == 3 || pVal.FormMode == 2)
                                {
                                    //Conexion_SBO.m_SBO_Appl.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Indicator, "", "");
                                    
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                    valorindicador = oCombobox.Value;
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("88").Specific;
                                    Serie = oCombobox.Value;
                                    if (pVal.FormTypeEx.Equals("133"))
                                    {
                                        formatosvalidos.AddRange(new string[] { "33", "NA", "NT", "46" });

                                        if (!formatosvalidos.Contains(valorindicador))
                                        {
                                            BubbleEvent = false;
                                            result = Msj_Appl.Errores(9, "Ingrese un indicador financiero de factura electronica correcto: 33-NA-NT-46");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                    }
                                    else if (pVal.FormTypeEx.Equals("65302"))
                                    {
                                        formatosvalidos.AddRange(new string[] { "34", "NA", "NT" });
                                        if (!formatosvalidos.Contains(valorindicador))
                                        {
                                            BubbleEvent = false;
                                            result = Msj_Appl.Errores(9, "Ingrese un indicador financiero de factura exenta electronica correcto: 34-NA-NT");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                    }
                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_rpr"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        result = btn_EnviarSII();

                                        if (result!=null && result.Success)
                                        {
                                            Conexion_SBO.m_SBO_Appl.ActivateMenuItem("1304");
                                        }                                        
                                    }
                                }
                                else {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se puede enviar documento. Documento no creado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_pdf"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    oFC = new FuncionesComunes();
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                        oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                                        oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                        oComboTipoImpr = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                        TipoImpresion = oComboTipoImpr.Value;
                                        febosId = oEditext.Value;
                                        try
                                        {
                                            oBPLId = ((SAPbouiCOM.ComboBox)oForm.Items.Item("2001").Specific).Value.Trim();
                                            if (string.IsNullOrEmpty(oBPLId))
                                                oBPLId = "0";
                                        }
                                        catch (Exception)
                                        {
                                            oBPLId = "0";
                                        }
                                        
                                        
                                        oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        if (febosId.Equals(""))
                                        {
                                            BubbleEvent = false;
                                            result = Msj_Appl.Errores(9, "Documento sin Febos Id");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        else
                                        {
                                            String rutapdfdescarga = "";
                                            //String rutaPDF = "";
                                            //oRec.DoQuery("Select U_SEI_FEBOSID from OINV Where FolioNum = '" + oEditext.Value.ToString() + "' and DocSubType = '--'");
                                            result = oFC.VisualizarPDF(febosId, TipoImpresion.ToString().Equals("1")?1:0, int.Parse(oBPLId));
                                            if (result.Success == true)
                                            {
                                                String fechactual = DateTime.Now.ToString("yyyy-MM");
                                                rutapdfdescarga = System.Configuration.ConfigurationManager.AppSettings["rutapdfdescarga"].ToString();
                                                rutapdfdescarga = rutapdfdescarga + "\\" + fechactual + "\\" + oDoc.Indicator;
                                                if (result.url != null)
                                                {
                                                    rutaPDF = rutapdfdescarga + "\\" + oDoc.FolioNumber + ".pdf";
                                                    oFC.obtenerPDF(result.url, rutaPDF, rutapdfdescarga);
                                                }
                                                if (result.url2 != null)
                                                {
                                                    rutaPDF = rutapdfdescarga + "\\" + oDoc.FolioNumber + "_C.pdf";
                                                    oFC.obtenerPDF(result.url2, rutaPDF, rutapdfdescarga);
                                                }

                                                //oRec.DoQuery("Select U_SEI_FEBOSID from OINV Where FolioNum = '" + oEditext.Value.ToString() + "' and DocSubType = '--'");
                                                //oFC.VisualizarPDF(febosId, TipoImpresion);
                                                //Comunes.GeneraDTE_Factura.ConstruirDTE(Int32.Parse(oRec.Fields.Item(0).Value.ToString()), oRec.Fields.Item(1).Value.ToString());
                                            }
                                            else 
                                            {
                                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                            }
                                        }
                                    }
                                }
                                else {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se puede visualizar el documento. Documento no creado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_trz"))
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Realizando traza del documento...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                {
                                    oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                    if (oDoc.Browser.GetByKeys(oForm.BusinessObject.Key))
                                    {
                                        febosId = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                                        if (febosId.Equals(""))
                                        {
                                            BubbleEvent = false;

                                            result = Msj_Appl.Errores(9, "Documento sin Febos Id");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        else
                                        {
                                            result = FuncionesComunes.TrazaDocumento(oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value, oDoc);
                                            if (result!=null && result.Success)
                                            {
                                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                            }
                                            else
                                            {
                                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                            }
                                        }

                                    }
                                }
                            }
                            else if (pVal.ItemUID.Equals("fd_fc"))
                            {
                                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
                                {
                                    oForm.Freeze(true);
                                    oForm.PaneLevel = FuncionesComunes.customPanel;
                                    oForm.Freeze(false);
                                }
                            }
                            else if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                        {
                            
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                            Eventos_SBO.activaform = pVal.FormTypeEx; //Utilizado para conocer el tipo de formmulario activo 
                            Eventos_SBO.activaform_fact = pVal.FormUID;//Utilizado para conocer el id del formulario activo
                            CargarEstructuraFEL();

                            if (pVal.FormMode == 3 || pVal.FormMode == 2)
                            {
                                oForm.Freeze(true);
                                if (pVal.FormMode == 3)
                                {
                                    /* panelvl = oForm.PaneLevel;
                                     oForm.PaneLevel = FuncionesComunes.customPanel;
                                     oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                     oEditext.Value = "";
                                     oForm.PaneLevel = panelvl;*/
                                }
                                oForm.Freeze(true);
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = 7;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                oCombobox.Select("33", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                oForm.PaneLevel = panelvl;
                                //oForm.Freeze(false);
                                
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = FuncionesComunes.customPanel;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                                oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
  
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                oCombobox.Select("1", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                oForm.PaneLevel = panelvl;
                                oForm.Freeze(false);

                                //oForm.Refresh();
                            }

                        }
                    }
                    else 
                    {
                        //oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                       
                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                        {
                            if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                        {
                            if (pVal.ItemUID.Equals("2001"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                    }
                }
                else if (pVal.FormTypeEx.Equals("65302"))
                {

                    if (pVal.BeforeAction == true)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK || (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED))
                        {
                            if (pVal.ItemUID.Equals("1"))
                            {
                                formatosvalidos.AddRange(new string[] { "32", "34", "NA", "NT" });
                                if (pVal.FormMode == 3 || pVal.FormMode == 2)
                                {
                                    //Conexion_SBO.m_SBO_Appl.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Indicator, "", "");
                                    
                                    oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                    valorindicador = oCombobox.Value;
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("88").Specific;
                                    Serie = oCombobox.Value;

                                    if (valorindicador.Trim().Equals(""))
                                    {
                                        BubbleEvent = false;
                                       
                                        result =  Msj_Appl.Errores(9, "Ingrese un indicador");
                                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                    }

                                    else if (!formatosvalidos.Contains(valorindicador))
                                    {
                                        BubbleEvent = false;
                                        
                                        result = Msj_Appl.Errores(9, "Ingrese el indicador de Factura Electrónica exenta correcto: 32-34-NA-NT");
                                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                    }
                                }
                            }
                            /* else if (pVal.ItemUID.Equals("fd_fc"))
                             {
                                 oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                 if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                 {
                                     oForm.Freeze(true);
                                     oForm.PaneLevel = FuncionesComunes.customPanel;
                                     oForm.Freeze(false);
                                 }
                             }*/
                            else if (pVal.ItemUID.Equals("bt_rpr"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                        oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);
                                        //oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("211").Specific;

                                        //oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        //if (oEditext.Value.ToString().Equals(""))
                                        //{
                                        //    BubbleEvent = false;
                                        //    Msj_Appl.Errores(9, "Documento sin folio");
                                        //}
                                        //else
                                        //{
                                        //    oRec.DoQuery("Select DocEntry, Indicator from OINV Where FolioNum = '" + oEditext.Value.ToString() + "' and DocSubType = 'IE'");
                                        Comunes.GeneraDTE.ConstruirDTE(Int32.Parse(oDoc.DocEntry.ToString()), oDoc.Indicator.ToString(), 13, 0);
                                        Conexion_SBO.m_SBO_Appl.ActivateMenuItem("1304");
                                        //}
                                    }
                                }
                                else { 
                                      Conexion_SBO.m_SBO_Appl.StatusBar.SetText(" No se puede enviar documento. Documento no creado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                     }
                            }
                            else if (pVal.ItemUID.Equals("bt_pdf"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    oFC = new FuncionesComunes();
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                        oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                                        //oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                        //oComboTipoImpr = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                        TipoImpresion = oComboTipoImpr.Value.ToString();
                                        febosId = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                                        oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                                        try
                                        {
                                            oBPLId = ((SAPbouiCOM.ComboBox)oForm.Items.Item("2001").Specific).Value.Trim();
                                        }
                                        catch (Exception)
                                        {
                                            oBPLId = "0";
                                        }

                                        if (febosId.Equals(""))
                                        {
                                            BubbleEvent = false;

                                            result = Msj_Appl.Errores(9, "Documento sin Febos Id");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        else
                                        {
                                            //oRec.DoQuery("Select U_SEI_FEBOSID from OINV Where FolioNum = '" + oEditext.Value.ToString() + "' and DocSubType = '--'");
                                            oFC.VisualizarPDF(febosId, TipoImpresion.ToString().Equals("1")?1:0,int.Parse(oBPLId));
                                            //Comunes.GeneraDTE_Factura.ConstruirDTE(Int32.Parse(oRec.Fields.Item(0).Value.ToString()), oRec.Fields.Item(1).Value.ToString());
                                        }
                                    }
                                }
                                else {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se puede visualizar el documento. Documento no creado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                      }
                            }
                            else if (pVal.ItemUID.Equals("bt_trz"))
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Realizando traza del documento...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                {
                                    oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                    if (oDoc.Browser.GetByKeys(oForm.BusinessObject.Key))
                                    {
                                        febosId = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                                        if (febosId.Equals(""))
                                        {
                                            BubbleEvent = false;

                                            result = Msj_Appl.Errores(9, "Documento sin Febos Id");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        else
                                        {
                                            result = FuncionesComunes.TrazaDocumento(oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value, oDoc);
                                            if (result!=null && result.Success)
                                            {
                                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                            }
                                            else
                                            {
                                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                            }
                                        }

                                    }
                                }
                            }
                            else if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                        {
                            
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                            Eventos_SBO.activaform = pVal.FormTypeEx; //Utilizado para conocer el tipo de formmulario activo 
                            Eventos_SBO.activaform_fact = pVal.FormUID;//Utilizado para conocer el id del formulario activo
                            CargarEstructuraFEL();

                            if (pVal.FormMode == 3 || pVal.FormMode == 2)
                            {
                                oForm.Freeze(true);
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = 7;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                oCombobox.Select("34", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                oForm.PaneLevel = panelvl;
/*
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = FuncionesComunes.customPanel;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                                oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);

                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                oCombobox.Select("0", SAPbouiCOM.BoSearchKey.psk_Index);
                                oForm.PaneLevel = panelvl;
                                oForm.Freeze(false);*/
                            }
                            oForm.Update();

                        }
                    }
                    else
                    {
                        //oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);

                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                        {
                            if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                        {
                            if (pVal.ItemUID.Equals("2001"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                    }
                }

                else if (pVal.FormTypeEx.Equals("65307")) //Factura Exportacion
                {

                    if (pVal.BeforeAction == true)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK || (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED))
                        {
                            if (pVal.ItemUID.Equals("1"))
                            {
                                formatosvalidos.AddRange(new string[] { "10", "NA", "NT" });
                                if (pVal.FormMode == 3 || pVal.FormMode == 2)
                                {
                                    //Conexion_SBO.m_SBO_Appl.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Indicator, "", "");
                                    
                                    oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                    valorindicador = oCombobox.Value;
                                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("88").Specific;
                                    Serie = oCombobox.Value;

                                    if (valorindicador.Trim().Equals(""))
                                    {
                                        BubbleEvent = false;
                                      
                                        result =   Msj_Appl.Errores(9, "Ingrese un indicador");
                                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                    }

                                    else if (!formatosvalidos.Contains(valorindicador))
                                    {
                                        BubbleEvent = false;

                                        result = Msj_Appl.Errores(9, "Ingrese el indicador de Factura Exportación correcto: 10-NA-NT");
                                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                    }
                                }
                            }
                            else if (pVal.ItemUID.Equals("fd_fc"))
                            {
                                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                {
                                    oForm.Freeze(true);
                                    oForm.PaneLevel = FuncionesComunes.customPanel;
                                    oForm.Freeze(false);
                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_rpr"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        result = btn_EnviarSII();
                                        if (result != null && result.Success)
                                        {
                                            Conexion_SBO.m_SBO_Appl.ActivateMenuItem("1304");
                                        }
                                    }
                                }
                                else
                                {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se puede enviar documento. Documento no creado.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_pdf"))
                            {
                                if (pVal.FormMode != 0)
                                {
                                    oFC = new FuncionesComunes();
                                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                                    {
                                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                        oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                                        oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                        oComboTipoImpr = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                        TipoImpresion = oComboTipoImpr.Value;
                                        febosId = oEditext.Value;

                                        try
                                        {
                                            oBPLId = ((SAPbouiCOM.ComboBox)oForm.Items.Item("2001").Specific).Value.Trim();
                                        }
                                        catch (Exception)
                                        {
                                            oBPLId = "0";
                                        }

                                        oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        if (febosId.Equals(""))
                                        {
                                            BubbleEvent = false;
                                            result = Msj_Appl.Errores(9, "Documento sin Febos Id");
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        else
                                        {
                                            String rutapdfdescarga = "";
                                            //String rutaPDF = "";
                                            //oRec.DoQuery("Select U_SEI_FEBOSID from OINV Where FolioNum = '" + oEditext.Value.ToString() + "' and DocSubType = '--'");
                                            result = oFC.VisualizarPDF(febosId, 0,int.Parse(oBPLId));
                                            if (result.Success == true)
                                            {
                                                String fechactual = DateTime.Now.ToString("yyyy-MM");
                                                rutapdfdescarga = System.Configuration.ConfigurationManager.AppSettings["rutapdfdescarga"].ToString();
                                                rutapdfdescarga = rutapdfdescarga + "\\" + fechactual + "\\" + oDoc.Indicator;

                                                if (result.url != null)
                                                {
                                                    rutaPDF = rutapdfdescarga + "\\" + oDoc.FolioNumber + ".pdf";
                                                    oFC.obtenerPDF(result.url, rutaPDF, rutapdfdescarga);
                                                }

                                            }
                                        }

                                    }
                                }
                                else
                                {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se puede visualizar el documento. Documento no creado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }
                            }
                            else if (pVal.ItemUID.Equals("bt_trz"))
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Realizando traza del documento...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED){
                                oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                                if (oDoc.Browser.GetByKeys(oForm.BusinessObject.Key))
                                {
                                    febosId = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                                    if (febosId.Equals(""))
                                    {
                                        BubbleEvent = false;
                                       
                                        result =  Msj_Appl.Errores(9, "Documento sin Febos Id");
                                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                    }
                                    else
                                    {
                                        result = FuncionesComunes.TrazaDocumento(oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value, oDoc);
                                        if (result!=null && result.Success)
                                        {
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                        }
                                        else
                                        {
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                    }
                                   
                                }
                              }
                            }
                            else if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                        {
                            
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                            Eventos_SBO.activaform = pVal.FormTypeEx; //Utilizado para conocer el tipo de formmulario activo 
                            Eventos_SBO.activaform_fact = pVal.FormUID;//Utilizado para conocer el id del formulario activo
                            CargarEstructuraFEL();

                            if (pVal.FormMode == 3 || pVal.FormMode == 2)
                            {
                                oForm.Freeze(true);
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = 7;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                oCombobox.Select("", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                oForm.PaneLevel = panelvl;

                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = FuncionesComunes.customPanel;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                                oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                oCombobox.Select("1", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                oForm.PaneLevel = panelvl;
                                oForm.Freeze(false);
                            }
                            oForm.Update();

                        }
                    }
                    else
                    {
                        //oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);

                        if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
                        {
                            oForm.Width = 900;
                            oForm.Height = 700;
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                        {
                            if (pVal.ItemUID.Equals("57"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                        else if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
                        {
                            if (pVal.ItemUID.Equals("2001"))
                            {
                                Habilita_EnviarSII();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                
                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_FormFactura.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        public static ResultMessage btn_EnviarSII()
        {
            SAPbobsCOM.Recordset oRec = null;
            FuncionesComunes oFC = new FuncionesComunes();
            SAPbobsCOM.Documents oDoc = null;
            ResultMessage result = null;
            String rutaPDF = "";
            String rutaDescargaPDF = "";
            String msjeErrorValidacion = String.Empty;
            Boolean errorValidacion = true;
            ResultMessage resultValidacionDatosEmisor = null;
            int indicadorCedible = 0;
            ArrayList formatosvalidos = new ArrayList();

            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
            oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);
            idMB = oDoc.BPL_IDAssignedToInvoice;
            formatosvalidos.AddRange(new int[] { 3, 5, 7, 8, 9, 99, 103, 108, 109, 110, 111, 117, 118, 119, 121, 125, 126, 128 });


            if (!oDoc.Indicator.ToString().Equals("33") && !oDoc.Indicator.ToString().Equals("34") && !oDoc.Indicator.ToString().Equals("10"))
            {
                errorValidacion = false;
                msjeErrorValidacion = "Indicador Financiero Incorrecto";
            }

            if (oDoc.Indicator.ToString().Equals("33") || oDoc.Indicator.ToString().Equals("34"))
            {
                indicadorCedible = 1;
            }
            else
            {
                indicadorCedible = 0;
            }

            if (oDoc.Cancelled.ToString().Equals("tYES"))
            {
                errorValidacion = false;
                msjeErrorValidacion = "No es posible enviar un documento cancelado";
            }

            if (!oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value.Equals(""))
            {
                errorValidacion = false;
                msjeErrorValidacion = "Documento Enviado con Anterioridad";
            }
            if (SEI_FormAmbienteFebos.MultiRut == true)
                resultValidacionDatosEmisor = oFC.validaCamposEmisor(idMB);
            else
                resultValidacionDatosEmisor = oFC.validaCamposEmisor();

            if (errorValidacion && resultValidacionDatosEmisor.Success)
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Enviando Documento " + oDoc.DocNum.ToString() + " [DE" + oDoc.DocEntry.ToString() + "-IND" + oDoc.Indicator.ToString() + "-BOO" + 13 + "]", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    result = Comunes.GeneraDTE.ConstruirDTE(Int32.Parse(oDoc.DocEntry.ToString()), oDoc.Indicator.ToString(), 13, 0);

                    if (result != null && result.Success)
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                        String febos_ID = result.FebosId;
                        String folio = result.folio;
                        oFC = new FuncionesComunes();

                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo PDF " + result.folio + " [DE" + oDoc.DocEntry.ToString() + "-IND" + oDoc.Indicator.ToString() + "-BOO" + 13 + "]", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        result = oFC.VisualizarPDF(febos_ID, indicadorCedible,result.idSucursal);

                        if (result.Success == true)
                        {
                            String fechactual = DateTime.Now.ToString("yyyy-MM");
                            rutaDescargaPDF = SEI_FormAmbienteFebos.urlFebos.Equals("1") ? System.Configuration.ConfigurationManager.AppSettings["rutapdfdescargaPr"].ToString() + "\\" + SEI_FormAmbienteFebos.razonSocial : System.Configuration.ConfigurationManager.AppSettings["rutapdfdescarga"].ToString() + "\\" + SEI_FormAmbienteFebos.razonSocial;
                            rutaDescargaPDF = rutaDescargaPDF + "\\" + fechactual + "\\" + oDoc.Indicator;

                            if (result.url != null)
                            {
                                rutaPDF = rutaDescargaPDF + "\\" + SEI_FormAmbienteFebos.razonSocial  + "_" + oDoc.Indicator + "_" + folio + ".pdf";
                                oFC.descargaPDF(result.url, rutaPDF, rutaDescargaPDF);
                            }

                            if(indicadorCedible == 1)
                            {
                                if (result.url2 != null)
                                {
                                    rutaPDF = rutaDescargaPDF + "\\" + SEI_FormAmbienteFebos.razonSocial + "_" + oDoc.Indicator + "_" + folio + "_C.pdf";
                                    oFC.descargaPDF(result.url2, rutaPDF, rutaDescargaPDF);
                                }
                            }
                                
                        }
                    }
                    else
                    {
                        Conexion_SBO.m_SBO_Appl.MessageBox("Documento NO enviado al SII : "+ result.Mensaje, 1);

                        if (formatosvalidos.Contains(result.codigo))
                        {
                            int respuesta = Conexion_SBO.m_SBO_Appl.MessageBox("Desea reportar el error al facturador electronico?.", 1, "SI", "NO", "");

                            if (respuesta == 1)
                            {
                                SEI_FormTicketFebos oticket = new SEI_FormTicketFebos("SEI_TICK", result.FebosId, result.idSeguimiento);
                            }
                        }
                        else if (result.codigo == 148)
                        {
                            FuncionesComunes.ReaAsignarFolioInternalID(result, oDoc);
                        }
                    }
            }
            else 
            {
                Conexion_SBO.m_SBO_Appl.MessageBox("Documento NO enviado al SII : " + msjeErrorValidacion + resultValidacionDatosEmisor.Mensaje, 1);
            }

            FuncionesComunes.LiberarObjetoGenerico(oDoc);
            return result;
        }

        private static void CargarEstructuraFEL()
        {
            SAPbouiCOM.Item oItem = null;
            SAPbouiCOM.Button oButton = null;
            SAPbouiCOM.Folder oFolder = null;
            SAPbouiCOM.StaticText oStaticText = null;
            SAPbouiCOM.ComboBox oCombobox = null;
            SAPbouiCOM.EditText oEditext = null;
            try
            {
                int panel = FuncionesComunes.customPanel;

                oForm.DataSources.UserDataSources.Add("FolderFE", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.DBDataSources.Add("OINV");

                oItem = oForm.Items.Add("fd_fc", SAPbouiCOM.BoFormItemTypes.it_FOLDER);
                oItem.Left = oForm.Items.Item("1320002137").Left + oForm.Items.Item("1320002137").Width;
                oItem.Width = oForm.Items.Item("138").Width;
                oItem.Top = oForm.Items.Item("138").Top;
                oItem.Height = oForm.Items.Item("138").Height;
                oItem.FromPane = 0;
                oItem.ToPane = panel;
                oItem.AffectsFormMode = false;
                oFolder = ((SAPbouiCOM.Folder)(oItem.Specific));
                // set the caption
                oFolder.Caption = "Facturacion Electronica";
                oFolder.AutoPaneSelection = true;
                oFolder.Pane = panel;
                oFolder.DataBind.SetBound(true, "", "FolderFE");
                oFolder.GroupWith(oForm.Items.Item("1320002137").UniqueID);


                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_dimp", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_IMPR";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Documento Impreso";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_IMPR", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, "OINV", "U_SEI_IMPR");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_feid", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 20;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FEID";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Febos ID";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_FEID", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top +20;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "OINV", "U_SEI_FEBOSID");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_timp", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 40;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_TIMP";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Tipo Impresion";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_TIMP", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 40;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.ValidValues.Add("0", "Original");
                oCombobox.ValidValues.Add("1", "Cedible");
                //oCombobox.DataBind.SetBound(true, "OINV", "U_SEI_IMPR");

                /*
                int topRef = 20;
                int posRef = 3;
                String headerTable = "OINV";
                
                //Campo estatico Indicador Referencia
                oItem = oForm.Items.Add("st_dref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + (posRef * topRef);
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_IREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Indicador Referencia";

                //Edit Text Indicador Referencia
                oItem = oForm.Items.Add("SEI_IREF", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + (posRef++ * topRef);
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, headerTable, "U_SEI_INREF");

                //Campo estatico Folio Referencia
                oItem = oForm.Items.Add("st_fref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + (posRef * topRef);
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Folio Referencia";

                //Edit Text Folio Referencia
                oItem = oForm.Items.Add("SEI_FREF", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + (posRef++ * topRef); 
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, headerTable, "U_SEI_FOREF");

                //Campo estatico Fecha Referencia
                oItem = oForm.Items.Add("st_fchr", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + (posRef * topRef);
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FCHR";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Fecha Referencia";

                //Edit Text Fecha Referencia
                oItem = oForm.Items.Add("SEI_FCHR", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + (posRef++ * topRef); ;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, headerTable, "U_SEI_FEREF");

                //Campo estatico Motivo Referencia
                oItem = oForm.Items.Add("st_cref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + (posRef * topRef);
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_CREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Motivo Referencia";

                //Edit Text Motivo Referencia
                oItem = oForm.Items.Add("SEI_CREF", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + (posRef++ * topRef); ;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, headerTable, "U_SEI_CREF");

                //Campo estatico Razon Referencia
                oItem = oForm.Items.Add("st_rref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + (posRef * topRef);
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_RAREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Razon Referencia";

                //Edit Text Razon Referencia
                oItem = oForm.Items.Add("SEI_RAREF", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + (posRef++ * topRef); ;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, headerTable, "U_SEI_RAREF");
                */

                oItem = oForm.Items.Add("bt_rpr", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                oItem.Left = oForm.Items.Item("2").Left + oForm.Items.Item("2").Width + 10;
                oItem.Width = oForm.Items.Item("1").Width;
                oItem.Top = oForm.Items.Item("1").Top;
                oItem.Height = oForm.Items.Item("1").Height;
                oItem.FromPane = 0;
                oItem.ToPane = 0;

                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Visible, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);


                oButton = ((SAPbouiCOM.Button)(oItem.Specific));
                // set the caption
                oButton.Caption = "Enviar SII";

                oItem = oForm.Items.Add("bt_pdf", SAPbouiCOM.BoFormItemTypes.it_BUTTON);

                if (ClaseFormulario.SEI_FormAmbienteFebos.SeDebeMoverBotones)
                {
                    oItem.Left = oForm.Items.Item("2").Left + oForm.Items.Item("2").Width + 10;
                    oItem.Top = oForm.Items.Item("1").Top - 27;
                }
                else
                {
                    oItem.Left = oForm.Items.Item("bt_rpr").Left + oForm.Items.Item("bt_rpr").Width + 5;
                    oItem.Top = oForm.Items.Item("1").Top;
                }



                oItem.Width = oForm.Items.Item("1").Width;               
                oItem.Height = oForm.Items.Item("1").Height;
                oItem.FromPane = 0;
                oItem.ToPane = 0;

                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Visible, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);

                oButton = ((SAPbouiCOM.Button)(oItem.Specific));
                // set the caption
                oButton.Caption = "Ver PDF";

                if (!ClaseFormulario.SEI_FormAmbienteFebos.SeDebeMoverBotones)
                {
                    oItem = oForm.Items.Add("bt_trz", SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                    oItem.Left = oForm.Items.Item("bt_pdf").Left + oForm.Items.Item("bt_pdf").Width + 5;
                    oItem.Width = oForm.Items.Item("1").Width;
                    oItem.Top = oForm.Items.Item("1").Top;
                    oItem.Height = oForm.Items.Item("1").Height;
                    oItem.FromPane = 0;
                    oItem.ToPane = 0;

                    oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                    oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                    oItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Visible, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);

                    oButton = ((SAPbouiCOM.Button)(oItem.Specific));
                    // set the caption
                    oButton.Caption = "Estado DTE";
                }              

            }
            catch (Exception ex)
            {
            }
        }

        private static void Habilita_EnviarSII()
        {
            
            if (SEI_FormAmbienteFebos.MultiRut == true)
            {
                int obId = 0;
                try { obId = int.Parse(((SAPbouiCOM.ComboBox)oForm.Items.Item("2001").Specific).Value.Trim()); } catch { }
                idMB = obId;

                //verificar que tenga habilitado la opcion de facturar
                if (SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == obId).Habilitado == true)
                {
                    oForm.Items.Item("bt_rpr").Enabled = true;
                }
                else
                {
                    oForm.Items.Item("bt_rpr").Enabled = false;
                }
            }
            else
            {
                oForm.Items.Item("bt_rpr").Enabled = true;
            }
        }
    }
}
