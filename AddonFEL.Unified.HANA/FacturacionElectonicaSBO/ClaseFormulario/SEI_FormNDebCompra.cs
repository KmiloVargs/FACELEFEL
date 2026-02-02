using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;
using FacturacionElectonicaSBO.Conexiones;

// en que parte llamo la creación de GeneraDTE?
namespace FacturacionElectonicaSBO.ClaseFormulario
{
    class SEI_FormNDebCompra
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        public static ArrayList formatosvalidos = new ArrayList() { "56" };
        private static int idMB;

        public static void m_SBO_Appl_dataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Documents oDoc = null;

            try
            {
                if (BusinessObjectInfo.BeforeAction == false)
                {
                    if (BusinessObjectInfo.ActionSuccess == true)
                    {
                        if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD)
                        {
                            //oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                            //oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                            //ResultMessage result = btn_EnviarSII();
                        }
                    }
                }
            }
            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "m_SBO_Appl_DataEvent() > SEI_FormNDebCompra.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            FuncionesComunes oFC = null;

            BubbleEvent = true;
            String valorindicador = "";
            String Serie = "";
            int panelvl;
            ArrayList formatosvalidos = new ArrayList();
            SAPbobsCOM.Recordset oRec = null;
            SAPbouiCOM.EditText oEditext = null;
            SAPbouiCOM.ComboBox oComboTipoImpr = null;
            String TipoImpresion = "";
            SAPbobsCOM.Documents oDoc = null;
            String febosId = "";
            String oBPLId = "";
            SAPbouiCOM.ComboBox oCombobox = null;

            try
            {
                if (pVal.BeforeAction == true)
                {

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK || (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED))
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                        if (pVal.ItemUID.Equals("1"))
                        {
                            if (pVal.FormMode == 3 || pVal.FormMode == 2)
                            {
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                valorindicador = oCombobox.Value;

                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("88").Specific;
                                Serie = oCombobox.Value;

                                if (valorindicador.Trim().Equals(""))
                                {
                                    BubbleEvent = false;

                                    result = Msj_Appl.Errores(9, "Ingrese un indicador");
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }

                                else if (!formatosvalidos.Contains(valorindicador))
                                {
                                    //BubbleEvent = false;
                                    result = Msj_Appl.Errores(9, "Ingrese el Indicador de Nota de Débito electrónica");
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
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
                                    oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                                    oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                                    oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                    oComboTipoImpr = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                                    TipoImpresion = oComboTipoImpr.Value.ToString();
                                    febosId = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                                    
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
                                        String rutaPDF = "";
                                        result = oFC.VisualizarPDF(febosId, 0, int.Parse(oBPLId));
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
                            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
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
                                    FuncionesComunes.TrazaDocumento(oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value, oDoc);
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

                        CargarEstructuraFEL();

                        if (pVal.FormMode == 3 || pVal.FormMode == 2)
                        {
                            oForm.Freeze(true);

                            if (pVal.FormMode == 3)
                            {
                                panelvl = oForm.PaneLevel;
                                oForm.PaneLevel = FuncionesComunes.customPanel;
                                oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                oEditext.Value = "";
                                oForm.PaneLevel = panelvl;

                                //panelvl = oForm.PaneLevel;
                                //oForm.PaneLevel = FuncionesComunes.customPanel;
                                //oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IREF").Specific;
                                //oCombobox.Select("", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                //oForm.PaneLevel = panelvl;

                                //panelvl = oForm.PaneLevel;
                                //oForm.PaneLevel = FuncionesComunes.customPanel;
                                //oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FREF").Specific;
                                //oEditext.Value = "";
                                //oForm.PaneLevel = panelvl;

                                //panelvl = oForm.PaneLevel;
                                //oForm.PaneLevel = FuncionesComunes.customPanel;
                                //oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FCHR").Specific;
                                //oEditext.Value = "";
                                //oForm.PaneLevel = panelvl;

                                //panelvl = oForm.PaneLevel;
                                //oForm.PaneLevel = FuncionesComunes.customPanel;
                                //oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_CREF").Specific;
                                //oCombobox.Select("", SAPbouiCOM.BoSearchKey.psk_ByValue);
                                //oForm.PaneLevel = panelvl;
                            }

                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = 7;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                            oCombobox.Select("46", SAPbouiCOM.BoSearchKey.psk_ByValue);
                            oForm.PaneLevel = panelvl;

                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = FuncionesComunes.customPanel;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                            oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);

                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                            oCombobox.Select("0", SAPbouiCOM.BoSearchKey.psk_Index);
                            oForm.PaneLevel = panelvl;
                            oForm.Freeze(false);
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
            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_FormNDebCompracs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        public static ResultMessage btn_EnviarSII()
        {
            SAPbobsCOM.Recordset oRec = null;
            FuncionesComunes oFC = null;
            SAPbobsCOM.Documents oDoc = null;
            ResultMessage result = null;
            String rutaPDF = "";
            String rutaDescargaPDF = "";

            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
            oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

            if (formatosvalidos.Contains(oDoc.Indicator.ToString()))
            {
                if (oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value.Equals(""))
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Enviando Documento " + oDoc.DocNum.ToString() + " [DE" + oDoc.DocEntry.ToString() + "-IND" + oDoc.Indicator.ToString() + "-BOO" + 18 + "]", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    result = Comunes.GeneraDTE.ConstruirDTE(Int32.Parse(oDoc.DocEntry.ToString()), oDoc.Indicator.ToString(), 18, 0);
                    if (result != null && result.Success)
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                        String query = "";
                        String febos_ID = result.FebosId;
                        String folio = result.folio;
                        oFC = new FuncionesComunes();

                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo PDF " + result.folio + " [DE" + oDoc.DocEntry.ToString() + "-IND" + oDoc.Indicator.ToString() + "-BOO" + 13 + "]", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        result = oFC.VisualizarPDF(febos_ID, 0,result.idSucursal);

                        if (result.Success == true)
                        {
                            String fechactual = DateTime.Now.ToString("yyyy-MM");
                            rutaDescargaPDF = SEI_FormAmbienteFebos.urlFebos.Equals("1") ? System.Configuration.ConfigurationManager.AppSettings["rutapdfdescargaPr"].ToString() + "\\" + SEI_FormAmbienteFebos.razonSocial : System.Configuration.ConfigurationManager.AppSettings["rutapdfdescarga"].ToString() + "\\" + SEI_FormAmbienteFebos.razonSocial;
                            rutaDescargaPDF = rutaDescargaPDF + "\\" + fechactual + "\\" + oDoc.Indicator;

                            if (result.url != null)
                            {
                                rutaPDF = rutaDescargaPDF + "\\" + SEI_FormAmbienteFebos.razonSocial + "_" + oDoc.Indicator + "_" + folio + ".pdf";
                                oFC.descargaPDF(result.url, rutaPDF, rutaDescargaPDF);
                            }
                        }
                    }
                    else
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    }
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Documento Enviado con Anterioridad", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
            else
            {
                String s = "El documento no posee un indicador válido para ser enviado ";
                result = Comunes.Msj_Appl.Errores(14, s);
                result.Success = false;
                result.Mensaje = s;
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
                oForm.Width = 700;
                //Creacion de Folder Facturacion Electronica
                oForm.DataSources.UserDataSources.Add("FolderFE", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);
                oForm.DataSources.DBDataSources.Add("OPCH");

                oItem = oForm.Items.Add("fd_fc", SAPbouiCOM.BoFormItemTypes.it_FOLDER);
                oItem.Left = oForm.Items.Item("1320002137").Left + oForm.Items.Item("1320002137").Width;
                oItem.Width = oForm.Items.Item("138").Width;
                oItem.Top = oForm.Items.Item("138").Top;
                oItem.Height = oForm.Items.Item("138").Height;
                oItem.FromPane = 0;
                oItem.ToPane = 0;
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
                oCombobox.DataBind.SetBound(true, "OPCH", "U_SEI_IMPR");

                //Campo estatico Documento Referencia
                oItem = oForm.Items.Add("st_dref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 20;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_IREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Indicador Referencia";

                //Edit Text Febos ID
                oItem = oForm.Items.Add("SEI_IREF", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 20;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, "OPCH", "U_SEI_INREF");

                //Campo estatico Folio Referencia
                oItem = oForm.Items.Add("st_fref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 40;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Folio Referencia";

                //Edit Text Febos ID
                oItem = oForm.Items.Add("SEI_FREF", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 40;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "OPCH", "U_SEI_FOREF");

                //Campo estatico Fecha Referencia
                oItem = oForm.Items.Add("st_fchr", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 60;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FCHR";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Fecha Referencia";

                //Edit Text Febos ID
                oItem = oForm.Items.Add("SEI_FCHR", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 60;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "OPCH", "U_SEI_FEREF");

                //Campo estatico Fecha Referencia
                oItem = oForm.Items.Add("st_cref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 80;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_CREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Motivo Referencia";

                //Edit Text Febos ID
                oItem = oForm.Items.Add("SEI_CREF", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 80;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, "OPCH", "U_SEI_CREF");

                //Campo estatico Fecha Referencia
                oItem = oForm.Items.Add("st_rref", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 100;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_RAREF";
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Razon Referencia";

                //Edit Text Febos ID
                oItem = oForm.Items.Add("SEI_RAREF", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 100;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "OPCH", "U_SEI_RAREF");


                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_feid", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 120;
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
                oItem.Top = oForm.Items.Item("18").Top + 120;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "OPCH", "U_SEI_FEBOSID");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_timp", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 140;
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
                oItem.Top = oForm.Items.Item("18").Top + 140;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = panel;
                oItem.FromPane = panel;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.ValidValues.Add("0", "Original");
                oCombobox.ValidValues.Add("1", "Cedible");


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
            int obId = 0;
            try { obId = int.Parse(((SAPbouiCOM.ComboBox)oForm.Items.Item("2001").Specific).Value.Trim()); } catch { }
            idMB = obId;
            if (SEI_FormAmbienteFebos.MultiRut == true)
            {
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