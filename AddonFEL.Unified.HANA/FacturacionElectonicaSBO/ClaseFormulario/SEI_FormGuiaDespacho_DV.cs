using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormGuiaDespacho_DV
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        public static int errCode = -1;
        public static String errMsj = "";
        private static int idMB;

        public static void m_SBO_Appl_dataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Documents oDocument = null;
            SAPbobsCOM.Documents oDoc = null;
            SAPbobsCOM.Recordset oRec = null;
            String QueryLimpiarFebosID = "";

            //DEVOLUCION COMPRAS

            try
            {
                if (BusinessObjectInfo.BeforeAction == false)
                {
                    if (BusinessObjectInfo.ActionSuccess == true)
                    {
                        if (BusinessObjectInfo.EventType == SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD)
                        {
                            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
                            oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

                            //Limpiar FebosId de documento anterior ("Copiar desde").
                            oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            QueryLimpiarFebosID = @"UPDATE ORPD SET ""U_SEI_FEBOSID"" = '' WHERE ""DocEntry""= '" + oDoc.DocEntry.ToString() + "'";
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
            }
            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "m_SBO_Appl_DataEvent() > SEI_FormGuiaDespachoDV.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        public static void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            FuncionesComunes oFC = null;
            BubbleEvent = true;
            String valorindicador = "";
            int panelvl;
            ArrayList formatosvalidos = new ArrayList();
            SAPbobsCOM.Recordset oRec = null;
            SAPbouiCOM.EditText oEditext = null;
            SAPbouiCOM.ComboBox oComboTipoImpr = null;
            formatosvalidos.AddRange(new string[] { "50", "52", "NA", "NT", "IN", "UN" });
            SAPbobsCOM.Documents oDoc = null;
            String TipoImpresion = null;
            String febosId = null;
            String oBPLId = "";
            String Serie = null;
            String rutaPDF = "";
            String rutaDescargaPDF = "";
            try
            {
                if (pVal.BeforeAction == true)
                {
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK || (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED))
                    {
                        oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                        if (pVal.ItemUID.Equals("1"))
                        {
                            if (pVal.FormMode == 3 || pVal.FormMode == 2)
                            {
                                SAPbouiCOM.ComboBox oCombobox = null;
                                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                                valorindicador = oCombobox.Value;
                                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("88").Specific;
                                Serie = oCombobox.Value;

                                // Agregar Referencia automaticamente de orden de compra.


                                //if (!formatosvalidos.Contains(valorindicador))
                                //{
                                //    BubbleEvent = false;
                                //    Msj_Appl.Errores(9, "Ingrese el indicador de guia de despacho electronica");
                                //}
                                //else 
                                if (!formatosvalidos.Contains(valorindicador))
                                {
                                    BubbleEvent = false;

                                    result = Msj_Appl.Errores(9, "Ingrese un indicador financiero de Guia de Despacho electronica correcto: 50- 52- NA- NT- IN- UN ");
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }
                            }

                        }
                        else if (pVal.ItemUID.Equals("fd_fc"))
                        {
                            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(pVal.FormUID);
                            if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
                            {
                                oForm.Freeze(true);
                                oForm.PaneLevel = 100;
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
                                    oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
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
                                        result = oFC.VisualizarPDF(febosId, 0, int.Parse(oBPLId));
                                        if (result.Success == true)
                                        {
                                            rutapdfdescarga = System.Configuration.ConfigurationManager.AppSettings["rutapdfdescarga"].ToString();
                                            if (result.url != null)
                                            {
                                                rutaPDF = rutapdfdescarga + "\\DV" + oDoc.Indicator + "_" + oDoc.FolioNumber + ".pdf";
                                                oFC.obtenerPDF(result.url, rutaPDF, rutapdfdescarga);
                                            }
                                            //if (result.url2 != null)
                                            //{
                                            //    rutaPDF = rutapdfdescarga + "\\DV" + oDoc.Indicator + "_" + oDoc.FolioNumber + "_C.pdf";
                                            //    oFC.obtenerPDF(result.url2, rutaPDF, rutapdfdescarga);
                                            //}
                                        }
                                        else
                                        {
                                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                        }
                                        //Comunes.GeneraDTE_Factura.ConstruirDTE(Int32.Parse(oRec.Fields.Item(0).Value.ToString()), oRec.Fields.Item(1).Value.ToString());
                                    }
                                    FuncionesComunes.LiberarObjetoGenerico(oDoc);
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

                            if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                            {
                                oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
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
                                        result = FuncionesComunes.TrazaDocumento(oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value,oDoc);
                                        if (result.Success)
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
                        SAPbouiCOM.ComboBox oCombobox = null;
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);

                        CargarEstructuraFEL();

                        if (pVal.FormMode == 3 || pVal.FormMode == 2)
                        {
                            oForm.Freeze(true);

                            if (pVal.FormMode == 3)
                            {
                                /* panelvl = oForm.PaneLevel;
                                 oForm.PaneLevel = 100;
                                 oEditext = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                                 oEditext.Value = "";
                                 oForm.PaneLevel = panelvl;*/
                            }

                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = 7;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("120").Specific;
                            oCombobox.Select("52", SAPbouiCOM.BoSearchKey.psk_ByValue);
                            oForm.PaneLevel = panelvl;

                            panelvl = oForm.PaneLevel;
                            oForm.PaneLevel = 100;
                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                            oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);

                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_TIMP").Specific;
                            oCombobox.Select("0", SAPbouiCOM.BoSearchKey.psk_Index);

                            oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_ITRS").Specific;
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
                FuncionesComunes.LiberarObjetoGenerico(oDoc);
                result = Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > SEI_GuiaDespachoDV.cs" + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }

        private static ResultMessage btn_EnviarSII()
        {
            SAPbobsCOM.Recordset oRec = null;
            FuncionesComunes oFC = null;
            SAPbobsCOM.Documents oDoc = null;
            ResultMessage result = null;
            String rutaPDF = "";
            String rutaDescargaPDF = "";
            ArrayList formatosvalidos = new ArrayList();
            formatosvalidos.AddRange(new int[] { 3, 5, 7, 8, 9, 99, 103, 108, 109, 110, 111, 117, 118, 119, 121, 125, 126, 128 });

            oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
            oDoc.Browser.GetByKeys(oForm.BusinessObject.Key);

            if (oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value.Equals(""))
            {
                if (oDoc.Indicator.ToString().Equals("52"))
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Enviando Documento " + oDoc.DocNum.ToString() + " [DE" + oDoc.DocEntry.ToString() + "-IND" + oDoc.Indicator.ToString() + "-BOO" + 21 + "]", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    result = Comunes.GeneraDTE.ConstruirDTE(Int32.Parse(oDoc.DocEntry.ToString()), oDoc.Indicator.ToString(), 21, 0);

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
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Indicador Financiero Incorrecto", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
            else
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Documento Enviado con Anterioridad", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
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

                oForm.DataSources.DBDataSources.Add("ORPD");
                oForm.DataSources.UserDataSources.Add("FolderFE", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1);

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
                oFolder.Pane = 100;
                oFolder.DataBind.SetBound(true, "", "FolderFE");
                oFolder.GroupWith(oForm.Items.Item("1320002137").UniqueID);

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_dimp", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_IMPR";
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Documento Impreso";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_IMPR", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, "ORPD", "U_SEI_IMPR");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_itras", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 20;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_ITRS";
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Indicador de Traslado";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_ITRS", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 20;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oCombobox = ((SAPbouiCOM.ComboBox)(oItem.Specific));
                oCombobox.DataBind.SetBound(true, "ORPD", "U_SEI_ITRS");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_feid", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 40;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_FEID";
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Febos ID";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_FEID", SAPbouiCOM.BoFormItemTypes.it_EDIT);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 40;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oEditext = ((SAPbouiCOM.EditText)(oItem.Specific));
                oEditext.DataBind.SetBound(true, "ORPD", "U_SEI_FEBOSID");

                //Campo estatico Documento Impreso
                oItem = oForm.Items.Add("st_timp", SAPbouiCOM.BoFormItemTypes.it_STATIC);
                oItem.Left = oForm.Items.Item("19").Left;
                oItem.Width = oForm.Items.Item("19").Width;
                oItem.Top = oForm.Items.Item("19").Top + 60;
                oItem.Height = oForm.Items.Item("19").Height;
                oItem.LinkTo = "SEI_TIMP";
                oItem.ToPane = 100;
                oItem.FromPane = 100;
                oStaticText = ((SAPbouiCOM.StaticText)(oItem.Specific));
                oStaticText.Caption = "Tipo Impresion";

                //Campo Combo Docuemento Impreso
                oItem = oForm.Items.Add("SEI_TIMP", SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX);
                oItem.Left = oForm.Items.Item("18").Left;
                oItem.Width = oForm.Items.Item("18").Width;
                oItem.Top = oForm.Items.Item("18").Top + 60;
                oItem.Height = oForm.Items.Item("18").Height;
                oItem.DisplayDesc = true;
                oItem.ToPane = 100;
                oItem.FromPane = 100;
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
                oItem.Enabled = false;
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
                oItem.Enabled = false;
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
