using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Windows.Forms;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Globalization;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormFactMasiva
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();

        public SEI_FormFactMasiva(String FormUID)
        {
            CargarXML();
            Inicializacion();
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
                xml = xml + "Formularios\\" + "FormFactMasiva.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_FactMasiva").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }
            catch (Exception ex)
            {
                result = Msj_Appl.Errores(14, "CargarXML > FormFactMasiva.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        private void Inicializacion()
        {
            try
            {
                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_FactMasiva");
                SAPbouiCOM.ComboBox cTipoDoc = (SAPbouiCOM.ComboBox)oForm.Items.Item("cTipoDoc").Specific;
                cTipoDoc.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;

                SAPbouiCOM.ComboBox cTFecha = (SAPbouiCOM.ComboBox)oForm.Items.Item("cTFecha").Specific;
                cTFecha.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;

                //SAPbouiCOM.Matrix matrix = oForm.Items.Item("mtxDoc").Specific;
                //matrix.Columns.Item("").
            }
            catch (Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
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
                    oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                    switch (pVal.EventType)
                    {
                        case SAPbouiCOM.BoEventTypes.et_COMBO_SELECT:
                            switch (pVal.ItemUID)
                            {
                                case "cTipoDoc":
                                    CTipoDocSelectAfter();
                                    break;
                            }
                            break;
                        case SAPbouiCOM.BoEventTypes.et_CLICK:
                            switch (pVal.ItemUID)
                            {
                                case "Consultar":
                                    Consultar();
                                    break;
                                case "Emitir":
                                    Emitir();
                                    break;
                            }
                            break;
                        case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST:
                            switch (pVal.ItemUID)
                            {
                                case "DNDesde":
                                case "DNHasta":
                                    Choose_from_listSelect(ref pVal);
                                    break;
                            }
                            break;                        
                    }
                }
                else
                {
                    switch (pVal.EventType)
                    {
                        case SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED:
                            switch (pVal.ColUID)
                            {
                                case "ID":
                                    MATRIX_LINK_PRESSED(ref pVal);
                                    break;
                            }
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private static void CTipoDocSelectAfter()
        {
            try
            {
                SAPbouiCOM.ComboBox comboBox = ((SAPbouiCOM.ComboBox)oForm.Items.Item("cTipoDoc").Specific);
                SAPbouiCOM.EditText etDNDesde = ((SAPbouiCOM.EditText)oForm.Items.Item("DNDesde").Specific);
                SAPbouiCOM.EditText etDNHasta = ((SAPbouiCOM.EditText)oForm.Items.Item("DNHasta").Specific);
                switch (comboBox.Value)
                {
                    case "13":
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOINV";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOINV2";
                        break;
                    case "13IB": //Boleta
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOINV";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOINV2";
                        #region Condicion 1
                        SAPbouiCOM.ChooseFromList oCFLOINVIB = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV");
                        SAPbouiCOM.Conditions oCondsIB = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIB;
                        oCFLOINVIB.SetConditions(oCondsIB);
                        oCondIB = oCondsIB.Add();
                        oCondIB.Alias = "DocSubType";
                        oCondIB.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIB.CondVal = "IB";
                        oCFLOINVIB.SetConditions(oCondsIB);
                        #endregion Condicion 1

                        #region Condicion 2
                        SAPbouiCOM.ChooseFromList oCFLOINVIB2 = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV2");
                        SAPbouiCOM.Conditions oCondsIB2 = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIB2;
                        oCFLOINVIB2.SetConditions(oCondsIB2);
                        oCondIB2 = oCondsIB2.Add();
                        oCondIB2.Alias = "DocSubType";
                        oCondIB2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIB2.CondVal = "IB";
                        oCFLOINVIB2.SetConditions(oCondsIB2);
                        #endregion Condicion 2

                        break;
                    case "13IE"://Factura exenta
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOINV";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOINV2";
                        #region Condicion 1
                        SAPbouiCOM.ChooseFromList oCFLOINVIE = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV");
                        SAPbouiCOM.Conditions oCondsIE = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIE;
                        oCFLOINVIE.SetConditions(oCondsIE);
                        oCondIE = oCondsIE.Add();
                        oCondIE.Alias = "DocSubType";
                        oCondIE.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIE.CondVal = "IE";
                        oCFLOINVIE.SetConditions(oCondsIE);
                        #endregion Condicion 1

                        #region Condicion 2
                        SAPbouiCOM.ChooseFromList oCFLOINVIE2 = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV2");
                        SAPbouiCOM.Conditions oCondsIE2 = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIE2;
                        oCFLOINVIE2.SetConditions(oCondsIE2);
                        oCondIE2 = oCondsIE2.Add();
                        oCondIE2.Alias = "DocSubType";
                        oCondIE2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIE2.CondVal = "IE";
                        oCFLOINVIE2.SetConditions(oCondsIE2);
                        #endregion Condicion 2
                        break;
                    case "13IX"://Factura exportacion
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOINV";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOINV2";

                        #region Condicion 1
                        SAPbouiCOM.ChooseFromList oCFLOINVIX = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV");
                        SAPbouiCOM.Conditions oCondsIX = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIX;
                        oCFLOINVIX.SetConditions(oCondsIX);
                        oCondIX = oCondsIX.Add();
                        oCondIX.Alias = "DocSubType";
                        oCondIX.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIX.CondVal = "IX";
                        oCFLOINVIX.SetConditions(oCondsIX);
                        #endregion Condicion 1

                        #region Condicion 2
                        SAPbouiCOM.ChooseFromList oCFLOINVIX2 = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV2");
                        SAPbouiCOM.Conditions oCondsIX2 = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondIX2;
                        oCFLOINVIX2.SetConditions(oCondsIX2);
                        oCondIX2 = oCondsIX2.Add();
                        oCondIX2.Alias = "DocSubType";
                        oCondIX2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondIX2.CondVal = "IX";
                        oCFLOINVIX2.SetConditions(oCondsIX2);
                        #endregion Condicion 2
                        break;
                    case "13ND"://Nota de debito
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOINV";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOINV2";

                        #region Condicion 1
                        SAPbouiCOM.ChooseFromList oCFLOINVND = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV");
                        SAPbouiCOM.Conditions oCondsND = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondND;
                        oCFLOINVND.SetConditions(oCondsND);
                        oCondND = oCondsND.Add();
                        oCondND.Alias = "DocSubType";
                        oCondND.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondND.CondVal = "ND";
                        oCFLOINVND.SetConditions(oCondsND);
                        #endregion Condicion 1

                        #region Condicion 2
                        SAPbouiCOM.ChooseFromList oCFLOINVND2 = (SAPbouiCOM.ChooseFromList)oForm.ChooseFromLists.Item("CFOINV2");
                        SAPbouiCOM.Conditions oCondsND2 = new SAPbouiCOM.Conditions();
                        SAPbouiCOM.Condition oCondND2;
                        oCFLOINVND2.SetConditions(oCondsND2);
                        oCondND2 = oCondsND2.Add();
                        oCondND2.Alias = "DocSubType";
                        oCondND2.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCondND2.CondVal = "ND";
                        oCFLOINVND2.SetConditions(oCondsND2);
                        #endregion Condicion 2
                        break;                        
                    case "14":
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFORIN";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFORIN2";
                        break;
                    case "15":
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFODLN";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFODLN2";
                        break;
                    case "67":
                        etDNDesde.ChooseFromListAlias = "DocNum";
                        etDNDesde.ChooseFromListUID = "CFOWTR";
                        etDNHasta.ChooseFromListAlias = "DocNum";
                        etDNHasta.ChooseFromListUID = "CFOWTR2";
                        break;
                }
            }
            catch(Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private static void Choose_from_listSelect(ref SAPbouiCOM.ItemEvent pVal)
        {
            SAPbouiCOM.IChooseFromListEvent oCFLEvento = null;
            SAPbouiCOM.ChooseFromList oCFL = null;
            SAPbouiCOM.DataTable oDataTable = null;
            try
            {
                oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
                oCFL = oForm.ChooseFromLists.Item(oCFLEvento.ChooseFromListUID);
                oDataTable = oCFLEvento.SelectedObjects;
                string val = null;//, val2 = null;
                List<string> valores = new List<string>();
                if (oDataTable != null)
                {
                    try
                    {
                        switch (oCFL.ObjectType)
                        {
                            default:
                                val = System.Convert.ToString(oDataTable.GetValue("DocNum", 0));
                                break;
                        }
                    }
                    catch
                    { }
                    switch (pVal.ItemUID)
                    {
                        case "DNDesde":
                            oForm.DataSources.UserDataSources.Item("DNDesde").Value = val;
                            break;
                        case "DNHasta":
                            oForm.DataSources.UserDataSources.Item("NDHasta").Value = val;
                            break;
                    }
                }
            }
            catch(Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private static void MATRIX_LINK_PRESSED(ref SAPbouiCOM.ItemEvent pVal)
        {
            SAPbouiCOM.Matrix mtxDoc = oForm.Items.Item("mtxDoc").Specific;
            try
            {
                SAPbouiCOM.EditText eObjType = mtxDoc.Columns.Item("ObjType").Cells.Item(pVal.Row).Specific;
                //SAPbouiCOM.EditText eID = mtxDoc.Columns.Item("ID").Cells.Item(pVal.Row).Specific;
                SAPbouiCOM.Column oColumn = (SAPbouiCOM.Column)mtxDoc.Columns.Item("ID");
                SAPbouiCOM.LinkedButton oLink = ((SAPbouiCOM.LinkedButton)(oColumn.ExtendedObject));

                switch (eObjType.Value)
                {
                    case "13":                        
                        oLink.LinkedObjectType = "13";
                        break;
                    case "14":
                        oLink.LinkedObjectType = "14";
                        break;
                    case "15":
                        oLink.LinkedObjectType = "15";
                        break;
                    case "67":
                        oLink.LinkedObjectType = "67";
                        break;
                }
            }
            catch(Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
        private static void Consultar()
        {
            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Buscando documentos por favor espere.", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            string Table = null, DocSubType = null;
            DateTime DFom, DTo;
            string Query;
            try
            {
                SAPbouiCOM.Matrix Matrix0 = oForm.Items.Item("mtxDoc").Specific;

                SAPbouiCOM.ComboBox cTipoDoc = ((SAPbouiCOM.ComboBox)oForm.Items.Item("cTipoDoc").Specific);
                SAPbouiCOM.EditText etDNDesde = ((SAPbouiCOM.EditText)oForm.Items.Item("DNDesde").Specific);
                SAPbouiCOM.EditText etDNHasta = ((SAPbouiCOM.EditText)oForm.Items.Item("DNHasta").Specific);

                SAPbouiCOM.ComboBox cTFecha = ((SAPbouiCOM.ComboBox)oForm.Items.Item("cTFecha").Specific);
                SAPbouiCOM.EditText etfDesde = ((SAPbouiCOM.EditText)oForm.Items.Item("fDesde").Specific);
                SAPbouiCOM.EditText etfHasta = ((SAPbouiCOM.EditText)oForm.Items.Item("fHasta").Specific);

                if (string.IsNullOrEmpty(cTipoDoc.Value))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Debe seleccionar tipo de documento!", 1, "OK");
                }
                else if (!string.IsNullOrEmpty(cTFecha.Value) && (string.IsNullOrEmpty(etfDesde.Value) || string.IsNullOrEmpty(etfHasta.Value)))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Debe llenar fecha desde y fecha hasta!", 1, "OK");
                }
                else if (!string.IsNullOrEmpty(cTFecha.Value) && (string.IsNullOrEmpty(etfDesde.Value)))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Debe llenar fecha desde!", 1, "OK");
                }
                else if (!string.IsNullOrEmpty(cTFecha.Value) && ( string.IsNullOrEmpty(etfHasta.Value)))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Debe llenar fecha hasta!", 1, "OK");
                }
                else if ((!string.IsNullOrEmpty(etfDesde.Value) || !string.IsNullOrEmpty(etfDesde.Value)) && string.IsNullOrEmpty(cTFecha.Value))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Debe seleccionar tipo de fecha!", 1, "OK");
                }
                else
                {
                    Query = Properties.Settings.Default.ListDoc;
                    switch (cTipoDoc.Value)
                    {
                        case "13": //Factura deudores
                            Table = "OINV";
                            DocSubType = " AND T0.\"DocSubType\" = '--' ";
                            break;
                        case "13IB"://Boleta
                            Table = "OINV";
                            DocSubType = " AND T0.\"DocSubType\" = 'IB' ";
                            break;
                        case "13IE"://Factura exenta
                            Table = "OINV";
                            DocSubType = " AND T0.\"DocSubType\" = 'IE' ";
                            break;
                        case "13IX"://Factura de exportación
                            Table = "OINV";
                            DocSubType = " AND T0.\"DocSubType\" = 'IX' ";
                            break;
                        case "13ND"://Nota de debito
                            Table = "OINV";
                            DocSubType = " AND T0.\"DocSubType\" = 'DN' ";
                            break;
                        case "14"://Nota de crédito
                            Table = "ORIN";
                            DocSubType = " ";
                            break;
                        case "15"://Entrega
                            Table = "ODLN";
                            DocSubType = " ";
                            break;
                        case "67"://Transferenci de stock
                            Table = "OWTR";
                            DocSubType = " ";
                            break;
                    }
                    Query = Query.Replace("TABLE", Table);
                    Query = Query.Replace("DocSubType", DocSubType);

                    if (!string.IsNullOrEmpty(cTFecha.Value))
                    {
                        DFom = DateTime.ParseExact(etfDesde.Value, "yyyyMMdd", CultureInfo.InvariantCulture);
                        DTo = DateTime.ParseExact(etfHasta.Value, "yyyyMMdd", CultureInfo.InvariantCulture);
                        Query = Query + " AND " + cTFecha.Value + "  BETWEEN  '" + DFom.ToString("yyyyMMdd") + "' AND '" + DTo.ToString("yyyyMMdd") + "' ";
                    }

                    if (!string.IsNullOrEmpty(etDNDesde.Value) && !string.IsNullOrEmpty(etDNHasta.Value))
                    {
                        Query = Query + " AND T0.\"DocNum\" BETWEEN " + etDNDesde.Value + " AND " + etDNHasta.Value;
                    }

                    SAPbouiCOM.DataTable Dt = oForm.DataSources.DataTables.Item("LtDoc");
                    Dt.ExecuteQuery(Query);
                    Matrix0.Clear();

                    Matrix0.Columns.Item("ID").DataBind.Bind("LtDoc", "DocEntry"); //DocEntry
                    Matrix0.Columns.Item("CardCode").DataBind.Bind("LtDoc", "CardCode"); //CardCode
                    Matrix0.Columns.Item("RUT").DataBind.Bind("LtDoc", "RUT"); //RUT
                    Matrix0.Columns.Item("RzSocial").DataBind.Bind("LtDoc", "CardName"); //CardName
                    Matrix0.Columns.Item("FeDoc").DataBind.Bind("LtDoc", "TaxDate"); //TaxDate
                    Matrix0.Columns.Item("Monto").DataBind.Bind("LtDoc", "DocTotal"); //DocTotal
                    Matrix0.Columns.Item("Indicador").DataBind.Bind("LtDoc", "Indicator"); //Indicator 
                    Matrix0.Columns.Item("Folio").DataBind.Bind("LtDoc", "Folio"); //FolioNum
                    Matrix0.Columns.Item("Mensaje").DataBind.Bind("LtDoc", "Mensaje"); //Mensaje
                    Matrix0.Columns.Item("ObjType").DataBind.Bind("LtDoc", "ObjType"); //ObjType
                    Matrix0.LoadFromDataSource();
                    if (Dt.Rows.Count > 1)
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("documentos encontrado exitosamente.", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    }
                    else
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No existe documentos con los datos ingresados.", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    }
                }
            }
            catch (Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error Button0_ClickAfter :" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
    
        private static void Emitir()
        {
            int DocEntry, ObjectType, CantSelec = 0;
            string Indicator;
            SAPbouiCOM.Matrix mtxDoc = oForm.Items.Item("mtxDoc").Specific;
            try
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Enviando Documentos ", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                for (int i=1;i<= mtxDoc.RowCount; i++)
                {
                    if (mtxDoc.IsRowSelected(i))
                    {
                        ++CantSelec;
                        DocEntry = Convert.ToInt32(((SAPbouiCOM.EditText)mtxDoc.Columns.Item("ID").Cells.Item(i).Specific).String);
                        Indicator = Convert.ToString(((SAPbouiCOM.EditText)mtxDoc.Columns.Item("Indicador").Cells.Item(i).Specific).String);
                        ObjectType = Convert.ToInt32(((SAPbouiCOM.EditText)mtxDoc.Columns.Item("ObjType").Cells.Item(i).Specific).String);
                        var result = Comunes.GeneraDTE.ConstruirDTE(DocEntry, Indicator, ObjectType, 0);
                        if (result.Success)
                        {
                            oForm.DataSources.DataTables.Item("LtDoc").SetValue("Folio", i - 1, Convert.ToString(result.folio));
                            oForm.DataSources.DataTables.Item("LtDoc").SetValue("Mensaje", i - 1, "Exito");
                        }
                        else
                        {
                            oForm.DataSources.DataTables.Item("LtDoc").SetValue("Mensaje", i-1, result.Mensaje);
                        }
                    }                    
                }
                mtxDoc.LoadFromDataSource();
                if (CantSelec > 0)
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Documentos enviados al SII!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Sebe seleccionar un documento!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    Conexion_SBO.m_SBO_Appl.MessageBox("Sebe seleccionar un documento!", 1, "OK");
                }
                
            }
            catch (Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
    }
}
