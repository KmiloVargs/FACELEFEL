using System;
using System.Xml;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Windows.Forms;
using RestSharp;
using Newtonsoft.Json;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    class SEI_FormVerificarFolios
    {
        public static ResultMessage result = new ResultMessage();
        SAPbouiCOM.Form oForm = null;

        public SEI_FormVerificarFolios(String FormUID)
        {
            CargarXML();
            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
            cargarGrilla(oForm);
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
                xml = xml + "Formularios\\" + "FormVerificarFolios.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_VFOL").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormVerificarFolios.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        private RootObjectCAF traerDatos()
        {
            ResultMessage result = new ResultMessage();
            String url = "empresas/{0}/caf";
            IRestResponse responseGetPDF = null;
            RootObjectCAF oRootObject = null;
            result.Success = false;

            try
            {
                if (String.IsNullOrEmpty(SEI_FormAmbienteFebos.rutEmpresa))
                {
                    oRootObject = JsonConvert.DeserializeObject<RootObjectCAF>(@"{ ""mensaje"":""Se Debe completar Rut Empresa en Detalles de Sociedad (OADM).""}");
                    return oRootObject;
                }
                if (String.IsNullOrEmpty(SEI_FormAmbienteFebos.tokenFebos))
                {
                    oRootObject = JsonConvert.DeserializeObject<RootObjectCAF>(@"{ ""mensaje"":""Se Debe completar Token Febos.""}");
                    return oRootObject;
                }

                var client = new RestClient();
                var request = new RestRequest(String.Format(SEI_FormAmbienteFebos.urlFebosCompleta + url, SEI_FormAmbienteFebos.rutEmpresa), Method.GET);

                request.RequestFormat = DataFormat.Json;
                request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);

                responseGetPDF = client.Execute(request);

                if (responseGetPDF.StatusDescription.Equals("OK"))
                {
                    // oRootObject = JsonConvert.DeserializeObject<RootObjectCAF>(responseGetPDF.Content);
                    oRootObject = JsonConvert.DeserializeObject<RootObjectCAF>(responseGetPDF.Content);

                    //Al obtener respuesta correcta se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        oRootObject.mensaje = "OK";
                    }
                    else
                    {
                        oRootObject.mensaje = "Error al obtener CAF: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId + ".";
                    }
                }
                else
                {
                    oRootObject = new RootObjectCAF();
                    oRootObject.mensaje = "Error al conectarse para obtener CAF, Status Description:" + responseGetPDF.StatusDescription + ", Content:" + (String.IsNullOrEmpty(responseGetPDF.Content) ? "Empty" : responseGetPDF.Content);
                }

                return oRootObject;
            }
            catch (Exception e)
            {
                oRootObject.mensaje = "Error al listar Caf: " + e.Message;
                return oRootObject;
            }

        }

        private void cargarGrilla(SAPbouiCOM.Form oForm)
        {
            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Cargando....", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            RootObjectCAF oRootObject = traerDatos();
            SAPbouiCOM.Grid oGrid = null;
            
            try
            {
                if (oRootObject.mensaje.Equals("OK"))
                {
                    if (oRootObject.cafs == null)
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("No se encontraron folios cargados. Response: " + oRootObject.mensaje, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }
                    else
                    {
                        oGrid = oForm.Items.Item("Item_0").Specific;
                        var dataTable = oForm.DataSources.DataTables.Add("DtData");

                        dataTable.Columns.Add("Indicador", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                        dataTable.Columns.Add("Tipo DTE", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                        dataTable.Columns.Add("Folios Totales", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                        dataTable.Columns.Add("Folios Usados", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                        dataTable.Columns.Add("Folios Libres", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                        dataTable.Rows.Clear();

                        for (int i = 0; i < oRootObject.cafs.Count; i++)
                        {
                            dataTable.Rows.Add();
                            dataTable.SetValue("Indicador", i, oRootObject.cafs[i].tipoDTE);
                            dataTable.SetValue("Tipo DTE", i, resolverDocumento(oRootObject.cafs[i].tipoDTE));
                            dataTable.SetValue("Folios Totales", i, oRootObject.cafs[i].foliosTotales);
                            dataTable.SetValue("Folios Usados", i, oRootObject.cafs[i].foliosUsados);
                            dataTable.SetValue("Folios Libres", i, oRootObject.cafs[i].foliosLibres);
                        }

                        oGrid.DataTable = dataTable;
                        oGrid.Columns.Item(0).Editable = false;
                        oGrid.Columns.Item(1).Editable = false;
                        oGrid.Columns.Item(2).Editable = false;
                        oGrid.Columns.Item(3).Editable = false;
                        oGrid.Columns.Item(4).Editable = false;

                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Datos Obtenidos", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    }
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al consultar folios. Response: " + String.Format("\"{0}\"", oRootObject.mensaje), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }   
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private String resolverDocumento(int _tipo)
        {
            String Documento = String.Empty;

            switch (_tipo)
            {
                case 33:
                    Documento = "Factura Afecta Electronica";
                    break;
                case 34:
                    Documento = "Factura Exenta Electronica";
                    break;
                case 39:
                    Documento= "Boleta Electronica";
                    break;
                case 41:
                    Documento = "Boleta Exenta Electronica";
                    break;
                case 52:
                    Documento = "Guia de Despacho Electronica";
                    break;
                case 56:
                    Documento = "Nota de Debito Electronica";
                    break;
                case 61:
                    Documento = "Nota de Credito Electronica";
                    break;
                case 110:
                    Documento = "Factura de Exportación Electronica";
                    break;
                case 111:
                    Documento = "Nota de Debito de Exportación Electronica";
                    break;
                case 112:
                    Documento = "Nota de Credito de Exportación Electronica";
                    break;
                default:
                    Documento = "Documento";
                    break;
            }

            return Documento;
        }

        public static void m_SBO_Appl_ItemEvent(String FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;
            SAPbouiCOM.Grid oGrid = null;

            try
            {
                if (pVal.BeforeAction)
                {

                }
                else
                {
                    

                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK && pVal.ItemUID == "Item_0" &&  pVal.ColUID == "Indicador")
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);

                        if (pVal.Row >= 0)
                        {
                            oGrid = oForm.Items.Item("Item_0").Specific;
                            var datatable = oGrid.DataTable;
                            //Conexion_SBO.m_SBO_Appl.StatusBar.SetText(, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            SEI_FormDetalleCAF oformDetalleCaf = new SEI_FormDetalleCAF(int.Parse(datatable.GetValue("Indicador", pVal.Row)));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("m_SBO_Appl_ItemEvent() > SEI_FormVerificarFolios.cs " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                
            }
        }

    }
}
