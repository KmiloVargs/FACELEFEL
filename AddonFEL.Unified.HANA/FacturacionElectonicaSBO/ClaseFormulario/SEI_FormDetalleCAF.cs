using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System;
using System.Xml;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Windows.Forms;
using RestSharp;
using Newtonsoft.Json;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    class SEI_FormDetalleCAF
    {
        public static ResultMessage result = new ResultMessage();
        SAPbouiCOM.Form oForm = null;

        public SEI_FormDetalleCAF(int _TipoDte)
        {
            CargarXML();
            oForm = Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_DFOL");
            cargarGrilla(oForm, _TipoDte);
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
                xml = xml + "Formularios\\" + "FormDetalleCAF.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_DFOL").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormDetalleCAF.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        private RootObjectCAFDetalles traerDetallesCAF(int _TipoDte)
        {
            ResultMessage result = new ResultMessage();
            String url = "empresas/{0}/folios";
            IRestResponse responseGetPDF = null;
            RootObjectCAFDetalles oRootObject = null;
            result.Success = false;

            try
            {
                var client = new RestClient();
                var request = new RestRequest(String.Format(SEI_FormAmbienteFebos.urlFebosCompleta + url, SEI_FormAmbienteFebos.rutEmpresa), Method.GET);

                request.RequestFormat = DataFormat.Json;
                request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                request.AddHeader("tipoCAF", "1");
                request.AddHeader("tipoDTE", _TipoDte.ToString());

                responseGetPDF = client.Execute(request);

                if (responseGetPDF.StatusDescription.Equals("OK"))
                {
                    // oRootObject = JsonConvert.DeserializeObject<RootObjectCAF>(responseGetPDF.Content);
                    oRootObject = JsonConvert.DeserializeObject<RootObjectCAFDetalles>(responseGetPDF.Content);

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
                    oRootObject = new RootObjectCAFDetalles();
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

        private void cargarGrilla(SAPbouiCOM.Form oForm, int _TipoDte)
        {
            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Cargando....", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            RootObjectCAFDetalles oRootObject = traerDetallesCAF(_TipoDte);
            SAPbouiCOM.Grid oGrid = null;

            try
            {
                oGrid = oForm.Items.Item("Item_0").Specific;
                var dataTable = oForm.DataSources.DataTables.Add("DtData");

                dataTable.Columns.Add("Tipo DTE", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Folios Totales", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Folios Usados", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Folios Libres", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Folios Rechazados", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Folios Anulados", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Primer Folio", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Ultimo Folio", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Ultimo Usado", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Columns.Add("Fecha Vencimiento", SAPbouiCOM.BoFieldsType.ft_Date);
                dataTable.Columns.Add("Dias para Vencimiento", SAPbouiCOM.BoFieldsType.ft_AlphaNumeric);
                dataTable.Rows.Clear();

                if (oRootObject != null && oRootObject.mensaje.Equals("OK"))
                {
                    for (int i = 0; i < oRootObject.cafsDetalle.Count; i++)
                    {
                        dataTable.Rows.Add();

                        dataTable.SetValue("Tipo DTE", i, oRootObject.cafsDetalle[i].tipoDTE);
                        dataTable.SetValue("Folios Totales", i, oRootObject.cafsDetalle[i].totalFolios);
                        dataTable.SetValue("Folios Usados", i, oRootObject.cafsDetalle[i].usados);
                        dataTable.SetValue("Folios Libres", i, oRootObject.cafsDetalle[i].libres);
                        dataTable.SetValue("Folios Rechazados", i, oRootObject.cafsDetalle[i].rechazados);
                        dataTable.SetValue("Folios Anulados", i, oRootObject.cafsDetalle[i].anulados);
                        dataTable.SetValue("Primer Folio", i, oRootObject.cafsDetalle[i].primerFolio);
                        dataTable.SetValue("Ultimo Folio", i, oRootObject.cafsDetalle[i].ultimoFolio);
                        dataTable.SetValue("Ultimo Usado", i, oRootObject.cafsDetalle[i].ultimoUsado);
                        dataTable.SetValue("Fecha Vencimiento", i, oRootObject.cafsDetalle[i].fechaVencimiento);
                        dataTable.SetValue("Dias para Vencimiento", i, oRootObject.cafsDetalle[i].vencimientoDias);

                    }

                    oGrid.DataTable = dataTable;
                    oGrid.Columns.Item(0).Editable = false;
                    oGrid.Columns.Item(1).Editable = false;
                    oGrid.Columns.Item(2).Editable = false;
                    oGrid.Columns.Item(3).Editable = false;
                    oGrid.Columns.Item(4).Editable = false;
                    oGrid.Columns.Item(5).Editable = false;
                    oGrid.Columns.Item(6).Editable = false;
                    oGrid.Columns.Item(7).Editable = false;
                    oGrid.Columns.Item(8).Editable = false;
                    oGrid.Columns.Item(9).Editable = false;
                    oGrid.Columns.Item(10).Editable = false;
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Datos Obtenidos", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText(oRootObject.mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }


            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("SEI_FormDetalleCAF > " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

    }
}
