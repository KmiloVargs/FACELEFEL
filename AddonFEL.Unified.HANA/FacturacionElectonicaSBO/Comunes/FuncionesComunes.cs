using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Services;
using System.Xml;
using FacturacionElectonicaSBO.ClaseFormulario;
using FacturacionElectonicaSBO.Comunes;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectronicaSBO.Utilidades;
using Newtonsoft.Json;
using RestSharp;

namespace FacturacionElectonicaSBO.Comunes
{
    /// <summary>
    /// Clase que contiene un conjunto de funcionalidad compartidad por todas las clases de la aplicacion.
    /// </summary>
    public class FuncionesComunes
    {
        #region Atributos
        public static int customPanel = 999;

        private String linea_dte;

        public String Linea_dte
        {
            get { return linea_dte; }
            set { linea_dte = value; }
        }

        private String linea_libro;

        public String Linea_libro
        {
            get { return linea_libro; }
            set { linea_libro = value; }
        }
        #endregion

        #region Metodos
        /// <summary>
        /// Metodo para liberar objetos COM de memoria
        /// </summary>
        /// <param name="objeto">Objeto que se desea liberar de memoria</param> n 
        public static void LiberarObjetoGenerico(Object objeto)
        {
            try
            {
                if (objeto != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(objeto);//Desacoplamos el objeto de la aplicacion
                    GC.Collect();
                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "FucionesComunes.cs -> LiberarObjetoGenerico: " + ex.Message);//Mensaje de errors
            }
        }

        public static void CrearCFL(SAPbouiCOM.Form oForm, String query, String NameDBSource, String NameCampoTexto, String UniqueIdItems, String CFLParameters)
        {
            SAPbobsCOM.Recordset oRecorset = null;
            SAPbouiCOM.EditText oEditText = null;
            SAPbouiCOM.ChooseFromListCollection oCFLs = null;
            SAPbouiCOM.ChooseFromList oCFL = null;
            SAPbouiCOM.ChooseFromListCreationParams oCFLCreationParams = null;
            SAPbouiCOM.Conditions oCons = null;

            try
            {

                oRecorset = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oRecorset.DoQuery(query);

                oForm.DataSources.UserDataSources.Add(NameDBSource, SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 30);

                //Agregando campo de texto en el formulario
                //oItem = oForm.Items.Add(NameCampoTexto, SAPbouiCOM.BoFormItemTypes.it_EDIT);
                //oItem = oForm.Items.Item(UniqueIdItems);
                //oItem.LinkTo = "5"; 
                oEditText = ((SAPbouiCOM.EditText)(oForm.Items.Item(UniqueIdItems).Specific));
                oEditText.DataBind.SetBound(true, "", NameDBSource);

                //Agregando ChooseFromList al campo de texto ArticuloDesde
                oCFLs = oForm.ChooseFromLists;
                oCFLCreationParams = ((SAPbouiCOM.ChooseFromListCreationParams)(Conexion_SBO.m_SBO_Appl.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams)));
                oCFLCreationParams.MultiSelection = false;
                oCFLCreationParams.ObjectType = "111";
                oCFLCreationParams.UniqueID = CFLParameters;
                oCFL = oCFLs.Add(oCFLCreationParams);

                oCons = new SAPbouiCOM.Conditions();
                //Dar condiciones al ChooseFromList Articulos Desde
                //oCons = oCFL.GetConditions();
                if (!oRecorset.EoF)
                {
                    for (int i = 0; i <= oRecorset.RecordCount - 1; i++)
                    {
                        SAPbouiCOM.Condition oCon = oCons.Add();
                        oCon.Alias = "Code";
                        oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCon.CondVal = oRecorset.Fields.Item(0).Value.ToString();
                        oRecorset.MoveNext();
                        if (!oRecorset.EoF)
                        {
                            oCon.Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                        }
                    }
                }

                oCFL.SetConditions(oCons);

                //Asignamos el ChoosefromList al campo de texto Articulo Desde
                oEditText.ChooseFromListUID = CFLParameters;
            }
            catch (Exception)
            {

                throw;
            }

        }

        public void generalineadocumento(StringBuilder doc_fe, String NameElement, String DescpElement, int tipo, int nspacio = 0)
        {
            String nameElmet_modf;
            String spacio = "";
            try
            {
                if (tipo == 0)
                {
                    linea_dte = linea_dte + DescpElement + spacio.PadLeft(nspacio);
                    linea_libro = linea_libro + DescpElement + Convert.ToChar(9);
                }
                else if (tipo == 1)
                {
                    Linea_dte = Linea_dte + "========== " + NameElement.ToUpper() + Convert.ToChar(13) + Convert.ToChar(10);
                    linea_libro = linea_libro + DescpElement + Convert.ToChar(13);
                }
                else if (tipo == 2)
                {
                    nameElmet_modf = NameElement.PadRight(49) + ":";
                    Linea_dte = Linea_dte + nameElmet_modf + " " + DescpElement + Convert.ToChar(13) + Convert.ToChar(10);
                    linea_libro = linea_libro + DescpElement + Convert.ToChar(13);
                }
                else if (tipo == 3)
                {
                    Linea_dte = Linea_dte + DescpElement.ToUpper() + Convert.ToChar(13) + Convert.ToChar(10);
                    linea_libro = linea_libro + DescpElement + Convert.ToChar(13);
                }
                else if (tipo == 4)
                {
                    linea_dte = linea_dte + DescpElement + Convert.ToChar(13) + Convert.ToChar(10);
                    linea_libro = linea_libro + DescpElement + Convert.ToChar(13);
                }


            }
            catch (Exception e)
            {
                Comunes.Msj_Appl.Errores(14, e.Message);

            }

        }

        public ResultMessage VisualizarPDF(String _febosID, int _tipoImpresion, int BPLId = 0)
        {
            LogArchivo.ReporteLog("", _febosID + " -- " + "VisualizarPDF(String _febosID= " + _febosID + ", int _tipoImpresion= " + _tipoImpresion + ")");
            ResultMessage result = new ResultMessage();
            String url = "documentos/" + _febosID;
            IRestResponse responseGetPDF = null;
            RootObjectGetXML oRootObject = null;
            result.Success = false;

            try
            {
                var clientGetPDF = new RestClient();
                var requestGetPDF = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.GET);

                requestGetPDF.RequestFormat = DataFormat.Json;

                requestGetPDF.AddHeader("imagen", "si");
                requestGetPDF.AddHeader("tipoImagen", "0");

                if (SEI_FormAmbienteFebos.MultiRut && BPLId != 0)
                {
                    var sucursal = SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == BPLId);
                    requestGetPDF.AddHeader("token", sucursal.TokenF3);
                    requestGetPDF.AddHeader("empresa", sucursal.Rut);
                }
                else
                {
                    requestGetPDF.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                    requestGetPDF.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                }

                responseGetPDF = clientGetPDF.Execute(requestGetPDF);
                LogArchivo.ReporteLog("", _febosID + " -- " + "Se realiza request,  token= " + SEI_FormAmbienteFebos.tokenFebos + ", empresa=" + SEI_FormAmbienteFebos.rutEmpresa + ", imagen=si, tipoImagen= 0");

                if (responseGetPDF.StatusDescription != null && responseGetPDF.StatusDescription.Equals("OK"))
                {
                    oRootObject = JsonConvert.DeserializeObject<RootObjectGetXML>(responseGetPDF.Content);
                    LogArchivo.ReporteLog("", _febosID + " -- " + "Se conecta a Febos, responseGetPDF.StatusDescription= " + responseGetPDF.StatusDescription);

                    //Al obtener PDF se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        result.url = oRootObject.imagenLink;
                        result.Mensaje = oRootObject.mensaje;
                        LogArchivo.ReporteLog("", _febosID + " -- " + "Url= " + result.url + ", Mensaje =" + result.Mensaje);
                        result.Success = true;

                        if (_tipoImpresion == 1)
                        {
                            requestGetPDF = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.GET);
                            requestGetPDF.RequestFormat = DataFormat.Json;
                            if (SEI_FormAmbienteFebos.MultiRut && BPLId != 0)
                            {
                                var sucursal = SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == BPLId);
                                requestGetPDF.AddHeader("token", sucursal.TokenF3);
                                requestGetPDF.AddHeader("empresa", sucursal.Rut);
                            }
                            else
                            {
                                requestGetPDF.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                                requestGetPDF.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                            }
                            requestGetPDF.AddHeader("imagen", "si");
                            requestGetPDF.AddHeader("tipoImagen", "2");

                            responseGetPDF = clientGetPDF.Execute(requestGetPDF);

                            if (responseGetPDF.StatusDescription.Equals("OK"))
                            {
                                if (oRootObject.codigo == 10)
                                {
                                    oRootObject = JsonConvert.DeserializeObject<RootObjectGetXML>(responseGetPDF.Content);
                                    result.url2 = oRootObject.imagenLink;
                                    LogArchivo.ReporteLog("", _febosID + " -- " + "Url2= " + result.url2);

                                }
                            }
                        }
                    }
                    else
                    {
                        result.Mensaje = "Error al obtener PDF: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId + ".";
                        LogArchivo.ReporteLog("", _febosID + " -- " + "Error al obtener PDF: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId + ".");
                        result.Success = false;
                    }
                }
                else
                {
                    result.Mensaje = "Error al conectarse para obtener PDF, ResponseStatus: " + responseGetPDF.ResponseStatus + " - Error Exception: " + responseGetPDF.ErrorException;
                    LogArchivo.ReporteLog("", _febosID + " -- " + "Error al conectarse para obtener PDF, ResponseStatus: " + responseGetPDF.ResponseStatus + " - Error Exception: " + responseGetPDF.ErrorException);
                    result.Success = false;
                }

                return result;
            }
            catch (Exception e)
            {
                result.Mensaje = "Error al obtener PDF: " + e.Message;
                LogArchivo.ReporteLog("", _febosID + " -- " + "CATCH: Error al obtener PDF: " + e.Message);
                result.Success = false;
                return result;
            }
        }

        public static ResultMessage TrazaDocumento(String _febosID, SAPbobsCOM.Documents oDoc = null, SAPbobsCOM.StockTransfer oSt = null, int idSucursal = 0)
        {
            ResultMessage result = new ResultMessage();
            IRestResponse response = null;
            String url = "documentos/";
            traerDocumentos oRootObject = null;
            int errCode = 0;
            string errMsg = string.Empty;

            try
            {
                var client = new RestClient();
                var request = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.GET);

                request.RequestFormat = DataFormat.Json;

                if (SEI_FormAmbienteFebos.MultiRut && idSucursal != 0)
                {
                    var sucursal = SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == idSucursal);
                    request.AddHeader("token", sucursal.TokenF3);
                    request.AddHeader("empresa", sucursal.Rut);
                    request.AddHeader("filtros", String.Format("rutEmisor:{0}|febosId:{1}", sucursal.Rut, _febosID));
                }
                else
                {
                    request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                    request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                    request.AddHeader("filtros", String.Format("rutEmisor:{0}|febosId:{1}", SEI_FormAmbienteFebos.rutEmpresa, _febosID));
                }

                request.AddHeader("campos", "folio,estadoSii");
                request.AddHeader("pagina", "1");
                request.AddHeader("itemsPorPagina", "1");

                response = client.Execute(request);

                if (response.StatusDescription != null && response.StatusDescription.Equals("OK"))
                {
                    oRootObject = JsonConvert.DeserializeObject<traerDocumentos>(response.Content);

                    //Al tener exito se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        result.Mensaje = "Estado documento: " + EstadoSII(oRootObject.documentos[0].estadoSii);
                        result.Success = true;

                        if (oDoc != null)
                        {
                            oDoc.UserFields.Fields.Item("U_SEI_ESTDOC").Value = oRootObject.documentos[0].estadoSii.ToString();
                            errCode = oDoc.Update();
                        }
                        else if (oSt != null)
                        {
                            oSt.UserFields.Fields.Item("U_SEI_ESTDOC").Value = oRootObject.documentos[0].estadoSii.ToString();
                            errCode = oSt.Update();
                        }

                        if (errCode != 0)
                        {
                            Conexion_SBO.m_oCompany.GetLastError(out errCode, out errMsg);
                            result.Mensaje = result.Mensaje + " , Error al cambiar campo estado SII: " + errMsg;
                        }

                        Conexion_SBO.m_SBO_Appl.ActivateMenuItem("1304");
                    }
                    else
                    {
                        result.Mensaje = "Error al obtener Traza: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId + ".";
                        result.Success = false;
                    }
                }
                else
                {
                    result.Mensaje = "Error al conectarse para obtener Traza, ResponseStatus: " + response.ResponseStatus + " - Error Exception: " + response.ErrorException;
                    result.Success = false;
                }

                return result;
            }
            catch (Exception e)
            {
                result.Mensaje = result.Mensaje + " - Error: " + e.Message;
                return result;
            }

        }


         public ResultMessage enviodte(
            String lineadte,
            String tipodocumento,
            int tipoImpresion,
            int DocEntry,
            int movil = 0,
            String pref = "AF",
            String IndTraslado = "0",
            String IndFolio = "",
            int idSucursal = 0)
        {
            ResultMessage result = new ResultMessage();
            result.Success = false;

            try
            {
                LogArchivo.ReporteLog("", DocEntry + " -- FACELE: Enviando DTE");

                // 1️⃣ Config FACELE
                string faceleUrl = SEI_FormAmbienteFebos.urlFacele;
                string faceleUser = SEI_FormAmbienteFebos.userFacele;
                string facelePass = SEI_FormAmbienteFebos.passFacele;

                var client = new RestClient(faceleUrl);
                var request = new RestRequest(Method.POST);

                request.AddHeader("Content-Type", "application/xml");

                // 2️⃣ Basic Auth
                string auth = Convert.ToBase64String(
                    Encoding.UTF8.GetBytes($"{faceleUser}:{facelePass}")
                );
                request.AddHeader("Authorization", $"Basic {auth}");

                // 3️⃣ XML directo (FACELE espera XML, NO base64)
                request.AddParameter("application/xml", lineadte, ParameterType.RequestBody);

                IRestResponse response = client.Execute(request);

                LogArchivo.ReporteLog("", DocEntry + " -- FACELE HTTP: " + response.StatusCode);
                LogArchivo.ReporteLog("", DocEntry + " -- FACELE Respuesta: " + response.Content);

                // 4️⃣ Validación HTTP
                if (response.StatusCode != HttpStatusCode.OK)
                {
                    result.Success = false;
                    result.Mensaje = $"Error HTTP FACELE: {(int)response.StatusCode} - {response.StatusDescription}";
                    return result;
                }

                // 5️⃣ Parseo BÁSICO (luego lo afinamos con XML real)
                try
                {
                    XmlDocument xml = new XmlDocument();
                    xml.LoadXml(response.Content);

                    string estado = xml.SelectSingleNode("//Estado")?.InnerText;
                    string trackId = xml.SelectSingleNode("//TrackId")?.InnerText;
                    string folio = xml.SelectSingleNode("//Folio")?.InnerText;
                    string glosa = xml.SelectSingleNode("//Glosa")?.InnerText;

                    LogArchivo.ReporteLog("", DocEntry + $" -- FACELE Estado: {estado}, TrackId: {trackId}, Folio: {folio}");

                    if (estado != null && estado.ToUpper().Contains("ACEPT"))
                    {
                        result.Success = true;
                        result.Mensaje = glosa ?? "Documento aceptado por FACELE";
                        result.folio = folio;
                        result.idSeguimiento = trackId;
                    }
                    else
                    {
                        result.Success = false;
                        result.Mensaje = "FACELE rechazó documento: " + (glosa ?? response.Content);
                    }
                }
                catch (Exception exParse)
                {
                    result.Success = false;
                    result.Mensaje = "No se pudo parsear respuesta FACELE: " + response.Content;
                    LogArchivo.ReporteLog("", DocEntry + " -- Error parseando XML FACELE: " + exParse.Message);
                }


                return result;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.Mensaje = "Error FACELE al enviar documento: " + ex.Message;
                LogArchivo.ReporteLog("", DocEntry + " -- Error FACELE: " + ex.Message);
                return result;
            }
        }


        public static Boolean ValidaRut(string rut)
        {

            try
            {
                rut = rut.Replace(".", "").ToUpper();
                Regex expresion = new Regex("^([0-9]+-[0-9K])$");
                string dv = rut.Substring(rut.Length - 1, 1);
                if (!expresion.IsMatch(rut))
                {
                    return false;
                }
                char[] charCorte = { '-' };
                string[] rutTemp = rut.Split(charCorte);
                if (dv != Digito(int.Parse(rutTemp[0])))
                {
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                // Comunes.Msj_Appl.Errores(14, "VerificarEstatusFolio->" + ex.Message);
                return false;
            }
        }

        public static string Digito(int rut)
        {
            int suma = 0;
            int multiplicador = 1;
            while (rut != 0)
            {
                multiplicador++;
                if (multiplicador == 8)
                    multiplicador = 2;
                suma += (rut % 10) * multiplicador;
                rut = rut / 10;
            }
            suma = 11 - (suma % 11);
            if (suma == 11)
            {
                return "0";
            }
            else if (suma == 10)
            {
                return "K";
            }
            else
            {
                return suma.ToString();
            }
        }

        public static void BorrarCombo(String FormUID, String ItemUID)
        {
            SAPbouiCOM.Form oForm = null;
            SAPbouiCOM.ComboBox oCombobox = null;
            try
            {
                oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);
                oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item(ItemUID).Specific;

                for (int i = oCombobox.ValidValues.Count - 1; i >= 0; i--)
                {
                    oCombobox.ValidValues.Remove(i, SAPbouiCOM.BoSearchKey.psk_Index);
                }

            }
            catch (Exception ex)
            {
                Comunes.Msj_Appl.Errores(14, ex.Message);
            }
        }

        public static Boolean ValidadSerie(String Serie)
        {
            SAPbobsCOM.Recordset oRec = null;
            String query = "";
            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                query = "Select SeriesName From NNM1 Where Series = '" + Serie.Trim() + "' and Remark = 'FEL'";
                oRec.DoQuery(query);

                if (!oRec.EoF)
                {
                    return true;
                }
                else
                {
                    return false;
                }

            }
            catch (Exception ex)
            {
                Comunes.Msj_Appl.Errores(14, ex.Message);
                return false;
            }
        }

        public static void VerificarEstatusFolio(int folioSig, int folioHasta, String docentry, String grupo)
        {
            SAPbobsCOM.GeneralService oGeneralService = null;
            SAPbobsCOM.GeneralData oGeneralData = null;
            SAPbobsCOM.GeneralDataParams oGeneralParams = null;
            String query = "";
            SAPbobsCOM.Recordset oRc = null;
            try
            {
                if (folioSig == folioHasta)
                {
                    query = "Select U_SEI_FSGT, U_SEI_GRPO, U_SEI_FPRF, DocEntry From [@SEI_SEFE] Where U_SEI_GRPO = '" + grupo + "'";
                    oRc = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    oRc.DoQuery(query);
                    while (!oRc.EoF)
                    {
                        oGeneralService = Conexion_SBO.m_oCompany.GetCompanyService().GetGeneralService("SEI_SEFE");
                        oGeneralData = ((SAPbobsCOM.GeneralData)(oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)));
                        oGeneralParams = ((SAPbobsCOM.GeneralDataParams)(oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)));
                        oGeneralParams.SetProperty("DocEntry", oRc.Fields.Item(3).Value.ToString().Trim());
                        oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                        oGeneralData.SetProperty("U_SEI_STTS", "0");
                        oGeneralService.Update(oGeneralData);

                        oRc.MoveNext();
                    }
                }
            }
            catch (Exception ex)
            {
                Comunes.Msj_Appl.Errores(14, "VerificarEstatusFolio->" + ex.Message);
            }

        }

        public static void FormDuplicado()
        {
            SAPbouiCOM.Form oForm = null;
            SAPbouiCOM.ComboBox oCombobox = null;
            ArrayList formatosvalidos = new ArrayList();
            int panelvl;
            try
            {
                formatosvalidos.AddRange(new string[] { "133", "179", "140", "141", "181", "65306", "65303", "65302", "940" });
                oForm = Conexion_SBO.m_SBO_Appl.Forms.ActiveForm;
                if (formatosvalidos.Contains(oForm.Type.ToString()))
                {
                    oForm.Freeze(true);
                    panelvl = oForm.PaneLevel;
                    oForm.PaneLevel = FuncionesComunes.customPanel;
                    oCombobox = (SAPbouiCOM.ComboBox)oForm.Items.Item("SEI_IMPR").Specific;
                    oCombobox.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);
                    oForm.PaneLevel = panelvl;

                    SAPbouiCOM.Folder oFolder = (SAPbouiCOM.Folder)oForm.Items.Item("fd_fc").Specific;
                    oFolder.Select();

                    SAPbouiCOM.EditText oEditText = (SAPbouiCOM.EditText)oForm.Items.Item("SEI_FEID").Specific;
                    oEditText.Value = "";
                    oEditText.String = "";

                    oFolder = (SAPbouiCOM.Folder)oForm.Items.Item("112").Specific;
                    oFolder.Select();

                    oForm.Freeze(false);
                }

            }
            catch (Exception ex)
            {
                Comunes.Msj_Appl.Errores(14, "FormDuplicado->" + ex.Message);
                oForm.Freeze(false);
            }
        }

        public void obtenerPDF(String url, String rutaPDF, String rutapdfDescarga)
        {
            Uri URI = new Uri(url);
            UriBuilder uri = new UriBuilder(URI);

            try
            {
                System.Diagnostics.Process.Start(url);
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.MessageBox("Error al obtener PDF: " + e.Message, 1);
            }

        }

        public void descargaPDF(String url, String rutaPDF, String rutapdfDescarga)
        {

            Uri URI = new Uri(url);
            UriBuilder uri = new UriBuilder(URI);

            try
            {
                if (!Directory.Exists(rutapdfDescarga))
                {
                    Directory.CreateDirectory(rutapdfDescarga);
                }

                using (WebClient webClient = new WebClient())
                {
                    webClient.DownloadFile(URI, rutaPDF);
                }

                Process process = new Process();
                ProcessStartInfo startInfo = new ProcessStartInfo();
                process.StartInfo = startInfo;

                startInfo.FileName = @rutaPDF;
                process.Start();

            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.MessageBox("Error al descargar PDF: " + e.Message, 1);
            }

        }

        public int detectarCompany() {

            return 1;
        }

        //public static string getEmpresaId(String token, String uid, String adm, String rut)
        //{
        //    String empresaId = "";
        //    int i = 0;
        //    try
        //    {
        //        Users.UsersService oUs = new Users.UsersService();
        //        Users.listEmpresasResponseResponse resplist = new Users.listEmpresasResponseResponse();

        //        resplist = oUs.listEmpresas(token, uid, adm);
        //        if (resplist.error == 0)
        //        {
        //            i = 0;
        //            while (i < resplist.data.Length)
        //            {
        //                if (resplist.data[i].field[0].Equals(rut))
        //                {
        //                    empresaId = resplist.data[i].id;
        //                    return empresaId;
        //                }
        //                i++;
        //            }
        //        }
        //    }
        //    catch
        //    {
        //    }

        //    return empresaId;
        //}

        public static string tipoRazon(String idRazon) {
            String razon = "";

            if (!idRazon.Equals(""))
            {
                if (idRazon.Equals("1"))
                    razon = "Anula documento de referencia";
                if (idRazon.Equals("2"))
                    razon = "Corrige texto documento de refencia";
                if (idRazon.Equals("3"))
                    razon = "Corrige montos";
            }
            else
            {
                razon = "";
            }
            return razon;
        }

        public ResultMessage validaCamposEmisor(int idMb = 0)
        {
            ResultMessage result = new ResultMessage();
            SAPbobsCOM.Recordset oRec = null;
            result.Success = true;

            try
            {
                //Se declaran variables que se van a validar.
                String RutEmisor = String.Empty;
                String CodActiviEcono = String.Empty;
                String GiroEmisor = String.Empty;
                String OficinaSII = String.Empty;
                //Query para traer datos desde OADM
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                String query = "";
                if (SEI_FormAmbienteFebos.MultiRut == false)
                {
                    query = @"Select ""TaxIdNum"", ""U_SEI_ACTEO"", ""U_SEI_GREM"", ""U_SEI_OFISII"" FROM OADM";
                }
                else
                {
                    query = @"Select ""TaxIdNum"", ""U_SEI_ACTEO"", ""U_SEI_GREM"", ""U_SEI_OFISII"" FROM OBPL WHERE ""BPLId"" = " + idMb.ToString();
                }

                oRec.DoQuery(query);

                if (!oRec.EoF)
                {
                    RutEmisor = oRec.Fields.Item(0).Value.ToString();
                    CodActiviEcono = oRec.Fields.Item(1).Value.ToString();
                    GiroEmisor = oRec.Fields.Item(2).Value.ToString();
                    OficinaSII = oRec.Fields.Item(3).Value.ToString();
                }

                if (RutEmisor.Equals(""))
                {
                    result.Mensaje = "-Rut emisor incorrecto en Detalles Sociedad (TaxIdNum).";
                    result.Success = false;
                }
                if (CodActiviEcono.Equals(""))
                {
                    result.Mensaje = result.Mensaje + "\n" + "-Codigo de actividad economica incorrecto en Detalles Sociedad (U_SEI_ACTEO).";
                    result.Success = false;
                }
                if (GiroEmisor.Equals(""))
                {
                    result.Mensaje = result.Mensaje + "\n" + "-Giro emisor incorrecto en Detalles Sociedad (U_SEI_GREM).";
                    result.Success = false;
                }
                if (OficinaSII.Equals(""))
                {
                    result.Mensaje = result.Mensaje + "\n" + "-Oficina SII incorrecto en Detalles Sociedad (U_SEI_OFISII).";
                    result.Success = false;
                }

                return result;
            }
            catch (Exception e)
            {
                result.Mensaje = e.Message;
                result.Success = false;
                return result;
            }
            finally
            {
                FuncionesComunes.LiberarObjetoGenerico(oRec);
            }
        }

        public static Boolean validarCamposDocumentos(int DocEntry)
        {

            try
            {

                return true;
            }
            catch (Exception ex)
            {
                Comunes.Msj_Appl.Errores(14, ex.Message);
            }

            return true;
        }

        public static ResultMessage VerificarLog(String _IdSeguimiento)
        {
            ResultMessage result = new ResultMessage();
            String url = "logs/" + _IdSeguimiento;
            IRestResponse response = null;
            RootLog oRootObject = null;
            RootMensaje oRootMensaje = null;
            result.Success = false;
            String mensajeFinal = String.Empty;
            String Errores = String.Empty;

            try
            {
                var client = new RestClient();
                var request = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.GET);

                request.RequestFormat = DataFormat.Json;
                request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);

                response = client.Execute(request);

                if (response.StatusDescription.Equals("OK"))
                {
                    oRootObject = JsonConvert.DeserializeObject<RootLog>(response.Content);

                    //Al obtener PDF se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        foreach (logs log in oRootObject.logs)
                        {
                            if (log.tipo.Equals("ERROR"))
                            {

                                if (log.mensaje.Contains("shared.FebosException:"))
                                {
                                    string msge = log.mensaje.Substring(log.mensaje.IndexOf("{"));
                                    msge = msge.Substring(0, msge.LastIndexOf("}") + 1);

                                    oRootMensaje = JsonConvert.DeserializeObject<RootMensaje>(msge);

                                    for (int i = 0; i < oRootMensaje.response.Errores.Count; i++)
                                    {
                                        Errores = "- " + Errores + oRootMensaje.response.Errores[i];
                                    }

                                    if (!String.IsNullOrEmpty(Errores))
                                    {
                                        Errores = " Errores: " + Errores;
                                    }

                                    result.Mensaje = "Codigo: " + oRootMensaje.response.codigo + ", Mensaje: " + oRootMensaje.response.mensaje + Errores;
                                }
                                else
                                {
                                    oRootMensaje = JsonConvert.DeserializeObject<RootMensaje>(log.mensaje);

                                    for (int i = 0; i < oRootMensaje.response.Errores.Count; i++)
                                    {
                                        Errores = "- " + Errores + oRootMensaje.response.Errores[i];
                                    }

                                    if (!String.IsNullOrEmpty(Errores))
                                    {
                                        Errores = " Errores: " + Errores;
                                    }

                                    result.Mensaje = "Codigo: " + oRootMensaje.response.codigo + ", Mensaje: " + oRootMensaje.response.mensaje + Errores;
                                }

                                break;
                            }
                        }
                    }
                    else
                    {
                        result.Mensaje = "Error al obtener Log: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId + ".";
                        result.Success = false;
                    }
                }
                else
                {
                    result.Mensaje = "Error al conectarse para obtener Log, Status Description:" + response.StatusDescription + ", Content:" + (String.IsNullOrEmpty(response.Content) ? "Empty" : response.Content);
                    result.Success = false;
                }

                return result;
            }
            catch (Exception e)
            {
                result.Mensaje = "Error al verificar Log: " + e.Message;
                result.Success = false;
                return result;
            }

        }

        public static void CrearTicketFebos(String _FebosId = "", String _SeguimientoId = "", String _Correo = "", String _Error = "", String _Mensaje = "", int BPLId = 0)
        {
            ResultMessage result = new ResultMessage();
            String url = "tickets/";
            IRestResponse response = null;
            ticket oRootObject = null;
            result.Success = false;
            String mensajeFinal = String.Empty;
            String Errores = String.Empty;

            try
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Enviado Ticket, espere por favor...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                var client = new RestClient();
                var request = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.POST);

                request.RequestFormat = DataFormat.Json;
                if (SEI_FormAmbienteFebos.MultiRut && BPLId != 0)
                {
                    var sucursal = SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == BPLId);
                    request.AddHeader("token", sucursal.TokenF3);
                    request.AddHeader("empresa", sucursal.Rut);
                }
                else
                {
                    request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                    request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                }

                SEI_RequestTickets sei_tickets = new SEI_RequestTickets();
                sei_tickets.febosId = _FebosId;
                sei_tickets.seguimientoId = _SeguimientoId;
                sei_tickets.correo = _Correo;
                sei_tickets.url = "https://api.febos.cl/produccion/documentos";
                sei_tickets.error = _Error;
                sei_tickets.mensaje = _Mensaje;

                request.AddParameter("application/json", JsonConvert.SerializeObject(sei_tickets), ParameterType.RequestBody);

                response = client.Execute(request);

                if (response.StatusDescription.Equals("OK"))
                {
                    oRootObject = JsonConvert.DeserializeObject<ticket>(response.Content);

                    //Al tener exito se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        result.Mensaje = "Se ha creado el Ticket numero: " + oRootObject.numeroTicket;
                    }
                    else
                    {
                        result.Mensaje = "Error al crear ticket: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo;
                    }
                }
                else
                {
                    result.Mensaje = "Error al conectarse para crear ticket, Status Description:" + response.StatusDescription + ", Content:" + (String.IsNullOrEmpty(response.Content) ? "Empty" : response.Content);
                }

                Conexion_SBO.m_SBO_Appl.MessageBox(result.Mensaje, 1);
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.MessageBox("Error al crear ticket: " + e.Message, 1);
            }

        }

        public static String EstadoSII(int valor)
        {
            try
            {
                String estadoSII = String.Empty;

                switch (valor)
                {
                    case 1:
                        estadoSII = "Pendiente de envío al SII.";
                        break;
                    case 2:
                        estadoSII = "Enviado al SII.";
                        break;
                    case 3:
                        estadoSII = "Error al enviar.";
                        break;
                    case 4:
                        estadoSII = "Aceptado por el SII.";
                        break;
                    case 5:
                        estadoSII = "Aceptado con reparos por el SII.";
                        break;
                    case 6:
                        estadoSII = "Rechazado por el SII.";
                        break;
                    case 7:
                        estadoSII = "Pendiente de consulta en el SII.";
                        break;
                    case 8:
                        estadoSII = "Error al consultar en el SII.";
                        break;
                    case 9:
                        estadoSII = "Ensobrado.";
                        break;
                    default:
                        estadoSII = "Default";
                        break;
                }

                return estadoSII;
            }
            catch (Exception e)
            {
                return "Error al convertir codigo de SII : " + e.Message;
            }
        }

        public static bool IsValidEmail(string email)
        {
            try
            {
                if (String.IsNullOrEmpty(email))
                {
                    return true;
                }

                var addr = new System.Net.Mail.MailAddress(email);
                return addr.Address == email;
            }
            catch
            {
                return false;
            }
        }


        public ResultMessage ActualizarFolio(ResultMessage result, int _objtype, int DocEntry, String Indicator)
        {
            ResultMessage resultado = new ResultMessage();

            try
            {
                String query = "";
                String query2 = "";
                String query3 = "";
                SAPbobsCOM.Recordset oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                SAPbobsCOM.Documents documents;
                SAPbobsCOM.StockTransfer documentST;


                if (_objtype == 13)
                {
                    query = "UPDATE OINV SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'Y', \"LPgFolioN\" = " + Int32.Parse(result.folio) + "  WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select OINV.\"TransId\" from OINV Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"Printed\" = 'Y' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 14)
                {
                    query = "UPDATE ORIN SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "' , \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select ORIN.\"TransId\" from ORIN Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 15)
                {
                    query = "UPDATE ODLN SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select ODLN.\"TransId\" from ODLN Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 16)
                {
                    query = "UPDATE ORDN SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select ORDN.\"TransId\" from ORDN Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oReturns);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 18)
                {
                    query = "UPDATE OPCH SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select OPCH.\"TransId\" from OPCH Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 21)
                {
                    query = "UPDATE ORPD SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select ORPD.\"TransId\" from ORPD Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else if (_objtype == 67)
                {
                    query = "UPDATE OWTR SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'N' WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select OWTR.\"TransId\" from OWTR Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "' WHERE \"TransId\" =";
                    documentST = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
                    documentST.GetByKey(DocEntry);
                    documentST.FolioNumber = Int32.Parse(result.folio);
                    documentST.Update();
                }
                else if (_objtype == 203)
                {
                    query = "UPDATE ODPI SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"U_SEI_FEBOSID\" = '" + result.FebosId + "', \"Printed\" = 'Y', \"LPgFolioN\" = " + Int32.Parse(result.folio) + "  WHERE \"DocEntry\" =" + DocEntry;
                    query2 = "Select ODPI.\"TransId\" from ODPI Where \"DocEntry\" =" + DocEntry + " and \"TransId\" IS NOT NULL ";
                    query3 = "UPDATE OJDT SET \"FolioNum\" = " + Int32.Parse(result.folio) + ", \"FolioPref\" = '" + Indicator + "', \"Printed\" = 'Y' WHERE \"TransId\" =";
                    documents = Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDownPayments);
                    documents.GetByKey(DocEntry);
                    documents.FolioNumber = Int32.Parse(result.folio);
                    documents.Update();
                }
                else
                {
                    resultado.Success = false;
                    resultado.Mensaje = "No se pudo asignar el folio: " + result.folio + ", debido que no se encontro coincidencia para el objtype: " + _objtype;
                    return resultado;
                }

                //1-Actualizar Folio documento.
                LogArchivo.ReporteLog("", DocEntry + "--" + "Query para documento: " + query);
                oRec.DoQuery(query);




                //2-Validar si tiene query de asiento
                if (!String.IsNullOrEmpty(query2))
                {
                    //3-Ejecutar query para traer TransID
                    LogArchivo.ReporteLog("", DocEntry + "--" + "Query para traer asiento: " + query2);
                    oRec.DoQuery(query2);

                    if (!oRec.EoF)
                    {
                        //4-Actualizar asiento
                        LogArchivo.ReporteLog("", DocEntry + "--" + "Query para actualizar asiento: " + query3 + oRec.Fields.Item(0).Value.ToString());
                        String NumeroAsiento = oRec.Fields.Item(0).Value.ToString();

                        oRec.DoQuery(query3 + NumeroAsiento);


                        if (_objtype.Equals(13))
                        {
                            string QueryGlosa = "SELECT T0.\"Comments\" FROM OINV T0 WHERE T0.\"DocEntry\" = " + DocEntry;
                            oRec.DoQuery(QueryGlosa);
                            String Comments = oRec.Fields.Item(0).Value.ToString();

                            ActualizarAsiento(NumeroAsiento, @"F." + result.folio + @" " + Comments);

                            QueryGlosa = "UPDATE T0 SET T0.\"Memo\" = 'F." + result.folio + " " + Comments + "'  FROM OJDT T0 WHERE T0.\"TransId\"  = " + NumeroAsiento;
                            oRec.DoQuery(QueryGlosa);
                            String QueryComents = "UPDATE T0 SET T0.\"Comments\" = 'F." + result.folio + " " + Comments + "' , T0.\"JrnlMemo\" = 'F." + result.folio + " " + Comments + "' FROM OINV T0 WHERE T0.\"DocEntry\"  = " + DocEntry;
                            oRec.DoQuery(QueryComents);
                        }

                        resultado.Success = true;
                        resultado.Mensaje = "Documento enviado";
                        LogArchivo.ReporteLog("", DocEntry + "--" + "Documento enviado, asiento actualizado");

                    }
                    else
                    {
                        resultado.Success = true;
                        resultado.Mensaje = "Documento enviado";
                        LogArchivo.ReporteLog("", DocEntry + "--" + "Documento enviado, no tiene asiento");
                    }
                }
                else
                {
                    resultado.Success = true;
                    resultado.Mensaje = "Documento enviado";
                    LogArchivo.ReporteLog("", DocEntry + "--" + "Documento enviado, sin query de asiento.");
                }

                resultado.FebosId = result.FebosId;
                resultado.folio = result.folio;
                return resultado;
            }
            catch (Exception ex)
            {
                resultado.Success = false;
                resultado.Mensaje = "No se pudo asignar el folio: " + result.folio + ", debido a error: " + JsonConvert.SerializeObject(ex);
                LogArchivo.ReporteLog("", DocEntry + "--" + result.Mensaje);
                return resultado;
            }
        }


        public static void ActualizarAsiento(string TransId, string Glosa)
        {
            try
            {
                string QueryUDTAsi = @" UPDATE T0 SET T0.""LineMemo"" = '" + Glosa + @"' FROM JDT1 T0 WHERE T0.""TransId"" = " + TransId + @" ";
                SAPbobsCOM.Recordset recordset = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                recordset.DoQuery(QueryUDTAsi);
            }
            catch
            {

            }
        }

        public static void ReaAsignarFolioInternalID(ResultMessage result, SAPbobsCOM.Documents oDoc = null, SAPbobsCOM.StockTransfer oSt = null)
        {
            IRestResponse response = null;
            String url = "documentos/";
            traerDocumentos oRootObject = null;
            int errCode = 0;
            string errMsg = string.Empty;

            try
            {
                int respuesta = Conexion_SBO.m_SBO_Appl.MessageBox("Se ha detectado que el documento ya habia sido enviado, ¿Desea asignarlo a este documento en SAP?", 1, "SI", "NO", "");

                if (respuesta != 1)
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Accion cancelada por el usuario" + errMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    return;
                }

                var client = new RestClient();
                var request = new RestRequest(SEI_FormAmbienteFebos.urlFebosCompleta + url, Method.GET);

                request.RequestFormat = DataFormat.Json;

                if (SEI_FormAmbienteFebos.MultiRut && result.idSucursal != 0)
                {
                    var sucursal = SEI_FormAmbienteFebos.razonesSociales.Find(rs => rs.Id == result.idSucursal);
                    request.AddHeader("token", sucursal.TokenF3);
                    request.AddHeader("empresa", sucursal.Rut);
                }
                else
                {
                    request.AddHeader("token", SEI_FormAmbienteFebos.tokenFebos);
                    request.AddHeader("empresa", SEI_FormAmbienteFebos.rutEmpresa);
                }
                request.AddHeader("filtros", String.Format("rutEmisor:{0}|externalId:{1}|tipoDocumento:{2}", SEI_FormAmbienteFebos.rutEmpresa, result.idInterno, result.tipoDocumento));
                request.AddHeader("campos", "tipoDocumento,folio,rutReceptor,fechaCreacion,montoTotal");
                request.AddHeader("pagina", "1");
                request.AddHeader("itemsPorPagina", "1");

                response = client.Execute(request);

                if (response.StatusDescription != null && response.StatusDescription.Equals("OK"))
                {
                    oRootObject = JsonConvert.DeserializeObject<traerDocumentos>(response.Content);

                    //Al tener exito se obtiene el codigo 10 en el response.
                    if (oRootObject.codigo == 10)
                    {
                        if (oRootObject.documentos.Count < 1)
                        {
                            Conexion_SBO.m_SBO_Appl.MessageBox("No se encontraron documentos para el tipo de documento: "+ result.tipoDocumento + " - Internal ID: " + result.idInterno, 1);
                            return;
                        }

                        respuesta = Conexion_SBO.m_SBO_Appl.MessageBox("Se ha encontrado el siguiente documento, por favor verifique que los datos coincidan y confirme la modificacion: " 
                            + "\n" + "Folio: " + oRootObject.documentos[0].folio
                            + "\n" + "Tipo Documento: " + oRootObject.documentos[0].tipoDocumento
                            + "\n" + "Rut Receptor: " + oRootObject.documentos[0].rutReceptor
                            + "\n" + "Monto Total: " + oRootObject.documentos[0].montoTotal
                            + "\n" + "Fecha Creacion Febos: " + oRootObject.documentos[0].fechaCreacion
                            + "\n" + "Estado en SII: " + EstadoSII(oRootObject.documentos[0].estadoSii)
                            + "\n" + "Febos ID: " + oRootObject.documentos[0].febosId
                            + "\n"
                            , 1, "SI", "NO", "");

                        if (respuesta != 1)
                        {
                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Accion cancelada por el usuario" + errMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            return;
                        }

                        if (oSt == null)
                        {
                            oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value = oRootObject.documentos[0].febosId;
                            oDoc.UserFields.Fields.Item("U_SEI_IMPR").Value = "1";
                            oDoc.FolioPrefixString = oRootObject.documentos[0].tipoDocumento.ToString();
                            oDoc.FolioNumber = oRootObject.documentos[0].folio;
                            oDoc.Printed = SAPbobsCOM.PrintStatusEnum.psYes;
                            errCode = oDoc.Update();
                        }
                        else
                        {
                            oSt.UserFields.Fields.Item("U_SEI_FEBOSID").Value = oRootObject.documentos[0].febosId;
                            oSt.UserFields.Fields.Item("U_SEI_IMPR").Value = "1";
                            oSt.FolioPrefixString = oRootObject.documentos[0].tipoDocumento.ToString();
                            oSt.FolioNumber = oRootObject.documentos[0].folio;
                            errCode = oSt.Update();
                        }

                        if (errCode != 0)
                        {
                            Conexion_SBO.m_oCompany.GetLastError(out errCode, out errMsg);                         
                            Conexion_SBO.m_SBO_Appl.MessageBox("Error al reasignar el folio:" + oRootObject.documentos[0].folio + " al documento, Error encontrado: " + errMsg, 1);
                        }
                        else
                        {
                            Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Accion realizada satisfactoriamente" + errMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            Conexion_SBO.m_SBO_Appl.ActivateMenuItem("1304");
                        }
                    }
                    else
                    {
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al validar documento existente: " + oRootObject.mensaje + ", Codigo: " + oRootObject.codigo + ", Id Seguimiento: " + oRootObject.seguimientoId, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    }
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al conectarse para validar documento existente: " + response.ResponseStatus + " - Error Exception: " + response.ErrorException, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al validar documento existente: " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }
        #endregion
    }
}