using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;
using System.Data;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using FacturacionElectonicaSBO.Conexiones;
using System.Globalization;
using System.Collections;
using FacturacionElectonicaSBO.ClaseFormulario;
using FacturacionElectronicaSBO.Utilidades;
using FacturacionElectonicaSBO.ServiceFaceleReference;
using Newtonsoft.Json;

namespace FacturacionElectonicaSBO.Comunes
{
    public class GeneraDTE
    {
        public static StringBuilder doc_fe;
        public static String linea_dte;

        public static ResultMessage ConstruirDTE(int cod_documento, String tipodocumento, int objectType, int movil)
        {
            LogArchivo.ReporteLog("", cod_documento + " -- " + " ConstruirDTE(int cod_documento= "+ cod_documento + ", String tipodocumento= "+ tipodocumento + ", int objectType= "+ objectType + ", int movil= "+ movil + ")");

            ResultMessage rslt = new ResultMessage();
            FuncionesComunes oFC = null;

            SAPbobsCOM.Recordset oRec = null;

            String query = "";
            String querySql = "";
            String query_header = "";
            String query_emisor = "";
            String query_receptor = "";
            String query_transporte = "";
            String query_totales = "";
            String query_moneda = "";
            String query_detalle = "";
            String query_ref = "";
            String query_personalizados = "";

            String febosID = "";
            String cardcode = "";
            String PaytoCode = "";
            String ShiptoCode = "";
            Double desctotal_d = 0.00;
            String docSubType = String.Empty;
            int sucursal_id = 0;
            int groupnum = 0;
            int errCode = -1;
            String errMsg = "";
            Boolean isHana = Conexion_SBO.m_oCompany.DbServerType.Equals(SAPbobsCOM.BoDataServerTypes.dst_HANADB);
            ArrayList referenciasNCND = new ArrayList();
            String indicadorReferencia = String.Empty;
            String indicadorTraslado = String.Empty;
            String indicadorFolio = String.Empty;
            
            try
            {
                SAPbobsCOM.Documents oDoc = null;
                SAPbobsCOM.StockTransfer oSt = null;

                switch (objectType)
                {
                    case 13: //Invoices
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                        break;
                    case 14: //CreditMemo
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                        break;
                    case 15: //Delivery
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                        break;
                    case 16: //Returns
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oReturns);
                        break;
                    case 18: //Purchase Invoice / Debit Note
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseInvoices);
                        break;
                    case 19: //Purchase Credit Note
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseCreditNotes);
                        break;
                    case 21: //Purchase Credit Note
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oPurchaseReturns);
                        break;
                    case 67: //StockTransfer
                        oSt = (SAPbobsCOM.StockTransfer)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);
                        break;
                    case 203: //Down Payments
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDownPayments);
                        break;
                }

                if (!objectType.Equals(67))
                {
                    oDoc.GetByKey(cod_documento);
                    febosID = oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value;

                }
                else
                {
                    oSt.GetByKey(cod_documento);
                    febosID = oSt.UserFields.Fields.Item("U_SEI_FEBOSID").Value;
                }

                oFC = new FuncionesComunes();
                doc_fe = new StringBuilder();
                oFC.generalineadocumento(doc_fe, "", "XXX INICIO DOCUMENTO", 3);

                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                //Obtener la Consulta para el encabezado
                query = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 1)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 1";             
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion General", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                LogArchivo.ReporteLog("", cod_documento + " -- Encabezado " + query);
                oRec.DoQuery(query);

                //Recupero el contenido del objeto devuelto en BD
                if (!oRec.EoF)
                {
                    febosID = oRec.Fields.Item(0).Value.ToString();// oRec.Fields.Item(0).Value.ToString();
                    cardcode = oRec.Fields.Item(1).Value.ToString();//reader[1].ToString();
                    groupnum = Int32.Parse(oRec.Fields.Item(2).Value.ToString());//Int32.Parse(reader[2].ToString());
                    PaytoCode = oRec.Fields.Item(3).Value.ToString();//reader[3].ToString();
                    ShiptoCode = oRec.Fields.Item(4).Value.ToString();//reader[4].ToString();
                    desctotal_d = Double.Parse(oRec.Fields.Item(5).Value.ToString());// Double.Parse(reader[5].ToString());
                    docSubType = oRec.Fields.Item(7).Value.ToString();//reader[7].ToString();
                    //sucursal_id = int.Parse(oRec.Fields.Item(8).Value.ToString());//reader[7].ToString();

                    if (febosID == null || febosID.Equals(""))
                    {
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "AREA IDENTIFICACION DEL DOCUMENTO", "", 1);
                        #region Identificacion del documento

                        //Obtener la Consulta para el encabezado
                        query_header = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 2)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 2";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion del Encabezado", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Identificacion del documento " + query_header);
                        oRec.DoQuery(query_header);

                        //Recupero el contenido del objeto devuelto en BD
                        if (!oRec.EoF)
                        {
                            //Documento tributario - Factura
                            String ind = tipodocumento.Equals("10") || tipodocumento.Equals("11") || tipodocumento.Equals("12") || tipodocumento.Equals("13") || tipodocumento.Equals("14") || tipodocumento.Equals("16") ? "1" + tipodocumento : tipodocumento;
                            oFC.generalineadocumento(doc_fe, "Tipo Documento Tributario Electronico", ind.PadRight(3), 2);

                            //Folio del documento
                            oFC.generalineadocumento(doc_fe, "Folio Documento", oRec.Fields.Item(1).Value.ToString(), 2);
                            indicadorFolio = oRec.Fields.Item(1).Value.ToString();
                            //Fecha de emision
                            oFC.generalineadocumento(doc_fe, "Fecha de Emision", oRec.Fields.Item(2).Value.ToString(), 2);

                            //Indicador de No Rebaja
                            oFC.generalineadocumento(doc_fe, "Indicador de No Rebaja", oRec.Fields.Item(3).Value.ToString(), 2);

                            //Tipo de despacho
                            oFC.generalineadocumento(doc_fe, "Tipo de despacho", oRec.Fields.Item(4).Value.ToString(), 2);

                            //Indicador de traslado
                            oFC.generalineadocumento(doc_fe, "Indicador de traslado", oRec.Fields.Item(5).Value.ToString(), 2);
                            indicadorTraslado = oRec.Fields.Item(5).Value.ToString();

                            //Tipo Impresión
                            oFC.generalineadocumento(doc_fe, "Tipo Impresion", oRec.Fields.Item(6).Value.ToString(), 2);

                            //Indicador de Servicio
                            oFC.generalineadocumento(doc_fe, "Indicador de servicio", oRec.Fields.Item(7).Value.ToString(), 2);

                            //Indicador de Montos Brutos
                            oFC.generalineadocumento(doc_fe, "Indicador de Montos Brutos", oRec.Fields.Item(8).Value.ToString(), 2);

                            //Indicador de Montos Netos
                            oFC.generalineadocumento(doc_fe, "Indicador de Montos Netos", oRec.Fields.Item(9).Value.ToString(), 2);

                            //Forma de Pago
                            oFC.generalineadocumento(doc_fe, "Forma de Pago", oRec.Fields.Item(10).Value.ToString(), 2);

                            //Forma de Pago Exportación
                            oFC.generalineadocumento(doc_fe, "Forma de Pago Exportacion", oRec.Fields.Item(11).Value.ToString(), 2);

                            //Fecha de Cancelación
                            oFC.generalineadocumento(doc_fe, "Fecha de Cancelacion", oRec.Fields.Item(12).Value.ToString(), 2);

                            //Monto Cancelado
                            oFC.generalineadocumento(doc_fe, "Monto Cancelado", oRec.Fields.Item(13).Value.ToString(), 2);

                            //Saldo Insoluto
                            oFC.generalineadocumento(doc_fe, "Saldo Insoluto", oRec.Fields.Item(14).Value.ToString(), 2);


                            oFC.generalineadocumento(doc_fe, "Fecha Monto y Glosa", oRec.Fields.Item(15).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(16).Value.ToString().PadRight(18) +
                                                                                            oRec.Fields.Item(17).Value.ToString().PadRight(40), 2);  //Fecha Monto Y Glosa1
                            oFC.generalineadocumento(doc_fe, "Fecha Monto y Glosa", oRec.Fields.Item(18).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(19).Value.ToString().PadRight(18) +
                                                                                            oRec.Fields.Item(20).Value.ToString().PadRight(40), 2);  //Fecha Monto Y Glosa2
                            oFC.generalineadocumento(doc_fe, "Fecha Monto y Glosa", oRec.Fields.Item(21).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(22).Value.ToString().PadRight(18) +
                                                                                            oRec.Fields.Item(23).Value.ToString().PadRight(40), 2);  //Fecha Monto Y Glosa3
                            oFC.generalineadocumento(doc_fe, "Fecha Monto y Glosa", oRec.Fields.Item(24).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(25).Value.ToString().PadRight(18) +
                                                                                            oRec.Fields.Item(26).Value.ToString().PadRight(40), 2);  //Fecha Monto Y Glosa4

                            //Periodo Desde
                            oFC.generalineadocumento(doc_fe, "Periodo Desde", oRec.Fields.Item(27).Value.ToString(), 2);

                            //Periodo Hasta
                            oFC.generalineadocumento(doc_fe, "Periodo Hasta", oRec.Fields.Item(28).Value.ToString(), 2);

                            //Medio de Pago
                            oFC.generalineadocumento(doc_fe, "Medio de Pago", oRec.Fields.Item(29).Value.ToString(), 2);

                            //Tipo de Cuenta de Pago
                            oFC.generalineadocumento(doc_fe, "Tipo de Cuenta de Pago", oRec.Fields.Item(30).Value.ToString(), 2);

                            //Numero de Cuenta de Pago
                            oFC.generalineadocumento(doc_fe, "Numero de Cuenta de Pago", oRec.Fields.Item(31).Value.ToString(), 2);

                            //Banco de Pago
                            oFC.generalineadocumento(doc_fe, "Banco de Pago", oRec.Fields.Item(32).Value.ToString(), 2);

                            //Codigo Terminos de Pago
                            oFC.generalineadocumento(doc_fe, "Codigo Terminos de Pago", oRec.Fields.Item(33).Value.ToString(), 2);

                            //Glosa del Termino de Pago
                            oFC.generalineadocumento(doc_fe, "Glosa del Termino de Pago", oRec.Fields.Item(34).Value.ToString(), 2);

                            //Días del Termino de Pago
                            oFC.generalineadocumento(doc_fe, "Dias del Termino de Pago", oRec.Fields.Item(35).Value.ToString(), 2);

                            //Fecha de vencimiento
                            oFC.generalineadocumento(doc_fe, "Fecha de Vencimiento", oRec.Fields.Item(36).Value.ToString(), 2);
                        }

                        #endregion

                        #region Area emisor
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "AREA EMISOR", "", 1);

                        //Se captura los valores de la sociedad
                        query_emisor = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 3)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 3";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion del Emisor", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Area emisor " + query_emisor);                       
                        oRec.DoQuery(query_emisor);

                        if (!oRec.EoF)
                        {
                            if (SEI_FormAmbienteFebos.MultiRut == true && sucursal_id != 0)
                            {
                                var emisor = SEI_FormAmbienteFebos.razonesSociales.Find(r => r.Id == sucursal_id);
                                //Rut emisor
                                oFC.generalineadocumento(doc_fe, "Rut emisor", emisor.Rut, 2);

                                //Razon Social
                                oFC.generalineadocumento(doc_fe, "Razon Social Emisor", emisor.Nombre, 2);

                                //Giro emisor
                                oFC.generalineadocumento(doc_fe, "Giro Emisor", emisor.Giro, 2);

                                //Telefono emisor
                                oFC.generalineadocumento(doc_fe, "Telefono", emisor.Telefono, 2);

                                //Correo emisor
                                oFC.generalineadocumento(doc_fe, "Correo Emisor", emisor.EMail, 2);
                            }
                            else
                            {
                                //Rut emisor
                                oFC.generalineadocumento(doc_fe, "Rut emisor", oRec.Fields.Item(0).Value.ToString(), 2);

                                //Razon Social
                                oFC.generalineadocumento(doc_fe, "Razon Social Emisor", oRec.Fields.Item(1).Value.ToString(), 2);

                                //Giro emisor
                                oFC.generalineadocumento(doc_fe, "Giro Emisor", oRec.Fields.Item(2).Value.ToString(), 2);

                                //Telefono emisor
                                oFC.generalineadocumento(doc_fe, "Telefono", oRec.Fields.Item(3).Value.ToString(), 2);

                                //Correo emisor
                                oFC.generalineadocumento(doc_fe, "Correo Emisor", oRec.Fields.Item(4).Value.ToString(), 2);
                            }

                            //ACTECO
                            //acteco = Int32.Parse(System.Configuration.ConfigurationManager.AppSettings["ACTECO"]);
                            oFC.generalineadocumento(doc_fe, "ACTECO", oRec.Fields.Item(5).Value.ToString(), 2);

                            //Codigo Emisor Traslado Excepcional
                            oFC.generalineadocumento(doc_fe, "Codigo Emisor Traslado Excepcional", oRec.Fields.Item(6).Value.ToString(), 2);

                            //Folio Autorizacion
                            oFC.generalineadocumento(doc_fe, "Folio Autorizacion", oRec.Fields.Item(7).Value.ToString(), 2);

                            //Fecha Autorizacion
                            oFC.generalineadocumento(doc_fe, "Fecha Autorizacion", oRec.Fields.Item(8).Value.ToString(), 2);

                            //Dirección de Origen Emisor
                            oFC.generalineadocumento(doc_fe, "Direccion de origen emisor", oRec.Fields.Item(9).Value.ToString(), 2);

                            //Comuna de Origen Emisor
                            oFC.generalineadocumento(doc_fe, "Comuna de Origen Emisor", oRec.Fields.Item(10).Value.ToString(), 2);

                            //Ciudad de Origen Emisor
                            oFC.generalineadocumento(doc_fe, "Ciudad de Origen Emisor", oRec.Fields.Item(11).Value.ToString(), 2);

                            //Nombre Sucursal 
                            oFC.generalineadocumento(doc_fe, "Nombre Sucursal", oRec.Fields.Item(12).Value.ToString(), 2);

                            //Codigo Sucursal 
                            oFC.generalineadocumento(doc_fe, "Codigo Sucursal", oRec.Fields.Item(13).Value.ToString(), 2);

                            //Codigo Sucursal Adicional
                            oFC.generalineadocumento(doc_fe, "Codigo Adicional Sucursal", oRec.Fields.Item(14).Value.ToString(), 2);

                            //Codigo Vendedor
                            oFC.generalineadocumento(doc_fe, "Codigo Vendedor", oRec.Fields.Item(15).Value.ToString(), 2);

                            //Identificador Adicional del Emisor
                            oFC.generalineadocumento(doc_fe, "Identificador Adicional del Emisor", oRec.Fields.Item(16).Value.ToString(), 2);

                            //Rut Mandante 
                            oFC.generalineadocumento(doc_fe, "Rut Mandante", oRec.Fields.Item(17).Value.ToString(), 2);
                        }
                                
                        

                        #endregion

                        #region Area Receptor
                        //Titulo cabecera Receptor
                        oFC.generalineadocumento(doc_fe, "AREA RECEPTOR", "", 1);

                        //Se recupera los valores del socio de negocio a facturar
                        query_receptor = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 4)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 4";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion del Receptor", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Area Receptor " + query_receptor);                    
                        oRec.DoQuery(query_receptor);

                        if (!oRec.EoF)
                        {
                            if (FuncionesComunes.ValidaRut(oRec.Fields.Item(0).Value.ToString()))
                            {
                                //Rut Receptor
                                oFC.generalineadocumento(doc_fe, "Rut Receptor", oRec.Fields.Item(0).Value.ToString(), 2);
                            }
                            else
                            {
                                rslt.Mensaje = "\n" + "-El rut receptor ingresado no es valido: " + oRec.Fields.Item(0).Value.ToString();
                                rslt.Success = false;
                                return rslt;
                            }
                                               
                            //Codigo interno Receptor
                            oFC.generalineadocumento(doc_fe, "Codigo interno Receptor", oRec.Fields.Item(1).Value.ToString(), 2);

                            //Nombre o Razón Social Receptor
                            oFC.generalineadocumento(doc_fe, "Nombre o Razon Social Receptor", oRec.Fields.Item(2).Value.ToString(), 2);

                            //Numero Identificador Receptor Extranjero
                            oFC.generalineadocumento(doc_fe, "Numero Identificador Receptor Extranjero", oRec.Fields.Item(3).Value.ToString(), 2);

                            //Nacionalidad del Receptor Extranjero
                            oFC.generalineadocumento(doc_fe, "Nacionalidad del Receptor Extranjero", oRec.Fields.Item(4).Value.ToString(), 2);

                            //Identificador Adicional Receptor Extranjero
                            oFC.generalineadocumento(doc_fe, "Identificador Adicional Receptor Extranjero", oRec.Fields.Item(5).Value.ToString(), 2);

                            //Giro del negocio del Receptor
                            oFC.generalineadocumento(doc_fe, "Giro del negocio del receptor", oRec.Fields.Item(6).Value.ToString(), 2);

                            //Contacto
                            oFC.generalineadocumento(doc_fe, "Contacto", oRec.Fields.Item(7).Value.ToString(), 2);

                            //Correo Receptor
                            oFC.generalineadocumento(doc_fe, "Correo Receptor", oRec.Fields.Item(8).Value.ToString(), 2);

                            //Dirección Receptor
                            oFC.generalineadocumento(doc_fe, "Direccion Receptor", oRec.Fields.Item(9).Value.ToString(), 2);

                            //Comuna Receptor
                            oFC.generalineadocumento(doc_fe, "Comuna Receptor", oRec.Fields.Item(10).Value.ToString(), 2);

                            //Ciudad Receptor
                            oFC.generalineadocumento(doc_fe, "Ciudad Receptor", oRec.Fields.Item(11).Value.ToString(), 2);

                            //Dirección Postal Receptor
                            oFC.generalineadocumento(doc_fe, "Direccion Postal Receptor", oRec.Fields.Item(12).Value.ToString(), 2);

                            //Comuna Postal Receptor
                            oFC.generalineadocumento(doc_fe, "Comuna Postal Receptor", oRec.Fields.Item(13).Value.ToString(), 2);

                            //Ciudad Postal Receptor
                            oFC.generalineadocumento(doc_fe, "Ciudad Postal Receptor", oRec.Fields.Item(14).Value.ToString(), 2);

                            //Rut Solicitante de Factura
                            oFC.generalineadocumento(doc_fe, "Rut Solicitante de Factura", oRec.Fields.Item(15).Value.ToString(), 2);
                        }

                        //Se valida que el documento tenga Direccion, Comuna y Ciudad.
                        if (oRec.Fields.Item(9).Value.ToString().Equals("") || oRec.Fields.Item(10).Value.ToString().Equals("") || oRec.Fields.Item(11).Value.ToString().Equals(""))
                        {
                            rslt.Mensaje = "\n" + "-Se debe completar Direccion, Comuna y Ciudad.";
                            rslt.Success = false;
                            return rslt;
                        }

                        #endregion

                        #region Area Transportes
                        //Titulo cabecera
                        oFC.generalineadocumento(doc_fe, "AREA TRANSPORTE", "", 1);

                        //Se captura los valores de la sociedad
                        query_transporte = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 5)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 5";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion de Transporte", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Area Transportes " + query_transporte);
                        oRec.DoQuery(query_transporte);

                        if (!oRec.EoF)
                        {
                            //Patente
                            oFC.generalineadocumento(doc_fe, "Patente", oRec.Fields.Item(0).Value.ToString(), 2);

                            //Rut Transportista
                            if (String.IsNullOrEmpty(oRec.Fields.Item(1).Value.ToString()))
                            {
                                oFC.generalineadocumento(doc_fe, "Rut Transportista", oRec.Fields.Item(1).Value.ToString(), 2);
                            }
                            else
                            {
                                if (FuncionesComunes.ValidaRut(oRec.Fields.Item(1).Value.ToString()))
                                {
                                    oFC.generalineadocumento(doc_fe, "Rut Transportista", oRec.Fields.Item(1).Value.ToString(), 2);
                                }
                                else
                                {
                                    rslt.Mensaje = "\n" + "-El Rut Transportista ingresado no es valido: " + oRec.Fields.Item(1).Value.ToString();
                                    rslt.Success = false;
                                    return rslt;
                                }
                            }

                            //Rut Chofer
                            if (string.IsNullOrEmpty(oRec.Fields.Item(2).Value.ToString()))
                            {
                                oFC.generalineadocumento(doc_fe, "Rut Chofer", oRec.Fields.Item(2).Value.ToString(), 2);
                            }
                            else
                            {
                                if (FuncionesComunes.ValidaRut(oRec.Fields.Item(2).Value.ToString()))
                                {
                                    //Rut Chofer
                                    oFC.generalineadocumento(doc_fe, "Rut Chofer", oRec.Fields.Item(2).Value.ToString(), 2);
                                }
                                else
                                {
                                    rslt.Mensaje = "\n" + "-El Rut Chofer ingresado no es valido: " + oRec.Fields.Item(2).Value.ToString();
                                    rslt.Success = false;
                                    return rslt;
                                }
                            }
                                               
                            //Nombre Chofer
                            oFC.generalineadocumento(doc_fe, "Nombre Chofer", oRec.Fields.Item(3).Value.ToString(), 2);

                            //Si tiene Rut del Chofer, pero no Nombre del Chofer
                            if (!String.IsNullOrEmpty(oRec.Fields.Item(2).Value.ToString()) && String.IsNullOrEmpty(oRec.Fields.Item(3).Value.ToString()))
                            {
                                rslt.Mensaje = "\n" + "-Si se completa el rut del chofer, se debe completar tambien el nombre del chofer.";
                                rslt.Success = false;
                                return rslt;
                            }//Si no tiene Rut del Chofer, pero tiene nombre del Chofer.
                            else if(String.IsNullOrEmpty(oRec.Fields.Item(2).Value.ToString()) && !String.IsNullOrEmpty(oRec.Fields.Item(3).Value.ToString()))
                            {
                                rslt.Mensaje = "\n" + "-Si se completa el nombre del chofer, se debe completar tambien el rut del chofer.";
                                rslt.Success = false;
                                return rslt;
                            }

                            //Direccion Destino
                            oFC.generalineadocumento(doc_fe, "Direccion Destino", oRec.Fields.Item(4).Value.ToString(), 2);

                            //Comuna Destino
                            oFC.generalineadocumento(doc_fe, "Comuna Destino", oRec.Fields.Item(5).Value.ToString(), 2);

                            //Ciudad Destino
                            oFC.generalineadocumento(doc_fe, "Ciudad Destino", oRec.Fields.Item(6).Value.ToString(), 2);

                            //Modalidad De Ventas
                            oFC.generalineadocumento(doc_fe, "Modalidad De Ventas", oRec.Fields.Item(7).Value.ToString(), 2);

                            //Clausula de Venta Exportación
                            oFC.generalineadocumento(doc_fe, "Clausula de Venta Exportacion", oRec.Fields.Item(8).Value.ToString(), 2);

                            //Total Clausula de Venta Exportacion
                            oFC.generalineadocumento(doc_fe, "Total Clausula de Venta Exportacion", oRec.Fields.Item(9).Value.ToString(), 2);

                            //Via de Transporte
                            oFC.generalineadocumento(doc_fe, "Via de Transporte", oRec.Fields.Item(10).Value.ToString(), 2);

                            //Nombre del Medio de Transporte
                            oFC.generalineadocumento(doc_fe, "Nombre del Medio de Transporte", oRec.Fields.Item(11).Value.ToString(), 2);

                            //RUT Compañía de Transporte
                            oFC.generalineadocumento(doc_fe, "RUT Compania de Transporte", oRec.Fields.Item(12).Value.ToString(), 2);

                            //Nombre Compañía de Transporte
                            oFC.generalineadocumento(doc_fe, "Nombre Compania de Transporte", oRec.Fields.Item(13).Value.ToString(), 2);

                            //Identificacion Adicional Compañía de Transporte
                            oFC.generalineadocumento(doc_fe, "Identificacion Adicional Compania de Transporte", oRec.Fields.Item(14).Value.ToString(), 2);

                            //Booking
                            oFC.generalineadocumento(doc_fe, "Booking", oRec.Fields.Item(15).Value.ToString(), 2);

                            //Operador
                            oFC.generalineadocumento(doc_fe, "Operador", oRec.Fields.Item(16).Value.ToString(), 2);

                            //Puerto de Embarque
                            oFC.generalineadocumento(doc_fe, "Puerto de Embarque", oRec.Fields.Item(17).Value.ToString(), 2);

                            //Identificador Adicional Puerto de Embarque
                            oFC.generalineadocumento(doc_fe, "Identificador Adicional Puerto de Embarque", oRec.Fields.Item(18).Value.ToString(), 2);

                            //Puerto Desembarque
                            oFC.generalineadocumento(doc_fe, "Puerto Desembarque", oRec.Fields.Item(19).Value.ToString(), 2);

                            //Identificador Adicional Puerto de Desembarque
                            oFC.generalineadocumento(doc_fe, "Identificador Adicional Puerto de Desembarque", oRec.Fields.Item(20).Value.ToString(), 2);

                            //Tara
                            oFC.generalineadocumento(doc_fe, "Tara", oRec.Fields.Item(21).Value.ToString(), 2);

                            //Unidad de Medida Tara
                            oFC.generalineadocumento(doc_fe, "Unidad de Medida Tara", oRec.Fields.Item(22).Value.ToString(), 2);

                            //Total Peso Bruto
                            oFC.generalineadocumento(doc_fe, "Total Peso Bruto", oRec.Fields.Item(23).Value.ToString(), 2);

                            //Unidad de Peso Bruto
                            oFC.generalineadocumento(doc_fe, "Unidad de Peso Bruto", oRec.Fields.Item(24).Value.ToString(), 2);

                            //Total Peso Neto
                            oFC.generalineadocumento(doc_fe, "Total Peso Neto", oRec.Fields.Item(25).Value.ToString(), 2);

                            //Unidad de Peso Neto
                            oFC.generalineadocumento(doc_fe, "Unidad de Peso Neto", oRec.Fields.Item(26).Value.ToString(), 2);

                            //Total Items
                            oFC.generalineadocumento(doc_fe, "Total Items", oRec.Fields.Item(27).Value.ToString(), 2);

                            //Total Bultos
                            oFC.generalineadocumento(doc_fe, "Total Bultos", oRec.Fields.Item(28).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Informacion de Bultos", oRec.Fields.Item(29).Value.ToString().PadRight(3) +
                                                                                            oRec.Fields.Item(30).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(31).Value.ToString().PadRight(255) +
                                                                                            oRec.Fields.Item(32).Value.ToString().PadRight(25) +
                                                                                            oRec.Fields.Item(33).Value.ToString().PadRight(20) +
                                                                                            oRec.Fields.Item(34).Value.ToString().PadRight(70), 2);

                            oFC.generalineadocumento(doc_fe, "Informacion de Bultos", oRec.Fields.Item(35).Value.ToString().PadRight(3) +
                                                                                            oRec.Fields.Item(36).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(37).Value.ToString().PadRight(255) +
                                                                                            oRec.Fields.Item(38).Value.ToString().PadRight(25) +
                                                                                            oRec.Fields.Item(39).Value.ToString().PadRight(20) +
                                                                                            oRec.Fields.Item(40).Value.ToString().PadRight(70), 2);

                            oFC.generalineadocumento(doc_fe, "Informacion de Bultos", oRec.Fields.Item(41).Value.ToString().PadRight(3) +
                                                                                            oRec.Fields.Item(42).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(43).Value.ToString().PadRight(255) +
                                                                                            oRec.Fields.Item(44).Value.ToString().PadRight(25) +
                                                                                            oRec.Fields.Item(45).Value.ToString().PadRight(20) +
                                                                                            oRec.Fields.Item(46).Value.ToString().PadRight(70), 2);

                            oFC.generalineadocumento(doc_fe, "Informacion de Bultos", oRec.Fields.Item(47).Value.ToString().PadRight(3) +
                                                                                            oRec.Fields.Item(48).Value.ToString().PadRight(10) +
                                                                                            oRec.Fields.Item(49).Value.ToString().PadRight(255) +
                                                                                            oRec.Fields.Item(50).Value.ToString().PadRight(25) +
                                                                                            oRec.Fields.Item(51).Value.ToString().PadRight(20) +
                                                                                            oRec.Fields.Item(52).Value.ToString().PadRight(70), 2);

                            //Flete
                            oFC.generalineadocumento(doc_fe, "Flete", oRec.Fields.Item(53).Value.ToString(), 2);

                            //Seguro
                            oFC.generalineadocumento(doc_fe, "Seguro", oRec.Fields.Item(54).Value.ToString(), 2);

                            //Codigo Pais Receptor
                            oFC.generalineadocumento(doc_fe, "Codigo Pais Receptor", oRec.Fields.Item(55).Value.ToString(), 2);

                            //Codigo Pais Destino
                            oFC.generalineadocumento(doc_fe, "Codigo Pais Destino", oRec.Fields.Item(56).Value.ToString(), 2);
                        }
                            
                        
                        

                        #endregion

                        #region Area Totales
                        //Titulo cabecera
                        oFC.generalineadocumento(doc_fe, "AREA TOTALES", "", 1);

                        //Se captura los valores de la sociedad
                        query_totales = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 6)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 6";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion de Totales", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Area Totales " + query_totales);
                        oRec.DoQuery(query_totales);
      
                        String subtotalInformativo = "";
                                        
                        if (!oRec.EoF)
                        {
                            //Tipo Moneda Transacción
                            oFC.generalineadocumento(doc_fe, "Tipo Moneda Transaccion", oRec.Fields.Item(0).Value.ToString(), 2);

                            //Monto Neto 
                            oFC.generalineadocumento(doc_fe, "Monto Neto", oRec.Fields.Item(1).Value.ToString(), 2);

                            //Monto Exento
                            oFC.generalineadocumento(doc_fe, "Monto Exento", oRec.Fields.Item(2).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Monto Base Faenamiento de Carne", oRec.Fields.Item(3).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Monto Base de Margen de  Comercializacion", oRec.Fields.Item(4).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Tasa IVA", oRec.Fields.Item(5).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "IVA", oRec.Fields.Item(6).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Iva Propio", oRec.Fields.Item(7).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Iva terceros", oRec.Fields.Item(8).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(9).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(10).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(11).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(12).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(13).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(14).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(15).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(16).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(17).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(18).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(19).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(20).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(21).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(22).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(23).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            oFC.generalineadocumento(doc_fe, "Codigo Impuesto Adicional y Monto", oRec.Fields.Item(24).Value.ToString().PadRight(3) +
                                                                                                    oRec.Fields.Item(25).Value.ToString().PadRight(5) +
                                                                                                    oRec.Fields.Item(26).Value.ToString().PadRight(18)
                                                                                                    , 2);

                            //IVA no Retenido
                            oFC.generalineadocumento(doc_fe, "IVA no Retenido", oRec.Fields.Item(27).Value.ToString(), 2);

                            //Crédito Especial Emp. Constructoras  
                            oFC.generalineadocumento(doc_fe, "Credito Especial Emp. Constructoras", oRec.Fields.Item(28).Value.ToString(), 2);

                            //Garantía Deposito Envases  
                            oFC.generalineadocumento(doc_fe, "Garantia Deposito Envases", oRec.Fields.Item(29).Value.ToString(), 2);

                            //Valor Neto Comisiones  
                            oFC.generalineadocumento(doc_fe, "Valor Neto Comisiones", oRec.Fields.Item(30).Value.ToString(), 2);

                            //Valor Exento Comisiones
                            oFC.generalineadocumento(doc_fe, "Valor Exento Comisiones", oRec.Fields.Item(31).Value.ToString(), 2);

                            //IVA Comisiones
                            oFC.generalineadocumento(doc_fe, "IVA Comisiones", oRec.Fields.Item(32).Value.ToString(), 2);

                            //Monto Total  
                            oFC.generalineadocumento(doc_fe, "Monto Total", oRec.Fields.Item(33).Value.ToString(), 2);

                            //Monto No Facturable  
                            oFC.generalineadocumento(doc_fe, "Monto No Facturable", oRec.Fields.Item(34).Value.ToString(), 2);

                            //Monto Periodo
                            oFC.generalineadocumento(doc_fe, "Monto Periodo", oRec.Fields.Item(35).Value.ToString(), 2);

                            //Saldo Anterior"
                            oFC.generalineadocumento(doc_fe, "Saldo Anterior", oRec.Fields.Item(36).Value.ToString(), 2);

                            //Valor a Pagar  
                            oFC.generalineadocumento(doc_fe, "Valor a Pagar", oRec.Fields.Item(37).Value.ToString(), 2);

                            //SubtotalInformativo  
                            //subtotalInformativo = oRec.Fields.Item(38).Value.ToString();
                        }

                        #endregion

                        #region Otra Moneda
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "OTRA MONEDA", "", 1);

                        //Se captura los valores de la sociedad
                        query_moneda = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 7)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 7";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion de Monedas", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Otra Moneda " + query_moneda);
                        oRec.DoQuery(query_moneda);

                        if (!oRec.EoF)
                        {
                            //Tipo Moneda
                            oFC.generalineadocumento(doc_fe, "Tipo Moneda", oRec.Fields.Item(0).Value.ToString(), 2);

                            //Tipo Cambio
                            oFC.generalineadocumento(doc_fe, "Tipo Cambio", oRec.Fields.Item(1).Value.ToString(), 2);

                            //Monto Neto Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Monto Neto Otra Moneda", oRec.Fields.Item(2).Value.ToString(), 2);

                            //Monto Exento Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Monto Exento Otra Moneda", oRec.Fields.Item(3).Value.ToString(), 2);

                            //Monto Base Faenamiento de Carne Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Monto Base Faenamiento de Carne Otra Moneda", oRec.Fields.Item(4).Value.ToString(), 2);

                            //Monto Margen Comerc. Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Monto Margen Comerc. Otra Moneda", oRec.Fields.Item(5).Value.ToString(), 2);

                            //IVA Otra Moneda
                            oFC.generalineadocumento(doc_fe, "IVA Otra Moneda", oRec.Fields.Item(6).Value.ToString(), 2);

                            //Tipo Imp. Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Tipo Imp. Otra Moneda", oRec.Fields.Item(7).Value.ToString(), 2);

                            //Tasa Imp. Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Tasa Imp. Otra Moneda", oRec.Fields.Item(8).Value.ToString(), 2);

                            //Valor Imp. Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Valor Imp. Otra Moneda", oRec.Fields.Item(9).Value.ToString(), 2);

                            //IVA No Retenido Otra Moneda
                            oFC.generalineadocumento(doc_fe, "IVA No Retenido Otra Moneda", oRec.Fields.Item(10).Value.ToString(), 2);

                            //Monto Total Otra Moneda
                            oFC.generalineadocumento(doc_fe, "Monto Total Otra Moneda", oRec.Fields.Item(11).Value.ToString(), 2);
                        }
                        #endregion

                        #region Detalle del Documento

                        int cuentalinea = 0;
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "DETALLE DE PRODUCTOS Y SERVICIOS", "", 1);

                        //Se captura los detalles                       
                        query_detalle = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 8)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 8";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion de Líneas", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Detalle del Documento " + query_detalle);
                        oRec.DoQuery(query_detalle);

                        while (!oRec.EoF)
                        {
                            int init = 1;
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 0).Value.ToString().PadRight(1), 0); //Indicador Exención
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 1).Value.ToString().PadRight(3), 0); //Tipo Doc. Liquidación

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 2).Value.ToString().PadRight(10), 0); //Tipo Codigo (Mineras)
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 3).Value.ToString().PadRight(35), 0); //Codigo Item (Mineras)

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 4).Value.ToString().PadRight(10), 0); //Tipo Codigo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 5).Value.ToString().PadRight(35), 0); //Codigo Item

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 6).Value.ToString().PadRight(10), 0); //Tipo Codigo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 7).Value.ToString().PadRight(35), 0); //Codigo Item

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 8).Value.ToString().PadRight(2), 0); //Item Espectaculo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 9).Value.ToString().PadRight(10), 0); //RUT Mandante
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 10).Value.ToString().PadRight(6), 0); //Folio Ticket
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 11).Value.ToString().PadRight(10), 0); //Fecha Ticktet
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 12).Value.ToString().PadRight(80), 0); //Nombre Evento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 13).Value.ToString().PadRight(10), 0); //Tipo Ticket
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 14).Value.ToString().PadRight(5), 0); //Codigo Evento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 15).Value.ToString().PadRight(16), 0); //Fecha y Hora Evento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 16).Value.ToString().PadRight(80), 0); //Lugar del Evento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 17).Value.ToString().PadRight(20), 0); //Ubicación del Evento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 18).Value.ToString().PadRight(3), 0); //Fila Ubicación
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 19).Value.ToString().PadRight(3), 0); //Asiento Ubicación

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 20).Value.ToString().PadRight(1), 0); //Indicador Agente Retenedor
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 21).Value.ToString().PadRight(18), 0); //Monto Base Faenamiento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 22).Value.ToString().PadRight(18), 0); //Monto Base Margenes
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 23).Value.ToString().PadRight(18), 0); //Precio Unitario Neto Consumidor Final

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 24).Value.ToString().PadRight(80), 0); //NOMBRE ITEM
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 25).Value.ToString().PadRight(1000), 0); //DESCRIPCION ITEM
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 26).Value.ToString().PadRight(18), 0); //Cantidad de Referencia
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 27).Value.ToString().PadRight(4), 0); //Unidad de Referencia
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 28).Value.ToString().PadRight(18), 0); //Precio de Referencia
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 29).Value.ToString().PadRight(18), 0); //CANTIDAD

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 30).Value.ToString().PadRight(18), 0); //Sub Cantidad Distribuida
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 31).Value.ToString().PadRight(35), 0); //Codigo Sub Cantidad
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 32).Value.ToString().PadRight(10), 0); //Tipo Codigo Subcantidad

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 33).Value.ToString().PadRight(18), 0); //Sub Cantidad Distribuida
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 34).Value.ToString().PadRight(35), 0); //Codigo Sub Cantidad
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 35).Value.ToString().PadRight(10), 0); //Tipo Codigo Subcantidad

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 36).Value.ToString().PadRight(18), 0); //Sub Cantidad Distribuida
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 37).Value.ToString().PadRight(35), 0); //Codigo Sub Cantidad
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 38).Value.ToString().PadRight(10), 0); //Tipo Codigo Subcantidad

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 39).Value.ToString().PadRight(18), 0); //Sub Cantidad Distribuida
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 40).Value.ToString().PadRight(35), 0); //Codigo Sub Cantidad
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 41).Value.ToString().PadRight(10), 0); //Tipo Codigo Subcantidad

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 42).Value.ToString().PadRight(18), 0); //Sub Cantidad Distribuida
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 43).Value.ToString().PadRight(35), 0); //Codigo Sub Cantidad
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 44).Value.ToString().PadRight(10), 0); //Tipo Codigo Subcantidad

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 45).Value.ToString().PadRight(18), 0); //PRECIO UNITARIO

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 46).Value.ToString().PadRight(10), 0); //Fecha Elaboración Item
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 47).Value.ToString().PadRight(10), 0); //Fecha de Vencimiento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 48).Value.ToString().PadRight(4), 0); //Unidad de Medida


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 49).Value.ToString().PadRight(18), 0); //Precio Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 50).Value.ToString().PadRight(3), 0); //Moneda
                            //oFC.generalineadocumento(doc_fe, "", (oRec.Fields.Item(init + 51).Value.Equals(0.0) ? "" : oRec.Fields.Item(init + 51).Value.ToString("F4", CultureInfo.InvariantCulture)).PadRight(10), 0); //Factor de Conversión
                            oFC.generalineadocumento(doc_fe, "", (oRec.Fields.Item(init + 51).Value.Equals(0.0) ? "".PadRight(10) : String.Format("{0:0.0000}", oRec.Fields.Item(init + 51).Value).Replace(",", ".").PadRight(10)), 0); //Factor de Conversión
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 52).Value.ToString().PadRight(18), 0); //Descuento Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 53).Value.ToString().PadRight(18), 0); //Recargo Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 54).Value.ToString().PadRight(18), 0); //Valor Item Otra 

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 55).Value.ToString().PadRight(18), 0); //Precio Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 56).Value.ToString().PadRight(3), 0); //Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 57).Value.ToString().PadRight(10), 0); //Factor de Conversión
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 58).Value.ToString().PadRight(18), 0); //Descuento Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 59).Value.ToString().PadRight(18), 0); //Recargo Otra Moneda
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 60).Value.ToString().PadRight(18), 0); //Valor Item Otra Moneda

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 61).Value.ToString().PadRight(5), 0); //Porcentaje de Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 62).Value.ToString().PadRight(18), 0); //Monto de Descuento


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 63).Value.ToString().PadRight(1), 0); //Tipo Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 64).Value.ToString().PadRight(18), 0); //Valor Descuento

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 65).Value.ToString().PadRight(1), 0); //Tipo Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 66).Value.ToString().PadRight(18), 0); //Valor Descuento

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 67).Value.ToString().PadRight(1), 0); //Tipo Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 68).Value.ToString().PadRight(18), 0); //Valor Descuento

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 69).Value.ToString().PadRight(1), 0); //Tipo Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 70).Value.ToString().PadRight(18), 0); //Valor Descuento

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 71).Value.ToString().PadRight(1), 0); //Tipo Descuento
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 72).Value.ToString().PadRight(18), 0); //Valor Descuento      


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 73).Value.ToString().PadRight(5), 0); //Porcentaje de Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 74).Value.ToString().PadRight(18), 0); //Monto de Recargo


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 75).Value.ToString().PadRight(1), 0); //Tipo Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 76).Value.ToString().PadRight(18), 0); //Valor Recargo

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 77).Value.ToString().PadRight(1), 0); //Tipo Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 78).Value.ToString().PadRight(18), 0); //Valor Recargo

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 79).Value.ToString().PadRight(1), 0); //Tipo Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 80).Value.ToString().PadRight(18), 0); //Valor Recargo

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 81).Value.ToString().PadRight(1), 0); //Tipo Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 82).Value.ToString().PadRight(18), 0); //Valor Recargo

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 83).Value.ToString().PadRight(1), 0); //Tipo Recargo
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 84).Value.ToString().PadRight(18), 0); //Valor Recargo


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 85).Value.ToString().PadRight(6), 0); //Codigo Impuesto Adicional
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 86).Value.ToString().PadRight(6), 0); //Codigo Impuesto Adicional

                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 87).Value.ToString().PadRight(18), 0); //MONTO ITEM


                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 88).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 89).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 90).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 91).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 92).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 93).Value.ToString().PadRight(30), 0); //Campo Personalizado Detalle
                            oFC.generalineadocumento(doc_fe, "", oRec.Fields.Item(init + 94).Value.ToString().PadRight(5000), 4); //Descripción Extendida

                            cuentalinea++;
                            oRec.MoveNext();
                        }
                            
                        while (cuentalinea < 30)
                        {
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 0);
                            oFC.generalineadocumento(doc_fe, "", "", 4);
                            cuentalinea++;
                        }
                        oFC.generalineadocumento(doc_fe, "FIN DETALLE", "", 1);


                        #endregion

                        #region Sub Totales Informativos
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "SUB TOTALES INFORMATIVO", "", 1);

                        cuentalinea = 0;
                        if (!String.IsNullOrEmpty(subtotalInformativo))
                        {
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 0); //Numero Sub Total Informativo
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(40), 0); //Glosa
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 0); //Orden
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Neto
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal IVA
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Imp. Adidcional
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Exento
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Valor Subtotal
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 4); //Lineas
                            cuentalinea++;
                        }

                        while (cuentalinea < 20)
                        {
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 0); //Numero Sub Total Informativo
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(40), 0); //Glosa
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 0); //Orden
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Neto
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal IVA
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Imp. Adidcional
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Subtotal Exento
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Valor Subtotal
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 4); //Lineas
                            cuentalinea++;
                        }

                        #endregion

                        #region Descuento y Recarga
                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "DESCUENTOS Y RECARGOS", "", 1);
                        cuentalinea = 0;

                        if (desctotal_d != 0)
                        {
                            if (desctotal_d < 0)
                            {
                                //Tipo de movimiento
                                oFC.generalineadocumento(doc_fe, "Tipo de movimiento", "R".PadRight(1), 0);

                                //Glosa de movimiento
                                oFC.generalineadocumento(doc_fe, "Glosa de movimiento", "Recargo".PadRight(45), 0);

                                //Tipo de valor
                                oFC.generalineadocumento(doc_fe, "Tipo de valor", "%".PadRight(1), 0);

                                //Valor
                                oFC.generalineadocumento(doc_fe, "Valor", (desctotal_d * -1).ToString().Replace(",", ".").PadRight(18), 0);

                                //Indicador Exencion
                                oFC.generalineadocumento(doc_fe, "Indicador Exencion", "".PadRight(1), 4);
                            }
                            else
                            {
                                //Tipo de movimiento
                                oFC.generalineadocumento(doc_fe, "Tipo de movimiento", "D".PadRight(1), 0);

                                //Glosa de movimiento
                                oFC.generalineadocumento(doc_fe, "Glosa de movimiento", "Descuento".PadRight(45), 0);

                                //Tipo de valor
                                oFC.generalineadocumento(doc_fe, "Tipo de valor", "%".PadRight(1), 0);

                                //Valor
                                oFC.generalineadocumento(doc_fe, "Valor", desctotal_d.ToString().Replace(",", ".").PadRight(18), 0);

                                //Indicador Exencion
                                oFC.generalineadocumento(doc_fe, "Indicador Exencion", "".PadRight(1), 4);
                            }

                            cuentalinea++;
                        }

                        while (cuentalinea < 20)
                        {
                            oFC.generalineadocumento(doc_fe, "", "", 4);
                            cuentalinea++;
                        }

                        #endregion

                        #region Referencia
                        cuentalinea = 0;
                        //Titulo cabecera Referencias del documento
                        oFC.generalineadocumento(doc_fe, "INFORMACION DE REFERENCIA", "", 1);

                        //Se captura las Referencias
                        query_ref = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 9)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 9";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion de Referencias", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Referencia " + query_ref);
                        oRec.DoQuery(query_ref.ToString());
                                                  
                        while (!oRec.EoF)
                        {
                            oFC.generalineadocumento(doc_fe, "Tipo de Documento de Referencia", oRec.Fields.Item(0).Value.ToString().PadRight(3), 0);
                            oFC.generalineadocumento(doc_fe, "Indicador de Referencia Global", oRec.Fields.Item(1).Value.ToString().PadRight(1), 0);
                            oFC.generalineadocumento(doc_fe, "Folio de Referencia", oRec.Fields.Item(2).Value.ToString().PadRight(18), 0);
                            oFC.generalineadocumento(doc_fe, "Fecha de la Referencia", oRec.Fields.Item(3).Value.ToString().PadRight(10), 0);
                            oFC.generalineadocumento(doc_fe, "Código de Referencia", oRec.Fields.Item(4).Value.ToString().PadRight(1), 0);
                            oFC.generalineadocumento(doc_fe, "Razon de Referencia", oRec.Fields.Item(5).Value.ToString().PadRight(90), 4);
                                                
                            indicadorReferencia = oRec.Fields.Item(0).Value.ToString();

                            if (objectType == 14 || docSubType.Equals("DN"))
                            {
                                if (!indicadorReferencia.Equals("OB1") && !indicadorReferencia.Equals("OB2") && !indicadorReferencia.Equals("OB3"))
                                {
                                    referenciasNCND.Add(oRec.Fields.Item(0).Value.ToString());
                                }
                            }

                            if (!indicadorReferencia.Equals("OB1") && !indicadorReferencia.Equals("OB2") && !indicadorReferencia.Equals("OB3"))
                            {
                                if (!oRec.Fields.Item(0).Value.ToString().Equals("") || !oRec.Fields.Item(2).Value.ToString().Equals("") || !oRec.Fields.Item(3).Value.ToString().Equals(""))
                                {
                                    if (oRec.Fields.Item(0).Value.ToString().Equals("") || oRec.Fields.Item(2).Value.ToString().Equals("") || oRec.Fields.Item(3).Value.ToString().Equals(""))
                                    {
                                        rslt.Mensaje = "\n" + "-Para referenciar documentos se debe completar obligatoriamente el Indicador de referencia, Folio y Fecha.";
                                        rslt.Success = false;
                                        return rslt;
                                    }
                                }
                            }

                            cuentalinea++;
                            oRec.MoveNext();
                        }

                        while (cuentalinea < 40)
                        {
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(139), 4);
                            cuentalinea++;
                        }

                        //Validar que NC y ND tengan referencias.
                        if (objectType == 14 || docSubType.Equals("DN"))
                        {
                            if (referenciasNCND.Count < 1)
                            {

                                rslt.Mensaje = "\n" + "-Notas de Credito y Debito deben referenciar a otros documentos.";
                                rslt.Success = false;
                                return rslt;
                            }
                        }

                        #endregion

                        #region Comisiones y otros Cargos

                        //Titulo cabecera Identificacion del documento
                        oFC.generalineadocumento(doc_fe, "COMISIONES Y OTROS CARGOS", "", 1);
                        cuentalinea = 0;

                        while (cuentalinea < 20)
                        {
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(2), 0); //Numero de Linea Comisión 
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(1), 0); //Tipo Movimiento
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(60), 0); //Glosa
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(4), 0); //Tasa Comisión
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Valor Comisión Neto
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 0); //Valor Comisión Exento
                            oFC.generalineadocumento(doc_fe, "", "".PadRight(18), 4); //Valor Comisión IVA
                            cuentalinea++;
                        }

                        #endregion

                        #region Campos Personalizados
                        oFC.generalineadocumento(doc_fe, "CAMPOS PERSONALIZADOS", "", 1);

                        //Se captura los valores personalizados
                        query_personalizados = isHana ? @"CALL ""SEI_SP_FEL""('" + objectType + "', '" + cod_documento + "', '" + tipodocumento + "', 10)" : @"EXECUTE[dbo].[SEI_SP_FEL]  @ObjType = '" + objectType + "', @DocEntry = '" + cod_documento + "',@Indicator = '" + tipodocumento + "', @NumeroQuery = 10";
                        Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Obteniendo Informacion Personalizada", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
                        LogArchivo.ReporteLog("", cod_documento + " -- Campos Personalizados " + query_personalizados);
                        oRec.DoQuery(query_personalizados);
                                                  
                        if (!oRec.EoF)
                        {
                            String moneda = tipodocumento.Equals("10") || tipodocumento.Equals("11") || tipodocumento.Equals("12") || tipodocumento.Equals("13") || tipodocumento.Equals("14") || tipodocumento.Equals("16") ? oRec.Fields.Item(67).Value.ToString() : " PESOS";
                                                
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(0).Description, Numelet.enletras(oRec.Fields.Item(0).Value.ToString()) + moneda, 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(1).Description, oRec.Fields.Item(1).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(2).Description, oRec.Fields.Item(2).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(3).Description, oRec.Fields.Item(3).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(4).Description, oRec.Fields.Item(4).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(5).Description, oRec.Fields.Item(5).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(6).Description, oRec.Fields.Item(6).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(7).Description, oRec.Fields.Item(7).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(8).Description, oRec.Fields.Item(8).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(9).Description, oRec.Fields.Item(9).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(10).Description, oRec.Fields.Item(10).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(11).Description, oRec.Fields.Item(11).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(12).Description, oRec.Fields.Item(12).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(13).Description, oRec.Fields.Item(13).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(14).Description, oRec.Fields.Item(14).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(15).Description, oRec.Fields.Item(15).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(16).Description, oRec.Fields.Item(16).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(17).Description, oRec.Fields.Item(17).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(18).Description, oRec.Fields.Item(18).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(19).Description, oRec.Fields.Item(19).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(20).Description, oRec.Fields.Item(20).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(21).Description, oRec.Fields.Item(21).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(22).Description, oRec.Fields.Item(22).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(23).Description, oRec.Fields.Item(23).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(24).Description, oRec.Fields.Item(24).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(25).Description, oRec.Fields.Item(25).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(26).Description, oRec.Fields.Item(26).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(27).Description, oRec.Fields.Item(27).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(28).Description, oRec.Fields.Item(28).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, oRec.Fields.Item(29).Description, oRec.Fields.Item(29).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "SubTotalInformativo", subtotalInformativo, 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNAS_DETALLE", oRec.Fields.Item(30).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_1", oRec.Fields.Item(31).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_1", oRec.Fields.Item(32).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_1", oRec.Fields.Item(33).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_1", oRec.Fields.Item(34).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_2", oRec.Fields.Item(35).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_2", oRec.Fields.Item(36).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_2", oRec.Fields.Item(37).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_2", oRec.Fields.Item(38).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_3", oRec.Fields.Item(39).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_3", oRec.Fields.Item(40).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_3", oRec.Fields.Item(41).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_3", oRec.Fields.Item(42).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_4", oRec.Fields.Item(43).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_4", oRec.Fields.Item(44).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_4", oRec.Fields.Item(45).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_4", oRec.Fields.Item(46).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_5", oRec.Fields.Item(47).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_5", oRec.Fields.Item(48).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_5", oRec.Fields.Item(49).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_5", oRec.Fields.Item(50).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_6", oRec.Fields.Item(51).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_6", oRec.Fields.Item(52).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_6", oRec.Fields.Item(53).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_6", oRec.Fields.Item(54).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_7", oRec.Fields.Item(55).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_7", oRec.Fields.Item(56).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_7", oRec.Fields.Item(57).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_7", oRec.Fields.Item(58).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_8", oRec.Fields.Item(59).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_8", oRec.Fields.Item(60).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_8", oRec.Fields.Item(61).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_8", oRec.Fields.Item(62).Value.ToString(), 2);

                            oFC.generalineadocumento(doc_fe, "COLUMNA_DETALLE_9", oRec.Fields.Item(63).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ANCHO_COLUMNA_9", oRec.Fields.Item(64).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "DATO_COLUMNA_9", oRec.Fields.Item(65).Value.ToString(), 2);
                            oFC.generalineadocumento(doc_fe, "ALINEACION_COLUMNA_9", oRec.Fields.Item(66).Value.ToString(), 2);
                        }
                                                
                        #endregion

                        oFC.generalineadocumento(doc_fe, "", "XXX FIN DOCUMENTO", 0);

                        #region Almacena DTE - Comentado
                        String ruta = String.Empty;
                        String fechactual = DateTime.Now.ToString();
                        String mesactual = DateTime.Now.ToString("yyyy-MM");

                        if (SEI_FormAmbienteFebos.urlFebos.Equals("1"))
                        {
                            //PROD
                            ruta = System.Configuration.ConfigurationManager.AppSettings["rutaArchivoPR"] + "\\" + SEI_FormAmbienteFebos.razonSocial + "\\" + mesactual;
                        }
                        else if (SEI_FormAmbienteFebos.urlFebos.Equals("2"))
                        {
                            //CERT
                            ruta = System.Configuration.ConfigurationManager.AppSettings["rutaArchivo"] + "\\" + SEI_FormAmbienteFebos.razonSocial + "\\" + mesactual;
                        }

                        fechactual = fechactual.Replace("-", "").Replace(":", "").Replace(" ", "").Replace("/", "");

                        if (!Directory.Exists(ruta))
                        {
                            Directory.CreateDirectory(ruta);
                            ruta = ruta + "\\DE" + cod_documento + "_IND" + tipodocumento + "_BO" + objectType + "_NPG_" + fechactual + ".txt";
                            System.IO.StreamWriter sw = new System.IO.StreamWriter(ruta, true, Encoding.GetEncoding("iso-8859-1"));
                            sw.Write(oFC.Linea_dte);
                            sw.Close();
                            Comunes.Msj_Appl.Exitos(6, ruta);
                        }
                        else
                        {
                            ruta = ruta + "\\DE" + cod_documento + "_IND" + tipodocumento + "_BO" + objectType + "_NPG_" + fechactual + ".txt";
                            System.IO.StreamWriter sw = new System.IO.StreamWriter(ruta, true, Encoding.GetEncoding("iso-8859-1"));
                            sw.Write(oFC.Linea_dte);
                            sw.Close();
                            Comunes.Msj_Appl.Exitos(6, ruta);
                        }
                        #endregion

                        #region Envio de DTE

                        if (!tipodocumento.Equals("52"))
                        {
                            indicadorTraslado = "0";
                        }

                        LogArchivo.ReporteLog("", cod_documento + "oFC.enviodte(oFC.Linea_dte, tipodocumento= "+ tipodocumento + ", groupnum= "+ groupnum + ", cod_documento= "+ cod_documento + ", movil= "+ movil + ", objectType= "+ objectType + ", indicadorTraslado= "+ indicadorTraslado + ", indicadorFolio= "+ indicadorFolio + ");");

                        rslt = oFC.enviodte(oFC.Linea_dte, tipodocumento, groupnum, cod_documento, movil, (objectType == 15 ? "GD" : objectType == 16 ? "GD" : (objectType == 67 ? "TS" : (objectType == 1250000001 ? "ITR" : (tipodocumento.Equals("56") && objectType == 18 ? "COMP" : (objectType == 19 ? "COMP" : ""))))), indicadorTraslado, indicadorFolio,sucursal_id);

                        if (!rslt.FebosId.Equals(""))
                        {
                            rslt = oFC.ActualizarFolio(rslt, objectType, cod_documento, tipodocumento);
                            LogArchivo.ReporteLog("", cod_documento + " Actualizando documento Folio: " + rslt.folio + " - FebosID: " + rslt.FebosId);


                            //if (!objectType.Equals(67))
                            //{
                            //    oDoc.UserFields.Fields.Item("U_SEI_FEBOSID").Value = rslt.FebosId;
                            //    oDoc.UserFields.Fields.Item("U_SEI_IMPR").Value = "1";
                            //    oDoc.FolioPrefixString = tipodocumento;
                            //    oDoc.FolioNumber = Int32.Parse(c.folio);
                            //    oDoc.Printed = SAPbobsCOM.PrintStatusEnum.psYes;
                            //    errCode = oDoc.Update();
                            //}
                            //else
                            //{
                            //    oSt.UserFields.Fields.Item("U_SEI_FEBOSID").Value = rslt.FebosId;
                            //    oSt.UserFields.Fields.Item("U_SEI_IMPR").Value = "1";
                            //    oSt.FolioPrefixString = tipodocumento;
                            //    oSt.FolioNumber = Int32.Parse(rslt.folio);
                            //    errCode = oSt.Update();
                            //}

                            //if (errCode != 0)
                            //{
                            //    Conexion_SBO.m_oCompany.GetLastError(out errCode, out errMsg);
                            //    rslt.Mensaje = "DOCUMENTO ENVIADO, pero error al actualizar folio de documento, error: " +  errMsg + ". Folio: " + rslt.folio + " - Febos ID: " + rslt.FebosId;
                            //    rslt.Success = false;
                            //    rslt.idSucursal = sucursal_id;
                            //    LogArchivo.ReporteLog("", cod_documento + "Error al actualizar folio de documento, error: "+ rslt.Mensaje);
                            //}
                        }
                        #endregion

                        linea_dte = "";
                        FuncionesComunes.LiberarObjetoGenerico(oDoc);
                    }
                    else
                    {
                        rslt = oFC.VisualizarPDF(febosID, movil,sucursal_id);
                        rslt.idSucursal = sucursal_id;
                        rslt.Mensaje = "Documento ya Enviado a SII";
                    }

                    linea_dte = "";
                }
                else
                {
                    rslt.Success = false;
                    rslt.Mensaje = "No se encuentra documento.";
                }
                
                return rslt;
            }
            catch (Exception e)
            {
                LogArchivo.ReporteLog("", cod_documento + " -- CATCH = " + JsonConvert.SerializeObject(e));
                rslt.Success = false;
                rslt.Mensaje = "ConstruirDTE() > GeneraDTE.cs " + e.Message;
                return rslt;
            }
        }
    }
}