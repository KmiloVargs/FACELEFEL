using System;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.ClaseFormulario;
using System.Configuration;
using System.Reflection;
using System.IO;
using System.Data.SqlClient;


namespace FacturacionElectonicaSBO.Comunes
{
    /// <summary>
    /// Clase encargada de gestionar los eventos generados en SBO
    /// </summary>
    public class Eventos_SBO
    {
        #region Atributos
        /// <summary>
        /// Variable para controlar el evento de cancelar un pago
        /// </summary>

        public static string menuID = "";
        public static string errMsg = "";
        public static int ret = 0;
        private static Boolean xml_load_dmaf;
        public static Boolean validaimpresiondocument = false;
        public static Boolean imprimefolio = false;
        public static String activaform = "";
        public static String activaform_fact = "";
        public static String activaform_fact_campu = "";

        public static Boolean xml_load_dmaf_l
        {
            get { return Eventos_SBO.xml_load_dmaf; }
            set { Eventos_SBO.xml_load_dmaf = value; }
        }
        //public static SAPbouiCOM.Form oForml = null;

        #endregion

        #region Constructores
        /// <summary>
        /// Inicializador de la clase, en este se invocan los metodos de creacion de objeto basicos para el funcionamiento del Addon
        /// </summary>
        public Eventos_SBO()
        {
            try
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Cargando Menu de facturación Electronica...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                
                RegistrarEventos();
                CrearSuperUsuarioFEL();
                RegistrarMenuFE();
                
                SEI_FormAmbienteFebos.obtenerTokenAmbiente();

                if (SEI_FormAmbienteFebos.urlFebos.Equals("1") && !String.IsNullOrEmpty(SEI_FormAmbienteFebos.urlFebos))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Addon de Facturacion electronica conectado a ambiente Productivo", 1);
                }
                else if (SEI_FormAmbienteFebos.urlFebos.Equals("2") && !String.IsNullOrEmpty(SEI_FormAmbienteFebos.urlFebos))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Addon de Facturacion electronica conectado a ambiente de Certificacion (Pruebas)", 1);
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Verificar ambiente Febos" + SEI_FormAmbienteFebos.urlFebos, 1);
                }

                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("AddOn Factura Electronica SBO Conectado con exito.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(12, "Eventos_SBO() " + ex.Message);
            }

        }

        #endregion

        #region Eventos
        /// <summary>
        /// Metodo encargado de Gestionar los eventos de Aplicacion
        /// </summary>
        /// <param name="EventType">Objeto con la informacion completa del Evento</param>
        void m_SBO_Appl_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            try
            {
                switch (EventType)
                {
                    case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                        System.Windows.Forms.Application.Exit();//terminamos la ejecucion del Addon
                        break;
                    case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                        System.Windows.Forms.Application.Exit();//terminamos la ejecucion del Addon
                        break;
                    case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                        System.Windows.Forms.Application.Exit();//terminamos la ejecucion del Addon
                        break;


                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "m_SBO_Appl_AppEvent() > Eventos_SBO.cs" + ex.Message);
            }
        }
        /// <summary>
        /// Metodo para gestionar los eventos generados por las actividades en los datos.
        /// </summary>
        /// <param name="BusinessObjectInfo">Objeto con la informacion completa del evento</param>
        /// <param name="BubbleEvent">Indicador booleano para detener la cola de eventos generada</param>
        void m_SBO_Appl_FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                switch (BusinessObjectInfo.FormTypeEx)
                {
                    //case "65081":
                    //    SEI_ImprimeFolio.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                    //    break;            
                    case "133": //Factura de cliente
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFactura"].ToString()).Equals("Y"))
                            SEI_FormFactura.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65302":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaExenta"].ToString()).Equals("Y"))
                            SEI_FormFacturaExenta.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "179":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNotaCredito"].ToString()).Equals("Y"))
                            SEI_FormNotaCredito.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65303":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNotaDebito"].ToString()).Equals("Y"))
                            SEI_FormNotaDebito.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65304":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaBoleta"].ToString()).Equals("Y"))
                            SEI_FormBoleta.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65305":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaBoleta"].ToString()).Equals("Y"))
                            SEI_FormBoleta.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65307":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaExportacion"].ToString()).Equals("Y"))
                            SEI_FormFactura.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "140":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaGuiaDespacho"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "141":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaCompra"].ToString()).Equals("Y"))
                            SEI_FormFacturaCompra.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "180":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaDevolucion"].ToString()).Equals("Y"))
                            SEI_FormDevolucion.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "181":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNCrdCompra"].ToString()).Equals("Y"))
                            SEI_FormNCrdCompra.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "182":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaDevolucionCompra"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho_DV.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "65306":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNDebCompra"].ToString()).Equals("Y"))
                            SEI_FormNDebCompra.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    //case "60006":
                    //    SEI_FormSerieFolio.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                    //    break;
                    case "940":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaTrasladoStock"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho_TS.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    //case "60004":
                    //    SEI_Parametrizar.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                    //    break;

                    case "65300"://Factura Anticipo
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaAnticipo"].ToString()).Equals("Y"))
                            SEI_FormFacturaAnticipo.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                    case "60091"://Factura Reserva
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaReserva"].ToString()).Equals("Y"))
                            SEI_FormFacturaReserva.m_SBO_Appl_dataEvent(ref BusinessObjectInfo, out BubbleEvent);
                        break;
                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "m_SBO_Appl_DataEvent() > Eventos_SBO.cs " + ex.Message);
            }
        }
        /// <summary>
        /// Metodo encargado de gestionar los eventos generado por los Items del sistema
        /// </summary>
        /// <param name="FormUID">Identificador del formulario</param>
        /// <param name="pVal">Objeto con el listado completo de variables de control del evento</param>
        /// <param name="BubbleEvent">Indicador booleano para detener la cola de eventos generada</param>
        void m_SBO_Appl_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
               switch (pVal.FormTypeEx)
                { 
                    //case "65080":                   
                    //    SEI_ImprimeFolio.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    //case "65081":
                    //    SEI_ImprimeFolio.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "SEI_LVE":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroVenta"].ToString()).Equals("Y"))
                            SEI_LibroVentaElectronico.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_LCE":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroCompra"].ToString()).Equals("Y"))
                            SEI_LibroCompraElectronico.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_LGE":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroGuia"].ToString()).Equals("Y"))
                            SEI_LibroGuiaElectronico.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_CAF":
                        SEI_FormCargaCAF.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_CONFEL":
                        SEI_FormConfigFel.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_FLOG":
                        SEI_FormIdSeguimiento.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    //case "60006":
                    //    SEI_FormSerieFolio.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;    
                    //case "-133":
                    //    SEI_FormFactura.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    //case "-140":
                    //    SEI_FormGuiaDespacho.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    //case "-179":
                    //    SEI_FormNotaCredito.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "133":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFactura"].ToString()).Equals("Y"))
                            SEI_FormFactura.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "179":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNotaCredito"].ToString()).Equals("Y"))
                            SEI_FormNotaCredito.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "140":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaGuiaDespacho"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "141":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaCompra"].ToString()).Equals("Y"))
                            SEI_FormFacturaCompra.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "180":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaDevolucion"].ToString()).Equals("Y"))
                            SEI_FormDevolucion.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "181":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNCrdCompra"].ToString()).Equals("Y"))
                            SEI_FormNCrdCompra.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "182":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaDevolucionCompra"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho_DV.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "65306":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNDebCompra"].ToString()).Equals("Y"))
                            SEI_FormNDebCompra.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "65302":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaExenta"].ToString()).Equals("Y"))
                            SEI_FormFacturaExenta.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    //case "-65302":
                    //    SEI_FormFactura.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "65303":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaNotaDebito"].ToString()).Equals("Y"))
                            SEI_FormNotaDebito.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    //case "-65303":
                    //    SEI_FormNotaDebito.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "65304":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaBoleta"].ToString()).Equals("Y"))
                            SEI_FormBoleta.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "65305":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaBoleta"].ToString()).Equals("Y"))
                            SEI_FormBoleta.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "65307":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaExportacion"].ToString()).Equals("Y"))
                            SEI_FormFactura.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    //case "-65304":
                    //    SEI_FormBoleta.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "940":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaTrasladoStock"].ToString()).Equals("Y"))
                            SEI_FormGuiaDespacho_TS.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    //case "-940":
                    //    SEI_FormTransStock.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    //case "425":
                    //    if ((System.Configuration.ConfigurationManager.AppSettings["ValidaGuiaDespacho"].ToString()).Equals("Y"))
                    //        SEI_FormAsistenteDocumento.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                    //    break;
                    case "65300":
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaAnticipo"].ToString()).Equals("Y"))
                            SEI_FormFacturaAnticipo.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "60091"://Factura Reserva
                        if ((System.Configuration.ConfigurationManager.AppSettings["ValidaFacturaReserva"].ToString()).Equals("Y"))
                            SEI_FormFacturaReserva.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "60004"://Folios
                            SEI_FormVerificarFolios.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_TICK"://Folios
                        SEI_FormTicketFebos.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                    case "SEI_FactMasiva":
                        SEI_FormFactMasiva.m_SBO_Appl_ItemEvent(FormUID, ref pVal, out BubbleEvent);
                        break;
                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "m_SBO_Appl_ItemEvent() > Eventos_SBO.cs" + ex.Message + pVal.EventType.ToString());
            }
            finally
            {
                GC.Collect();
            }
        }
        /// <summary>
        /// Eventos generado por los diferentes menus del sistema
        /// </summary>
        /// <param name="pVal">Objeto con el listado completo de variables de control del evento</param>
        /// <param name="BubbleEvent">Indicador booleano para detener la cola de eventos generada</param>
        void m_SBO_Appl_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.BeforeAction)
                {
                    switch (pVal.MenuUID)
                    {
                        case "SEI_LVE":
                            if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroVenta"].ToString()).Equals("Y"))
                            {
                                SEI_LibroVentaElectronico oLVE = new SEI_LibroVentaElectronico("SEI_LVE");
                            }
                            break;
                        case "SEI_LGE":
                            if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroGuia"].ToString()).Equals("Y"))
                            {
                                SEI_LibroGuiaElectronico oLVE = new SEI_LibroGuiaElectronico("SEI_LGE");
                            }
                            break;
                        case "SEI_LCE":
                            if ((System.Configuration.ConfigurationManager.AppSettings["ValidaLibroCompra"].ToString()).Equals("Y"))
                            {
                                SEI_LibroCompraElectronico oLCE = new SEI_LibroCompraElectronico("SEI_LCE");
                            }
                            break;
                        case "SEI_CAF":
                            SEI_FormCargaCAF oCAF = new SEI_FormCargaCAF("SEI_CAF");
                            break;
                        case "SEI_CONFEL":
                            if (ValidaUsuarioFEL())
                            {
                                SEI_FormConfigFel oConfel = new SEI_FormConfigFel("SEI_CONFEL");
                            }
                            else
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Usuario Administrador FEL Incorrecto", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                            break;
                        case "SEI_VFOL":
                            SEI_FormVerificarFolios oVerFolios = new SEI_FormVerificarFolios("SEI_VFOL");
                            break;
                        case "SEI_FLOG":
                            SEI_FormIdSeguimiento oIdSeguimiento = new SEI_FormIdSeguimiento("SEI_FLOG");
                            break;
                        //case "SEI_PAR":
                        //    SEI_Parametrizar oPar = new SEI_Parametrizar("SEI_PAR");
                        //    break;
                        case "SEI_CREACAMPOS":
                            if (ValidaUsuarioFEL())
                            {
                                int respuesta;
                                string mensaje = "¿Esta seguro de que desea verificar y crear los campos?" + "\n" + "Tiempo Aproximado de creación de campos completa: " + "SQL: 20 min." + " - Hana: 3 Hrs.";

                                respuesta = Conexion_SBO.m_SBO_Appl.MessageBox(mensaje, 1, "SI", "NO", "");

                                if (respuesta == 1)
                                {
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Verificando estructura de datos...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                    CargarEstructuraDatos();
                                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Verificacion de campos realizada", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                                }
                            }
                            else 
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Usuario Administrador FEL Incorrecto", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                            }
                            break;
                        case "SEI_TICK":
                            SEI_FormTicketFebos oticket = new SEI_FormTicketFebos("SEI_TICK","","");
                            break;
                        case "SEI_FactMasiva":
                            SEI_FormFactMasiva FactMasiva = new SEI_FormFactMasiva("SEI_FactMasiva");
                            break;
                    }
                }
                else
                {
                    switch (pVal.MenuUID)
                    {
                        case "1282":
                            SEI_ImprimeFolio.m_SBO_Appl_MenuEvent(ref pVal, out BubbleEvent);
                            break;
                        case "1287":
                            FuncionesComunes.FormDuplicado();
                            break;
                    }
                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "m_SBO_Appl_MenuEvent() > Eventos_SBO.cs " + ex.Message);
            }

        }
        /// <summary>
        /// Eventos generado por los diferentes print del sistema
        /// </summary>
        /// <param name="pVal">Objeto con el listado completo de variables de control del evento</param>
        /// <param name="BubbleEvent">Indicador booleano para detener la cola de eventos generada</param>
        void m_SBO_Appl_PrintEvent(ref SAPbouiCOM.PrintEventInfo printEventInfo, out bool  BubbleEvent)
        {
            BubbleEvent = false;
            try
            {
                //SEI_ImprimeFolio.m_SBO_Appl_PrintEvent(ref printEventInfo, out BubbleEvent);              
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(14, "m_SBO_Appl_PrintEvent() > Eventos_SBO.cs " + ex.Message);
            }

        }
        /// <summary>
        /// Eventos para capturar la barra de mensajes.
        /// </summary>
        void m_SBO_Appl_StatusBarEvent(string Text, SAPbouiCOM.BoStatusBarMessageType MessageType)
        {
            if (Text.Contains("-7780"))
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(null, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None);
            }
        }

        #endregion

        #region Metodos
        /// <summary>
        /// Metodo encargado de resgistrar los eventos de SBO que van a ser manejados por la aplicacion.
        /// </summary>
        private void RegistrarEventos()
        {
            try
            {
                Conexion_SBO.m_SBO_Appl.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(m_SBO_Appl_AppEvent);
                Conexion_SBO.m_SBO_Appl.FormDataEvent += new SAPbouiCOM._IApplicationEvents_FormDataEventEventHandler(m_SBO_Appl_FormDataEvent);
                Conexion_SBO.m_SBO_Appl.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(m_SBO_Appl_ItemEvent);
                Conexion_SBO.m_SBO_Appl.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(m_SBO_Appl_MenuEvent);
                //Conexion_SBO.m_SBO_Appl.PrintEvent += new SAPbouiCOM._IApplicationEvents_PrintEventEventHandler(m_SBO_Appl_PrintEvent);
                Conexion_SBO.m_SBO_Appl.StatusBarEvent += new SAPbouiCOM._IApplicationEvents_StatusBarEventEventHandler(m_SBO_Appl_StatusBarEvent);     
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(10, ex.Message);
                throw ex;
            }
        }
        /// <summary>
        /// Metodo encargado en registrar los filtros de eventos de SBO que se se manejaran en la aplicacion
        /// </summary>
        private void RegistrarFiltros()
        {
            SAPbouiCOM.EventFilter oEF = null;
            SAPbouiCOM.EventFilters oEFs = null;
            try
            {
                oEFs = new SAPbouiCOM.EventFilters();
                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK);//Evento Click en Menu

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE);//Evento al cerrar ventana
                oEF.AddEx("Frm_GTXT");//Formulario para generar TXT Transferencia Bancaria
                oEF.AddEx("Frm_ATXT");//Formulario para actualizar referencia de Transferencia Bancaria

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD);//Evento Carga de formulario.
                oEF.AddEx("196");//Formulario en pagos efectuados > medios de pagos
                oEF.AddEx("Frm_DBTXT");//Formulario en medios de pagos > Datos Bancarios

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_LOST_FOCUS);//Evento cuando se sale de un campo.
                oEF.AddEx("196");//Formulario en pagos efectuados > medios de pagos
                oEF.AddEx("Frm_GTXT");//Formulario para generar TXT Transferencia Bancaria
                oEF.AddEx("Frm_ATXT");//Formulario para actualizar referencia de Transferencia Bancaria
                oEF.AddEx("Frm_DBTXT");//Formulario en medios de pagos > Datos Bancarios

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT);//Evento cuando se selecciona un combo.
                oEF.AddEx("196");//Formulario en pagos efectuados > medios de pagos
                oEF.AddEx("Frm_GTXT");//Formulario para generar TXT Transferencia Bancaria
                oEF.AddEx("Frm_ATXT");//Formulario para actualizar referencia de Transferencia Bancaria
                oEF.AddEx("Frm_DBTXT");//Formulario en medios de pagos > Datos Bancarios

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_CLICK);//Evento Click en objetos
                oEF.AddEx("196");//Formulario en pagos efectuados > medios de pagos
                oEF.AddEx("Frm_GTXT");//Formulario para generar TXT Transferencia Bancaria
                oEF.AddEx("Frm_ATXT");//Formulario para actualizar referencia de Transferencia Bancaria
                oEF.AddEx("Frm_DBTXT");//Formulario en medios de pagos > Datos Bancarios

                oEF = oEFs.Add(SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE);//Evento de Activacion de formularios
                oEF.AddEx("Frm_DBTXT");//Formulario en medios de pagos > Datos Bancarios

                Conexiones.Conexion_SBO.m_SBO_Appl.SetFilter(oEFs);

            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(10, ex.Message);
                throw ex;
            }
        }
        /// <summary>
        /// Metodo encargado de añadir nuevas entradas al menu de Activo Fijo.
        /// </summary>
        private void RegistrarMenuFE()
        {
            try
            {
                CreaMenu("SEI_FEL", "Facturacion Electronica", "43520", SAPbouiCOM.BoMenuType.mt_POPUP);
                //CreaMenu("SEI_LVE", "Libro de Venta Electronica", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                //CreaMenu("SEI_LCE", "Libro de Compra Electronica", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                ////CreaMenu("SEI_LGE", "Libro de Guias Electronica", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                //CreaMenu("SEI_CAF", "Cargar CAF", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                //CreaMenu("SEI_CON", "Configuraciones", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_POPUP);
                //CreaMenu("SEI_SFO", "Serie Numero de Folio", "SEI_CON", SAPbouiCOM.BoMenuType.mt_STRING);
                //CreaMenu("SEI_PAR", "Parametrizaciones", "SEI_CON", SAPbouiCOM.BoMenuType.mt_STRING);
                
                if (ValidaUsuarioFEL())
                {
                    CreaMenu("SEI_CREACAMPOS", "Crear y Verificar tablas", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                    CreaMenu("SEI_CONFEL", "Configuracion FEL", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                }
                CreaMenu("SEI_VFOL", "Verificar Folios", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                CreaMenu("SEI_FLOG", "Verificar IdSeguimiento", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                CreaMenu("SEI_FactMasiva", "Facturación masiva", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);
                //CreaMenu("SEI_TICK", "Crear Ticket Febos", "SEI_FEL", SAPbouiCOM.BoMenuType.mt_STRING);

            }
            catch (Exception e)
            {
            }
        }
        /// <summary>
        /// Agrega una entrada a un Menu de SBO
        /// <alert class="note">
        /// <para>Para mayor sobre los tipo de menu referencia de los tipos revisar la ayuda del SDK de SBO</para>
        /// </alert>
        /// </summary>
        /// <param name="UniqueId">Identificador Unico del Menu que será creado</param>
        /// <param name="Name">Nombre que sera mostrado en SBO</param>
        /// <param name="PrincipalMenuId">Identificador Unico del Menu que contendra la nueva entrada</param>
        /// <param name="type">Tipo de Menu</param>
        private void CreaMenu(string uniqueId, string name, string principalMenuId, SAPbouiCOM.BoMenuType type)
        {
            SAPbouiCOM.MenuCreationParams objParams;
            SAPbouiCOM.Menus objSubMenu;
            int posmenu = 0;
            try
            {
                objSubMenu = Conexiones.Conexion_SBO.m_SBO_Appl.Menus.Item(principalMenuId).SubMenus;

                if (Conexiones.Conexion_SBO.m_SBO_Appl.Menus.Exists(uniqueId) == false)
                {
                    posmenu = objSubMenu.Count;
                    objParams = (SAPbouiCOM.MenuCreationParams)Conexiones.Conexion_SBO.m_SBO_Appl.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams);
                    objParams.Type = type;
                    objParams.UniqueID = uniqueId;
                    objParams.String = name;
                    objParams.Position = posmenu + 1;
                    if (uniqueId == "SEI_FEL")
                    {
                        string sPath = null;

                        sPath = Application.StartupPath.ToString();
                        sPath += "\\";
                        sPath = sPath + "Icono\\fel3.jpg";
                        objParams.Image = sPath;

                    }
                    objSubMenu.AddEx(objParams);

                }
            }
            catch (Exception ex)
            {
                Msj_Appl.Errores(13, "CreaMenu() " + ex.Message);
            }
        }
        /// <summary>
        /// Funcion que permite cargar la estructura de datos del Addon (Tablas, campos, UDO...etc)
        /// </summary>
        /// 
        private void CrearSuperUsuarioFEL()
        {
            CrearCampoUsuarioFEL();
        }

        private void CargarEstructuraDatos()
        {
            CargarTablas();
            CargarCampos();
            EjecutarSQLAcoplado();
        }
   
        private void EjecutarSQLAcoplado()

        {
            Assembly assembly = Assembly.GetExecutingAssembly();
            String[] resources = assembly.GetManifestResourceNames();
            String script = "";
            SAPbobsCOM.Recordset oRec = null;
            oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            //Verificamos si es HANA o Sql, dependiendo de eso se crearan las funciones escalares.
            if (Conexion_SBO.m_oCompany.DbServerType == SAPbobsCOM.BoDataServerTypes.dst_HANADB)
            {
                // Primero ejecutar funciones de cabecera y detalle, si no genera error
                foreach (String resource in resources)
                {
                    if (resource.Equals("FacturacionElectonicaSBO.HANA.SP.SEI_GetHeaderTableHANA.sql") || resource.Equals("FacturacionElectonicaSBO.HANA.SP.SEI_GetLineTableHANA.sql"))
                    {
                        if (!resource.Equals(""))
                        {
                            Stream stream = assembly.GetManifestResourceStream(resource);
                            StreamReader reader = new StreamReader(stream);
                            script = reader.ReadToEnd();
                        }
                        if (!script.Equals(""))
                        {
                            try
                            {
                                oRec.DoQuery(script);
                            }
                            catch (Exception e)
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al crear Funcion/SP : " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                        }
                    }
                }

                foreach (String resource in resources)
                {
                    if (resource.Contains("HANA.sql") && !resource.Equals("FacturacionElectonicaSBO.HANA.SEI_SP_FELHANA.sql"))
                    {
                        if (!resource.Equals(""))
                        {
                            Stream stream = assembly.GetManifestResourceStream(resource);
                            StreamReader reader = new StreamReader(stream);
                            script = reader.ReadToEnd();
                        }
                        if (!script.Equals(""))
                        {
                            try
                            {
                                oRec.DoQuery(script);
                            }
                            catch (Exception e)
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al crear Funcion/SP : " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                        }
                    }
                }

                foreach (String resource in resources)
                {
                    if (resource.Equals("FacturacionElectonicaSBO.HANA.SEI_SP_FELHANA.sql"))
                    {
                        if (!resource.Equals(""))
                        {
                            Stream stream = assembly.GetManifestResourceStream(resource);
                            StreamReader reader = new StreamReader(stream);
                            script = reader.ReadToEnd();
                        }
                        if (!script.Equals(""))
                        {
                            try
                            {
                                oRec.DoQuery(script);
                            }
                            catch (Exception e)
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al crear Funcion/SP : " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                        }
                    }
                }
            }
            else
            {
                foreach (String resource in resources)
                {
                    if (resource.Contains("SQL.sql"))
                    {
                        if (!resource.Equals(""))
                        {
                            Stream stream = assembly.GetManifestResourceStream(resource);
                            StreamReader reader = new StreamReader(stream);
                            script = reader.ReadToEnd();
                        }
                        if (!script.Equals(""))
                        {
                            try
                            {
                                oRec.DoQuery(script);
                            }
                            catch (Exception e)
                            {
                                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al crear Funcion/SP : " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            }
                        }
                    }
                }
            }
        }

        private void LimpiarCamposUsuarios()
        {
            LimpiaCampo("-133");
            LimpiaCampo("-140");
            LimpiaCampo("-141");
            LimpiaCampo("-181");
            LimpiaCampo("-65306");
            LimpiaCampo("-179");
            LimpiaCampo("-65302");
            LimpiaCampo("-65303");
            LimpiaCampo("-65304");
            LimpiaCampo("-940");
        }

        private void LimpiaCampo(String FormID)
        {
            SAPbobsCOM.CompanyService oCmpSrv = null;
            SAPbobsCOM.FormPreferencesService oFPS = null;
            SAPbobsCOM.ColumnsPreferences oCP = null;
            SAPbobsCOM.ColumnsPreferencesParams oColPreferencesParams = null;
            SAPbobsCOM.Recordset oRecorset = null;
            String query = null;
            oRecorset = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            query = @"Select A.Row, A.VisualIndx 
                    from cprf INNER JOIN  (select VisualIndx, Convert(int,ROW_NUMBER()OVER( ORDER BY FormID DESC ) - 1) as Row from cprf T0 where FormId = '-133') A ON A.VisualIndx=CPRF.VisualIndx
                    where ItemID in ('U_SEI_CREF','U_SEI_FEREF','U_SEI_FOREF','U_SEI_IMPR','U_SEI_IND',
                    'U_SEI_INREF','U_SEI_ISER','U_SEI_ITRS','U_SEI_NCHF','U_SEI_PTT','U_SEI_RTCH','U_SEI_TDES',
                    'U_SEI_TOTALDOC','U_SEI_TTRP') and UserSign = " + Conexion_SBO.m_oCompany.UserSignature + " and FormId = '" + FormID + "' and VisInForm = 'Y'";

            oRecorset.DoQuery(query);
            //get company service
            oCmpSrv = Conexion_SBO.m_oCompany.GetCompanyService();
            //get Form Preferences Service
            oFPS = (SAPbobsCOM.FormPreferencesService)oCmpSrv.GetBusinessService(SAPbobsCOM.ServiceTypes.FormPreferencesService);
            //get Columns Preferences Params
            oColPreferencesParams = (SAPbobsCOM.ColumnsPreferencesParams)oFPS.GetDataInterface(SAPbobsCOM.FormPreferencesServiceDataInterfaces.fpsdiColumnsPreferencesParams);
            //Formulario -133
            //oColPreferencesParams.FormID = "-133";
            //set the user id (e.g manager= 1)
            //oColPreferencesParams.User = Conexion_SBO.m_oCompany.UserSignature;
            //get the Columns Preferences according to the formId & user id
            //oCP = oFPS.GetColumnsPreferences(oColPreferencesParams);
            while (!oRecorset.EoF)
            {
                oColPreferencesParams.FormID = FormID;
                oColPreferencesParams.User = Conexion_SBO.m_oCompany.UserSignature;
                oCP = oFPS.GetColumnsPreferences(oColPreferencesParams);
                oCP.Item(oRecorset.Fields.Item(0).Value).VisibleInForm = SAPbobsCOM.BoYesNoEnum.tNO;
                oFPS.UpdateColumnsPreferences(oColPreferencesParams, oCP);
                oRecorset.MoveNext();
            }
        }
        /// <summary>
        /// Funcion que permita cargar las tablas necesarias
        /// </summary>
        private static void CargarTablas()
        { 
            try
            {
                //Creación tabla de equivalencia para los codigos impuestos adicionales.
                CreaTablaMD("SEI_CIMA", "Código de Impuesto Adicional", SAPbobsCOM.BoUTBTableType.bott_NoObject);

                //Creacion de tabla para UDO Folio Facturacion Electronica
                //CreaTablaMD("SEI_SEFE", "Serie Numero de Folio", SAPbobsCOM.BoUTBTableType.bott_Document);

                //Creacion de tabla para UDO Parametrizaciones
                //CreaTablaMD("SEI_PARM", "Parametrizaciones", SAPbobsCOM.BoUTBTableType.bott_NoObject);      

                //Creación tabla de equivalencia para los codigos impuestos adicionales.
                CreaTablaMD("SEI_CODPAIS", "Código paises", SAPbobsCOM.BoUTBTableType.bott_NoObject);

                //Creación tabla de equivalencia para los codigos impuestos adicionales.
                CreaTablaMD("SEI_CODPUERTO", "Código puertos", SAPbobsCOM.BoUTBTableType.bott_NoObject);
            }
            catch (Exception e)
            {
                Msj_Appl.Errores(8, "CargarTabla -> " + e.Message);
            }
        }
        /// <summary>
        /// Funcion que permite cargar las UDO necesarias del Addon
        /// </summary>
        private static void CargarUDO()
        {
            try
            {
                //CreaUDOMD("SEI_SEFE", "", "SEI_SEFE", "UDO FEL");
                //CreaUDOMD("SEI_PARM", "", "SEI_PARM", "UDO Parametrizacion");
            }
            catch (Exception e)
            {

            }
        }
        /// <summary>
        /// Funcion que permite crear las tablas de AF y grupos de AF
        /// </summary>
        /// <param name="sNombreTabla">Se especifica el nombre de la tabla</param>
        /// <param name="sDescripcion">Se especifica la descripción de la tabla</param>
        /// <param name="uTipo">Se especifica el tipo de objeto de la tabla</param>
        private static void CreaTablaMD(String sNombreTabla, String sDescripcion, SAPbobsCOM.BoUTBTableType uTipo)
        {
            SAPbobsCOM.UserTablesMD oUserTablesMD;
            try
            {
                //Creación del la tabla de datos maestros de activo fijos.
                oUserTablesMD = (SAPbobsCOM.UserTablesMD)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
                if (oUserTablesMD.GetByKey(sNombreTabla) == false)
                {
                    oUserTablesMD.TableName = sNombreTabla;
                    oUserTablesMD.TableDescription = sDescripcion;
                    oUserTablesMD.TableType = uTipo;
                    ret = oUserTablesMD.Add();
                    if (ret != 0)
                    {
                        Conexion_SBO.m_oCompany.GetLastError(out ret, out errMsg);
                        Msj_Appl.Errores(8, "CargarTabla -> " + errMsg);
                    }

                }

                Comunes.FuncionesComunes.LiberarObjetoGenerico(oUserTablesMD);


            }
            catch (Exception e)
            {

            }
        }
        /// <summary>
        /// Funcion que permite cargar los campos necesarios en sus tablas respectivas
        /// </summary>
        private static void CargarCampos()
        {
            try
            {                 
                //Campos de usarios para el emisor  
                CreaCampoMD("OADM", "SEI_GREM", "Giro del Emisor", 80, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_NSUC", "Nombre Sucursal", 20, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_CSUC", "Codigo Sucursal", 9, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_ACTEO", "Actividad Economica", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_CISUC", "Código Interno Sucursal", 5, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_RENV", "Rut de Enviador", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_FRES", "Fecha de Resolucion", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_NRES", "Numero de resolucion", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("OADM", "SEI_USERF", "Usuario Integrador Febos", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("OADM", "SEI_PASSF", "Password Integrador Febos", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_CRESII", "Correos de Rechazo SII", 250, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_TOKNF3", "Token F3", 120, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                ValorValido[] valoresMRut = new ValorValido[] { new ValorValido("SI", "SI"), new ValorValido("NO", "NO") };
                CreaCampoMD("OADM", "SEI_MULTIRUT", "Multi Rut", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "NO", valoresMRut, null);
                
                CreaCampoMD("OADM", "SEI_CRECLI", "Correos de Rechazo Cliente", 250, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_OFISII", "Oficina SII", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_PREF", "Prefijo FEL", 11, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                //Campos para ambiente Febos
                ValorValido[] valoresFebos = new ValorValido[] { new ValorValido("1", "https://api.febos.cl/produccion"), new ValorValido("2", "https://api.febos.cl/certificacion") };
                CreaCampoMD("OADM", "SEI_AMBF3", "Ambiente Febos", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, valoresFebos, null);
                //Campos para envio automatico
                ValorValido[] valoresENVIO = new ValorValido[] { new ValorValido("S", "SI"), new ValorValido("N", "NO") };
                CreaCampoMD("OADM", "SEI_ENVAUTO", "Envio Automatico Doc.", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "S", valoresENVIO, null);

                CreaCampoMD("OADM", "SEI_FACELE_URL", "URL FACELE", 150, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_FACELE_USER", "Usuario FACELE", 80, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OADM", "SEI_FACELE_PASS", "Password FACELE", 80, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //Campos para tipo de lineas
                ValorValido[] valoresTipoDetalle = new ValorValido[]
                {
                    new ValorValido("1", "Sin Linea de texto"),
                    new ValorValido("2", "Linea de Texto Final"),
                    new ValorValido("3", "Intercalado (Articulo-Texto)")
                };
                CreaCampoMD("OADM", "SEI_TIDETA", "Tipo de detalles DTE", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "1", valoresTipoDetalle, null);

                //Campo para las referencias automaticas
                CreaCampoMD("OADM", "SEI_AREF", "Referencias Auto.", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "N", valoresENVIO, null);

                //Campos de usuario para el receptor
                CreaCampoMD("OCRD", "SEI_GNRP", "Giro del negocio Receptor", 40, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //Campos de usuario para el detalle de las facturas.
                CreaCampoMD("INV1", "SEI_IDEX", "Indicador de exención", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("INV1", "SEI_CODMIN", "Tipo Codigo (Mineras)", 5, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("INV1", "SEI_ITEMIN", "Código Item (Mineras)", 5, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //Campo Personalizados - Trasnporte - Solo para guia de despacho o entrega
                //CreaCampoMD("OINV", "SEI_TTRP", "Tipo de Transporte", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_PTT", "Patente", 7, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_RTCH", "Rut Chofer", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_RTTR", "Rut Transportista", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_NCHF", "Nombre Chofer", 15, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("OINV", "SEI_FEOC", "Fecha Orden de Compra", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                //campos Sucursales
                CreaCampoMD("OBPL", "SEI_TOKNF3", "Token F3", 120, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OBPL", "SEI_GREM", "Giro del Emisor", 80, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OBPL", "SEI_OFISII", "Oficina SII", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OBPL", "SEI_ACTEO", "Actividad Economica", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OBPL", "SEI_TELEFONO", "Telefono", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OBPL", "SEI_EMAIL", "Email", 120, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                
                ValorValido[] op = new ValorValido[] { new ValorValido("S", "SI"), new ValorValido("N", "NO") };
                CreaCampoMD("OBPL", "SEI_FEB_HAB", "Habilitado Febos", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO,"N", op, null);

                #region comentado siempre
                //descomentados para nota de Debito
                //CreaCampoMD("OINV", "SEI_DDES", "Dirección Destino", 20, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("OINV", "SEI_CDES", "Comuna Destino", 15, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("OINV", "SEI_CIDES", "Ciudad Destino", 15, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);               
                #endregion

                //Validar Impresion documento
                ValorValido[] valoresIMP = new ValorValido[] { new ValorValido("0", "No Impreso"), new ValorValido("1", "Impreso") };
                CreaCampoMD("OINV", "SEI_IMPR", "Documento Impreso", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresIMP, null);
                ////Campo para tabla de equivalencia Condiciones de pago
                ////CreaCampoMD("@SEI_CPAG", "SEI_CPSII", "Condición Pago SII", 2, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                ////Otros campos Guia de despacho

                ValorValido[] valoresTPDES = new ValorValido[]
                { new ValorValido("", "Despacho por cuenta del emisor a instalaciones del cliente"),
                  new ValorValido("1", "Despacho por cuenta del receptor del documento (cliente o vendedor en caso de Facturas de compra.)"),
                  new ValorValido("2", "Despacho por cuenta del emisor a instalaciones del cliente"),
                  new ValorValido("3", "Despacho por cuenta del emisor a otras instalaciones (Ejemplo: entrega en Obra)")
                };
                CreaCampoMD("ODLN", "SEI_TDES", "Tipo de Despacho", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresTPDES, null);

                ValorValido[] valoresINTR = new ValorValido[]
                { new ValorValido("1", "Operación constituye venta"),
                  new ValorValido("2", "Ventas por efectuar"),
                  new ValorValido("3", "Consignaciones"),
                  new ValorValido("4", "Entrega gratuita"),
                  new ValorValido("5", "Traslados internos"),
                  new ValorValido("6", "Otros traslados no venta"),
                  new ValorValido("7", "Guía de devolución"),
                  new ValorValido("8", "Traslados para exportacion")};
                CreaCampoMD("ODLN", "SEI_ITRS", "Indicador de Traslado", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "1", valoresINTR, null);

                ValorValido[] valoresISER = new ValorValido[]
                { new ValorValido("", "Factura de Servicios. (en caso de Factura de Exportación: Servicios calificados como tal por Aduana)"),
                  new ValorValido("1", "Factura de servicios periódicos domiciliarios"),
                  new ValorValido("2", "Factura de otros servicios periódicos"),
                  new ValorValido("3", "Factura de Servicios. (en caso de Factura de Exportación: Servicios calificados como tal por Aduana)"),
                  new ValorValido("4", "Servicios de Hotelería"),
                  new ValorValido("5", "Servicio de Transporte Terrestre Internacional")
                };
                CreaCampoMD("ODLN", "SEI_ISER", "Indicador de Servicio", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresISER, null);
                ValorValido[] valoresISERB = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("1", "Boleta de servicios periodicos"),
                  new ValorValido("2", "Boleta de servicios periodicos domiciliarios"),
                  new ValorValido("3", "Boletas de ventas y servicios"),
                  new ValorValido("4", "Boleta de Espectáculo emitidapor cuenta de Terceros")
                };
                CreaCampoMD("ODLN", "SEI_ISERB", "Indicador de Servicio Boleta", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresISERB, null);
                CreaCampoMD("OSTA", "SEI_COIM", "Código de Impuesto SII", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                //Campos de referencia Para nota de credito y debito
                ValorValido[] valoresYN = new ValorValido[]
                { new ValorValido("Y", "Sí"),
                  new ValorValido("N", "No")
                };
                CreaCampoMD("OSTA", "SEI_NREC", "Impuesto No Recuperable", 1, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresYN, null);

                //Campos en la tabla de Codigo de Impuesto - CIMA
                CreaCampoMD("@SEI_CIMA", "SEI_COIM", "Código de Impuesto SII", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("@SEI_CIMA", "SEI_RATE", "Tasa de Impuesto SII", 10, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //Campo para las referencias de la notas de debito.

                ValorValido[] valoresINREF = new ValorValido[]
                { new ValorValido("30", "Factura"),
                  new ValorValido("32", "FV Bien Serv no afec o ex IVA"),
                  new ValorValido("33", "Factura Electrónica"),
                  new ValorValido("34", "F No Afecta o Exen Elect"),
                  new ValorValido("46", "Factura de Compra Electrónica"),
                  new ValorValido("50", "Guía de Despacho"),
                  new ValorValido("52", "Guía de Despacho Electrónica"),
                  new ValorValido("55", "Nota de Débito"),
                  new ValorValido("56", "Nota de Débito Electrónica"),
                  new ValorValido("60", "Nota de Crédito"),
                  new ValorValido("61", "Nota de Crédito Electrónica"),
                  new ValorValido("110", "Factura de Exportación Electrónica"),
                  new ValorValido("111", "Nota de Crédito de Exportación Electrónica"),
                  new ValorValido("112", "Nota de Débito de Exportación Electrónica"),
                  new ValorValido("801", "Orden de Compra"),
                  new ValorValido("802", "Nota de Pedido"),
                  new ValorValido("803", "Contrato"),
                  new ValorValido("HES", "HES"),
                  new ValorValido("OV", "OV")
                };

                //Campos de referencia Para nota de credito y debito
                ValorValido[] valoresCORE = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("1", "Anula documento de referencia"),
                  new ValorValido("2", "Corrige texto documento de refencia"),
                  new ValorValido("3", "Corrige montos")
                };

                CreaCampoMD("OINV", "SEI_INREF", "Indicador Referencia 1", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresINREF, null);
                CreaCampoMD("OINV", "SEI_FOREF", "Folio Referencia 1", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEREF", "Fecha Referencia 1", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("ORIN", "SEI_CREF", "Código Referencia 1", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresCORE, null);
                CreaCampoMD("OINV", "SEI_RAREF", "Razon Referencia 1", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                CreaCampoMD("OINV", "SEI_INREF2", "Indicador Referencia 2", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresINREF, null);
                CreaCampoMD("OINV", "SEI_FOREF2", "Folio Referencia 2", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEREF2", "Fecha Referencia 2", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("ORIN", "SEI_CREF2", "Código Referencia 2", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresCORE, null);
                CreaCampoMD("OINV", "SEI_RAREF2", "Razon Referencia 2", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                CreaCampoMD("OINV", "SEI_INREF3", "Indicador Referencia 3", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresINREF, null);
                CreaCampoMD("OINV", "SEI_FOREF3", "Folio Referencia 3", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEREF3", "Fecha Referencia 3", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("ORIN", "SEI_CREF3", "Código Referencia 3", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresCORE, null);
                CreaCampoMD("OINV", "SEI_RAREF3", "Razon Referencia 3", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                CreaCampoMD("OINV", "SEI_INREF4", "Indicador Referencia 4", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresINREF, null);
                CreaCampoMD("OINV", "SEI_FOREF4", "Folio Referencia 4", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEREF4", "Fecha Referencia 4", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("ORIN", "SEI_CREF4", "Código Referencia 4", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresCORE, null);
                CreaCampoMD("OINV", "SEI_RAREF4", "Razon Referencia 4", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                CreaCampoMD("OINV", "SEI_INREF5", "Indicador Referencia 5", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "", valoresINREF, null);
                CreaCampoMD("OINV", "SEI_FOREF5", "Folio Referencia 5", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEREF5", "Fecha Referencia 5", 10, SAPbobsCOM.BoFieldTypes.db_Date, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("ORIN", "SEI_CREF5", "Código Referencia 5", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresCORE, null);
                CreaCampoMD("OINV", "SEI_RAREF5", "Razon Referencia 5", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                //Campos para la trasferencias de stock
                //CreaCampoMD("OWTR", "SEI_TOTALDOC", "Total de documento", 19, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Sum, SAPbobsCOM.BoYesNoEnum.tNO, null, null,null);
                //CreaCampoMD("OWTR", "Au_BodDestino", "Bodega", 8, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("WTR1", "Au_Cant", "Cantidad", 19, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Quantity, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("WTR1", "Au_PrVtaLista", "", 19, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Sum, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                //CreaCampoMD("WTR1", "SEI_LNTOTAL", "Total Linea", 19, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Sum, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                ////Campos de Usuarios de parametrizaciones
                //CreaCampoMD("SEI_PARM", "SEI_RARH", "Ruta archivo SII", 100, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_FEBOSID", "Febos Id", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_TBULTOS", "Total Bultos", 18, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                //Campos para alamcenar el detalle unico a capturar en la Solicitud de Transferencia de Stock: Name, UnitPrice, LineTotal
                CreaCampoMD("OINV", "SEI_Name", "Art. Nombre", 80, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_UnitPrice", "Art. Precio Unitario", 18, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Price, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
                CreaCampoMD("OINV", "SEI_LineTotal", "Art. Total", 18, SAPbobsCOM.BoFieldTypes.db_Float, SAPbobsCOM.BoFldSubTypes.st_Price, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);

                CreaCampoMD("OINV", "SEI_PAISRECEPTOR", "País Receptor", 30, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, "SEI_CODPAIS");
                CreaCampoMD("OINV", "SEI_PAISDESTINO", "País Destino", 30, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, "SEI_CODPAIS");

                CreaCampoMD("OINV", "SEI_PUERTOEMB", "Puerto Embarque", 30, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, "SEI_CODPUERTO");
                CreaCampoMD("OINV", "SEI_PUERTODESEMB", "Puerto Desembarque", 30, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, "SEI_CODPUERTO");

                ValorValido[] valoresViaTransporte = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("1", "MARITIMA, FLUVIAL Y LACUSTRE"),
                  new ValorValido("4", "AEREO"),
                  new ValorValido("5", "POSTAL"),
                  new ValorValido("6", "FERROVIARIO"),
                  new ValorValido("7", "CARRETERO/TERRESTRE"),
                  new ValorValido("8", "OLEODUCTOS, GASODUCTOS"),
                  new ValorValido("9", "TENDIDO ELECTRICO (AEREO,SUBT)"),
                  new ValorValido("10", "OTRA")
                };
                CreaCampoMD("OINV", "SEI_VIATRANSPORTE", "Via Transporte", 2, SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresViaTransporte, null);

                ValorValido[] valoresClausula = new ValorValido[]
                { new ValorValido("0", ""),
                    new ValorValido("1", "CIF"),
                    new ValorValido("2", "CFR"),
                    new ValorValido("3", "EXW"),
                    new ValorValido("4", "FAS"),
                    new ValorValido("5", "FOB"),
                    new ValorValido("6", "S/CL"),
                    new ValorValido("8", "OTROS"),
                    new ValorValido("9", "DDP"),
                    new ValorValido("10", "FCA"),
                    new ValorValido("11", "CPT"),
                    new ValorValido("12", "CIP"),
                    new ValorValido("17", "DAT"),
                    new ValorValido("18", "DAP")
                };
                CreaCampoMD("OINV", "SEI_CLAUSULAV", "Clausula Venta", 2, SAPbobsCOM.BoFieldTypes.db_Numeric, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresClausula, null);

                //Campos para la trasferencias de stock
                ValorValido[] valoresIND = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("52", "Guia de Despacho Electronica"),
                  new ValorValido("50", "Guia de Despacho")
                };
                CreaCampoMD("OWTR", "SEI_IND", "Indicadores", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "52", valoresIND, null);

                ValorValido[] valoresTTCOMPRA = new ValorValido[]
                {   new ValorValido("0", ""),
                    new ValorValido("1", "Compras del Giro"),
                    new ValorValido("2", "Compras en Supermercados o similares"),
                    new ValorValido("3", "Adquisición Bien Raíz"),
                    new ValorValido("4", "Compra Activo Fijo"),
                    new ValorValido("5", "Compra con IVA Uso Común"),
                    new ValorValido("6", "Compra sin derecho a Crédito"),
                    new ValorValido("7", "Compra que no corresponde incluir")
                };
                CreaCampoMD("OINV", "SEI_TTCOMPRA", "Tipo de Transacción de Compra", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresTTCOMPRA, null);

                ValorValido[] valoresTTVENTA = new ValorValido[]
                {   new ValorValido("0", ""),
                    new ValorValido("1", "Ventas del Giro"),
                    new ValorValido("2", "Venta Activo Fijo"),
                    new ValorValido("3", "Venta Bien Raíz")
                };
                CreaCampoMD("OINV", "SEI_TTVENTA", "Tipo de Transacción de Venta ", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresTTVENTA, null);

                ValorValido[] valoresMVenta = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("1", "A FIRME - FIRME"),
                  new ValorValido("2", "BAJO CONDICION - BAJO COND"),
                  new ValorValido("3", "EN CONSIGNACION LIBRE - CONS-LIBRE"),
                  new ValorValido("4", "EN CONSIGNACION CON UN MINIMO A FIRME - COND-M.F."),
                  new ValorValido("9", "SIN PAGO - SIN PAGO")
                };
                CreaCampoMD("OINV", "SEI_MVENTA", "Modalidad de Venta ", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresMVenta, null);

                ValorValido[] valoresEstadoSII = new ValorValido[]
                { new ValorValido("0", ""),
                  new ValorValido("1", "Pendiente de envío al SII"),
                  new ValorValido("2", "Enviado al SII"),
                  new ValorValido("3", "Error al enviar"),
                  new ValorValido("4", "Aceptado por el SII"),
                  new ValorValido("5", "Aceptado con reparos por el SII"),
                  new ValorValido("6", "Rechazado por el SII"),
                  new ValorValido("7", "Pendiente de consulta en el SII"),
                  new ValorValido("8", "Error al consultar en el SII"),
                  new ValorValido("9", "Ensobrado")
                };
                CreaCampoMD("OINV", "SEI_ESTDOC", "Estado Documento SII ", 3, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, "0", valoresEstadoSII, null);

            }
            catch (Exception e)
            {
                Msj_Appl.Errores(13, "Carga de Campo de Usuario" + e.Message);
            }
        }
        private static void CrearCampoUsuarioFEL()
        {
            try
            {
                CreaCampoMD("OADM", "SEI_FELUSER", "Usuario FEL", 50, SAPbobsCOM.BoFieldTypes.db_Alpha, SAPbobsCOM.BoFldSubTypes.st_None, SAPbobsCOM.BoYesNoEnum.tNO, null, null, null);
            }
            catch (Exception e)
            {
                Msj_Appl.Errores(13, "Carga de Campo de Usuario" + e.Message);
            }
        }

        /// <summary>
        /// Funcion que permite cargar las UDO necesarias del Addon
        /// </summary>

        /// <summary>
        /// Funcion que permite crear los campos sus respectivas tablas
        /// </summary>
        /// <param name="nombretabla">Se especifica la tabla del campo a crear</param>
        /// <param name="nombrecampo">Se especifica el campo a crear</param>
        /// <param name="descripcion">Se especifica la descripción del campo a crear</param>
        /// <param name="longitud">Se especifica la longitud del campo a crear</param>
        /// <param name="tipo">Se especifica el tipo de dato del campo </param>
        /// <param name="subtipo">Se especifica el subtipo de dato del campo. Solo apliaca para tipo de datos Float</param>
        public static void CreaCampoMD(String nombretabla, String nombrecampo, String descripcion, int longitud, SAPbobsCOM.BoFieldTypes tipo, SAPbobsCOM.BoFldSubTypes subtipo, SAPbobsCOM.BoYesNoEnum mandatory, String defaultValue, ValorValido[] valores, String linkTable)
        {
            SAPbobsCOM.UserFieldsMD oUserFieldsMD = null;
            try
            {
                oUserFieldsMD = (SAPbobsCOM.UserFieldsMD)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                oUserFieldsMD.TableName = nombretabla;//Se obtiene el nombre de la tabla de usario
                oUserFieldsMD.Name = nombrecampo;//Se asigna el nombre del campo de usuario
                oUserFieldsMD.Description = descripcion;//Se asigna una descripcion al campo de usuario
                oUserFieldsMD.Mandatory = mandatory;
                if (longitud > 0)
                {
                    oUserFieldsMD.EditSize = longitud;//Se define una longitud al campo de usuario
                }
                oUserFieldsMD.Type = tipo;//Se asigna el tipo de dato al campo de usuario
                oUserFieldsMD.SubType = subtipo;

                if (valores != null && valores.Length > 0)
                {
                    foreach (ValorValido vv in valores)
                    {
                        oUserFieldsMD.ValidValues.Value = vv.valor;
                        oUserFieldsMD.ValidValues.Description = vv.descripcion;
                        oUserFieldsMD.ValidValues.Add();
                    }
                }

                if (defaultValue != null) oUserFieldsMD.DefaultValue = defaultValue;

                oUserFieldsMD.LinkedTable = linkTable;

                ret = oUserFieldsMD.Add();//Se agrega el campo de usuario

                if (ret != 0 && ret != -2035 && ret != -5002)
                {
                    Conexion_SBO.m_oCompany.GetLastError(out ret, out errMsg);
                    Msj_Appl.Errores(8, "CargarCampo -> " + errMsg);
                }

                Comunes.FuncionesComunes.LiberarObjetoGenerico(oUserFieldsMD);
            }
            catch (Exception e)
            {

            }
            finally
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserFieldsMD);
                oUserFieldsMD = null;
                GC.Collect();
            }
        }
        /// <summary>
        /// Funcion que permite crear las UDO tanto de AF como de Grupo de AF
        /// </summary>
        /// <param name="sNombreTablaPadre">Se especifica el nombre de la tabla padre de la UDO</param>
        /// <param name="sNombreTablaHijo">Se especifica el nombre de la tabla hijo de la UDO</param>
        /// <param name="sCodigoUDO">Se especifica el Codigo de Objeto de la UDO</param>
        /// <param name="sNameUDO">Se especifica el nombre del Objeto de la UDO</param>
        public static void CreaUDOMD(string sNombreTablaPadre, String sNombreTablaHijo, String sCodigoUDO, String sNameUDO)
        {
            try
            {
                SAPbobsCOM.UserObjectsMD oUserObjectMD = null;
                oUserObjectMD = ((SAPbobsCOM.UserObjectsMD)(Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD)));
                oUserObjectMD.CanCancel = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.CanClose = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.CanDelete = SAPbobsCOM.BoYesNoEnum.tNO;
                oUserObjectMD.CanFind = SAPbobsCOM.BoYesNoEnum.tYES;
                oUserObjectMD.CanYearTransfer = SAPbobsCOM.BoYesNoEnum.tYES;               
                oUserObjectMD.TableName = sNombreTablaPadre;
                //oUserObjectMD.ChildTables.TableName = sNombreTablaHijo;
                oUserObjectMD.Code = sCodigoUDO;
                oUserObjectMD.ManageSeries = SAPbobsCOM.BoYesNoEnum.tYES;
                oUserObjectMD.Name = sNameUDO;
                oUserObjectMD.ObjectType = SAPbobsCOM.BoUDOObjType.boud_Document;
                //oUserObjectMD.FormSRF = "GrupoActivoFijo";
                //string sPath = null;
                //sPath = System.IO.Directory.GetParent(Application.StartupPath).ToString();
                //sPath = System.IO.Directory.GetParent(sPath).ToString() + "\\";
                //oUserObjectMD.FormSRF = sPath + "Formularios\\" + "GrupoActivoFijo.srf";

                ret = oUserObjectMD.Add();

                if (ret != 0 && ret != -2035 )
                {
                    Conexion_SBO.m_oCompany.GetLastError(out ret, out errMsg);
                    Comunes.Msj_Appl.Errores(19, "CargarUDO()-> " + errMsg);
                }
                else
                {
                    Comunes.Msj_Appl.Exitos(4, "CargarUDO()");
                }
                oUserObjectMD = null;
                GC.Collect();
            }
            catch (Exception e)
            {
            }
        }

        public class ValorValido
        {
            public String valor;
            public String descripcion;

            public ValorValido(String valor, String descripcion)
            {
                this.valor = valor;
                this.descripcion = descripcion;
            }
        }

        public static Boolean ValidaUsuarioFEL()
        {
            String QueryVeriUsuarioFEL = "";
            SAPbobsCOM.Recordset oRec = null;
            Boolean respuesta = true;

            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                QueryVeriUsuarioFEL = "SELECT \"U_SEI_FELUSER\" FROM OADM";
                oRec.DoQuery(QueryVeriUsuarioFEL);

                if (oRec.Fields.Item(0).Value.ToString().Equals(Conexion_SBO.m_oCompany.UserName))
                {
                    respuesta = true;
                }
                else
                {
                    respuesta = false;
                }
            }
            catch (Exception ex)
            {
                FuncionesComunes.LiberarObjetoGenerico(oRec);
                return false;
            }
            finally
            {
                FuncionesComunes.LiberarObjetoGenerico(oRec);
            }

            return respuesta;
        }

        #endregion
    }
}
