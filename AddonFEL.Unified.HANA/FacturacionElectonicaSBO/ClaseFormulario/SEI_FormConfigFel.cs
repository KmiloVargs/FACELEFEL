using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Collections;
using System.Xml.Linq;
using System.Windows.Forms;
using System.Threading;
using System.Data.SqlClient;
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

using System.Diagnostics;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    public class SEI_FormConfigFel
    {
        public static SAPbouiCOM.Form oForm = null;
        public static ResultMessage result = new ResultMessage();
        private static String TokenConfig;
        private static String AmbienteConfig;


        public SEI_FormConfigFel(String FormUID)
        {
            CargarXML();
            traerDatos();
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
                xml = xml + "Formularios\\" + "FormConfigFel.srf";
                oXmlDoc.Load(xml);

                string sXML = oXmlDoc.InnerXml.ToString();
                Conexion_SBO.m_SBO_Appl.LoadBatchActions(ref sXML);
                Conexion_SBO.m_SBO_Appl.Forms.Item("SEI_CONFEL").Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE;
            }

            catch (Exception ex)
            {

                result = Msj_Appl.Errores(14, "CargarXML > SEI_FormConfigFel.cs " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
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
                    if (pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
                    {
                        oForm = Conexion_SBO.m_SBO_Appl.Forms.Item(FormUID);

                        if (pVal.ItemUID.Equals("Item_1"))
                        {
                            guardarDatos(pVal);
                        }
                        else if (pVal.ItemUID.Equals("Item_12"))
                        {
                            AbrirCarpetaTxt();
                        }
                        else if (pVal.ItemUID.Equals("Item_20"))
                        {
                            GeneraTXTPrueba();
                        }
                    }
                }
            }
            catch(Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        static private void traerDatos()
        {
            oForm = Conexion_SBO.m_SBO_Appl.Forms.GetForm("SEI_CONFEL", 1);
            SAPbobsCOM.Recordset oRec = null;

            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                Boolean isHana = Conexion_SBO.m_oCompany.DbServerType.Equals(SAPbobsCOM.BoDataServerTypes.dst_HANADB);
                SAPbouiCOM.EditText oEditTextRut = (SAPbouiCOM.EditText)oForm.Items.Item("Item_22").Specific;
                SAPbouiCOM.EditText oEditGiro = (SAPbouiCOM.EditText)oForm.Items.Item("Item_4").Specific;
                SAPbouiCOM.EditText oEditActeco = (SAPbouiCOM.EditText)oForm.Items.Item("Item_6").Specific;
                SAPbouiCOM.EditText oEditDireccion = (SAPbouiCOM.EditText)oForm.Items.Item("Item_24").Specific;
                SAPbouiCOM.EditText oEditComuna = (SAPbouiCOM.EditText)oForm.Items.Item("Item_26").Specific;
                SAPbouiCOM.EditText oEditCiudad = (SAPbouiCOM.EditText)oForm.Items.Item("Item_28").Specific;
                SAPbouiCOM.EditText oEditOficinaSII = (SAPbouiCOM.EditText)oForm.Items.Item("Item_14").Specific;
                SAPbouiCOM.ComboBox oComboEnvioAutomatico = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_16").Specific;
                SAPbouiCOM.ComboBox oComboTipoDetalle = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_18").Specific;
                SAPbouiCOM.EditText oEditCorreoRechazoCliente = (SAPbouiCOM.EditText)oForm.Items.Item("Item_35").Specific;
                SAPbouiCOM.EditText oEditCorreoRechazoSii = (SAPbouiCOM.EditText)oForm.Items.Item("Item_32").Specific;
                SAPbouiCOM.ComboBox oComboAmbienteFebos = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_8").Specific;
                SAPbouiCOM.EditText oEditTokenF3 = (SAPbouiCOM.EditText)oForm.Items.Item("Item_10").Specific;
                SAPbouiCOM.EditText oEditPrefijo = (SAPbouiCOM.EditText)oForm.Items.Item("Item_11").Specific;
                SAPbouiCOM.ComboBox oComboReferenciasAutomatica = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_43").Specific;

                String Query = @"SELECT         T0.""TaxIdNum"",      /*00*/
                                                T0.""U_SEI_GREM"",    /*01*/
                                                T0.""U_SEI_ACTEO"",   /*02*/
                                                T1.""Street"",        /*03*/
                                                T1.""County"",        /*04*/
                                                T1.""City"",          /*05*/
                                                T0.""U_SEI_OFISII"",  /*06*/
                                                T0.""U_SEI_ENVAUTO"", /*07*/
                                                T0.""U_SEI_TIDETA"",  /*08*/
                                                T0.""U_SEI_CRECLI"",  /*09*/
                                                T0.""U_SEI_CRESII"",  /*10*/
                                                T0.""U_SEI_AMBF3"",   /*11*/
                                                T0.""U_SEI_TOKNF3"",  /*12*/
                                                T0.""U_SEI_PREF"",    /*13*/
                                                T0.""U_SEI_AREF""     /*14*/
                                         FROM OADM T0, ADM1 T1";

                
                oRec.DoQuery(Query);

                if (!oRec.EoF)
                {
                    oEditTextRut.Value = oRec.Fields.Item(0).Value.ToString(); 
                    oEditGiro.Value = oRec.Fields.Item(1).Value.ToString(); 
                    oEditActeco.Value = oRec.Fields.Item(2).Value.ToString(); 
                    oEditDireccion.Value = oRec.Fields.Item(3).Value.ToString(); 
                    oEditComuna.Value = oRec.Fields.Item(4).Value.ToString(); 
                    oEditCiudad.Value = oRec.Fields.Item(5).Value.ToString(); 
                    oEditOficinaSII.Value = oRec.Fields.Item(6).Value.ToString(); 

                    if (!String.IsNullOrEmpty(oRec.Fields.Item(7).Value.ToString()))
                    {
                        oComboEnvioAutomatico.Select(oRec.Fields.Item(7).Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                    }

                    if (!String.IsNullOrEmpty(oRec.Fields.Item(8).Value.ToString()))
                    {
                        oComboTipoDetalle.Select(oRec.Fields.Item(8).Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                    }

                    oEditCorreoRechazoCliente.Value = oRec.Fields.Item(9).Value.ToString();
                    oEditCorreoRechazoSii.Value = oRec.Fields.Item(10).Value.ToString();

                    if (!String.IsNullOrEmpty(oRec.Fields.Item(11).Value.ToString()))
                    {
                        oComboAmbienteFebos.Select(oRec.Fields.Item(11).Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                        AmbienteConfig = oRec.Fields.Item(11).Value.ToString();
                    }

                    oEditTokenF3.Value = oRec.Fields.Item(12).Value.ToString();
                    TokenConfig = oRec.Fields.Item(12).Value.ToString();

                    oEditPrefijo.Value = oRec.Fields.Item(13).Value.ToString();

                    if (!String.IsNullOrEmpty(oRec.Fields.Item(14).Value.ToString()))
                    {
                        oComboReferenciasAutomatica.Select(oRec.Fields.Item(14).Value.ToString(), SAPbouiCOM.BoSearchKey.psk_ByValue);
                    }
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        static private void guardarDatos(SAPbouiCOM.ItemEvent pval)
        {
            oForm = Conexion_SBO.m_SBO_Appl.Forms.GetForm(pval.FormTypeEx, pval.FormTypeCount);
            String mensajeActualizar = String.Empty;
            SAPbobsCOM.Recordset oRec = null;

            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                Boolean isHana = Conexion_SBO.m_oCompany.DbServerType.Equals(SAPbobsCOM.BoDataServerTypes.dst_HANADB);
                SAPbouiCOM.EditText oEditGiro = (SAPbouiCOM.EditText)oForm.Items.Item("Item_4").Specific;
                String v_Giro = oEditGiro.Value;

                if (v_Giro.Length > 80)
                {
                    v_Giro = v_Giro.Substring(0, 80);
                }

                SAPbouiCOM.EditText oEditActeco = (SAPbouiCOM.EditText)oForm.Items.Item("Item_6").Specific;
                SAPbouiCOM.EditText oEditOficinaSII = (SAPbouiCOM.EditText)oForm.Items.Item("Item_14").Specific;
                SAPbouiCOM.ComboBox oComboEnvioAutomatico = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_16").Specific;
                SAPbouiCOM.ComboBox oComboTipoDetalle = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_18").Specific;
                SAPbouiCOM.EditText oEditCorreoRechazoCliente = (SAPbouiCOM.EditText)oForm.Items.Item("Item_35").Specific;
                SAPbouiCOM.EditText oEditCorreoRechazoSii = (SAPbouiCOM.EditText)oForm.Items.Item("Item_32").Specific;
                SAPbouiCOM.ComboBox oComboAmbienteFebos = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_8").Specific;
                SAPbouiCOM.EditText oEditTokenF3 = (SAPbouiCOM.EditText)oForm.Items.Item("Item_10").Specific;
                SAPbouiCOM.EditText oEditPrefijo = (SAPbouiCOM.EditText)oForm.Items.Item("Item_11").Specific;
                SAPbouiCOM.ComboBox oComboReferenciasAutomatica = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_43").Specific;

                String Query = String.Format(@"UPDATE OADM
                                SET  ""U_SEI_GREM""   = '{0}',
	                                 ""U_SEI_ACTEO""  = '{1}',
	                                 ""U_SEI_OFISII"" = '{2}',
	                                 ""U_SEI_ENVAUTO""= '{3}',
	                                 ""U_SEI_TIDETA"" = '{4}',
	                                 ""U_SEI_CRECLI"" = '{5}',
	                                 ""U_SEI_CRESII"" = '{6}',
                                     ""U_SEI_AMBF3""  = '{7}',
                                     ""U_SEI_TOKNF3"" = '{8}',
                                     ""U_SEI_PREF""   = '{9}',
                                     ""U_SEI_AREF""   = '{10}'
                                     ",
                                      v_Giro,                            //0
                                      oEditActeco.Value,                 //1   
                                      oEditOficinaSII.Value,             //2
                                      oComboEnvioAutomatico.Value,       //3
                                      oComboTipoDetalle.Value,           //4
                                      oEditCorreoRechazoCliente.Value,   //5
                                      oEditCorreoRechazoSii.Value,       //6
                                      oComboAmbienteFebos.Value,         //7
                                      oEditTokenF3.Value,                //8
                                      oEditPrefijo.Value,                //9
                                      oComboReferenciasAutomatica.Value  //10
                                      );

               
                oRec.DoQuery(Query);

                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Datos actualizados", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                if (!oComboAmbienteFebos.Value.Equals(AmbienteConfig))
                {
                    mensajeActualizar = mensajeActualizar + "-Ambiente Febos" + "\n";
                }
                if (!oEditTokenF3.Value.Equals(TokenConfig))
                {
                    mensajeActualizar = mensajeActualizar + "-Token Febos" + "\n";
                }

                if (!String.IsNullOrEmpty(mensajeActualizar))
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Se ha actualizado: " + "\n" + mensajeActualizar + "Se debe reinicar Addon FEL para aplicar cambios.", 1);
                }            
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error al actualizar informacion: " + e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        static private void AbrirCarpetaTxt()
        {
            String ruta = String.Empty;

            try
            {

                if (SEI_FormAmbienteFebos.urlFebos.Equals("1"))
                {
                    //PROD
                    ruta = System.Configuration.ConfigurationManager.AppSettings["rutaArchivoPR"];
                }
                else if (SEI_FormAmbienteFebos.urlFebos.Equals("2"))
                {
                    //CERT
                    ruta = System.Configuration.ConfigurationManager.AppSettings["rutaArchivo"];
                }


                String fechactual = DateTime.Now.ToString();
                fechactual = fechactual.Replace("-", "").Replace(":", "").Replace(" ", "").Replace("/", "");

                String mesactual = DateTime.Now.ToString("yyyy-MM");
                ruta = ruta + "\\" + mesactual;

                Process.Start(ruta);
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Ruta: " + ruta +" - "+e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        static private void GeneraTXTPrueba()
        {
            try
            {
                SAPbouiCOM.ComboBox oTipoDocumento = (SAPbouiCOM.ComboBox)oForm.Items.Item("Item_38").Specific;
                SAPbouiCOM.EditText oDocEntry = (SAPbouiCOM.EditText)oForm.Items.Item("Item_39").Specific;
                int tipoDocumento = 0;
                int objectType;
                SAPbobsCOM.Documents oDoc = null;
                int DocEntry = 0;

                if (!String.IsNullOrEmpty(oTipoDocumento.Value))
                {
                    tipoDocumento = int.Parse(oTipoDocumento.Value);
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Error: Se debe ingresar Tipo Documento", 1);
                 //   Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error: Se debe ingresar Tipo Documento", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return;
                }

                if (!String.IsNullOrEmpty(oDocEntry.Value))
                {
                    DocEntry = Int32.Parse(oDocEntry.Value);
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Error: Se debe ingresar DocEntry", 1);
                   // Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error: Se debe ingresar DocEntry", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return;
                }


                switch (tipoDocumento)
                {
                    case 1:
                        objectType = 13;
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                        break;
                    case 2:
                        objectType = 14;
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oCreditNotes);
                        break;
                    case 3:
                        objectType = 15;
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oDeliveryNotes);
                        break;
                    case 4:
                        objectType = 67;
                        break;
                    default:
                        objectType = 13;
                        oDoc = (SAPbobsCOM.Documents)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices);
                        break;
                }

               Boolean docExiste= oDoc.GetByKey(DocEntry);

                if (docExiste)
                {
                    if (String.IsNullOrEmpty(oDoc.Indicator.ToString()))
                    {
                        Conexion_SBO.m_SBO_Appl.MessageBox("Error: Documento sin Indicador Financiero", 1);
                        return;
                    }

                    Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Generando documento local...", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    result = Utilidades.GeneraDteTest.ConstruirTest(DocEntry, oDoc.Indicator.ToString(), objectType, 0);

                    if (!result.Success)
                    {
                        Conexion_SBO.m_SBO_Appl.MessageBox("Error: " + result.Mensaje, 1);
                    }
                    else
                    {
                        Conexion_SBO.m_SBO_Appl.MessageBox(result.Mensaje, 1);
                    }
                }
                else
                {
                    Conexion_SBO.m_SBO_Appl.MessageBox("Error: Documento no existe.", 1);
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText("Error: " +e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }
    }
}
