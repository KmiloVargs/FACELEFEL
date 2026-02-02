using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using FacturacionElectonicaSBO.Conexiones;
using System.Globalization;
using System.Collections;
using SAPbouiCOM;

namespace FacturacionElectonicaSBO.ClaseFormulario
{
    static  class SEI_FormAmbienteFebos
    {
        static SAPbobsCOM.Recordset oRec = null;
        public static String urlFebos = String.Empty;
        public static String tokenFebos = String.Empty;
        public static String urlFebosCompleta = String.Empty;
        public static String rutEmpresa = String.Empty;
        public static String prefijo = String.Empty;
        static String query = String.Empty;
        public static String razonSocial = String.Empty;
        public static bool SeDebeMoverBotones = false;
        public static bool MultiRut = false;
        public static List<MBranch> razonesSociales = new List<MBranch>();
        public static string urlFacele;
        public static string userFacele;
        public static string passFacele;


        public static void obtenerTokenAmbiente() {
            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                query = @"SELECT ""U_SEI_AMBF3"",""U_SEI_TOKNF3"",REPLACE(""TaxIdNum"",'.',''),""U_SEI_PREF"",""CompnyName"",""U_SEI_MULTIRUT"",""U_SEI_FACELE_URL"",""U_SEI_FACELE_USER"",""U_SEI_FACELE_PASS"" FROM OADM";
                 
                oRec.DoQuery(query);

                if (!oRec.EoF)
                {
                    urlFebos = oRec.Fields.Item(0).Value.ToString();
                    tokenFebos = oRec.Fields.Item(1).Value.ToString();
                    rutEmpresa = oRec.Fields.Item(2).Value.ToString();
                    prefijo = oRec.Fields.Item(3).Value.ToString();
                    razonSocial = oRec.Fields.Item(4).Value.ToString();
                    MultiRut = oRec.Fields.Item(5).Value.ToString() == "SI" ? true : false;
                    urlFacele = oRec.Fields.Item(6).Value.ToString();
                    userFacele = oRec.Fields.Item(7).Value.ToString();
                    passFacele = oRec.Fields.Item(8).Value.ToString();

                    if (urlFebos.Equals("1"))
                    {
                        urlFebosCompleta = "https://api.febos.cl/produccion/";
                    }
                    else if (urlFebos.Equals("2"))
                    {
                        urlFebosCompleta = "https://api.febos.cl/certificacion/";

                        //urlFebosCompleta = "https://api-tls-test.febos.cl/certificacion/";
                    }

                }

                SeDebeMoverBotones = Conexion_SBO.m_oCompany.Version < 1000170 ? false : true;
                if (MultiRut)
                {
                    oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    query = @"SELECT ""BPLId"", ""BPLName"", REPLACE(""TaxIdNum"",'.',''), ""U_SEI_TOKNF3"" , ""U_SEI_GREM"", ""U_SEI_TELEFONO"", ""U_SEI_EMAIL"", ""U_SEI_FEB_HAB"",""U_SEI_OFISII"", ""U_SEI_ACTEO"" FROM OBPL ";


                    oRec.DoQuery(query);
                    while (!oRec.EoF)
                    {
                        razonesSociales.Add(new MBranch() { 
                            Id = int.Parse(oRec.Fields.Item(0).Value.ToString()), 
                            Nombre = oRec.Fields.Item(1).Value.ToString(),
                            Rut = oRec.Fields.Item(2).Value.ToString(),
                            TokenF3 = oRec.Fields.Item(3).Value.ToString(),
                            Giro = oRec.Fields.Item(4).Value.ToString(),
                            Telefono = oRec.Fields.Item(5).Value.ToString(),
                            EMail = oRec.Fields.Item(6).Value.ToString(),
                            Habilitado = (oRec.Fields.Item(7).Value.ToString() == "S" ? true : false),
                            OficinaSII = oRec.Fields.Item(8).Value.ToString(),
                            ActividadEconomica = oRec.Fields.Item(9).Value.ToString()
                        });
                        oRec.MoveNext();
                    }
                }
            }
            catch (Exception e)
            {
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(e.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                Comunes.FuncionesComunes.LiberarObjetoGenerico(oRec);
            }

        }
    }

    public class MBranch
    {
        public int Id { get; set; }
        public string Rut { get; set; }
        public string Nombre { get; set; }
        public string TokenF3 { get; set; }
        public string Giro { get; set; }
        public string Telefono { get; set; }
        public string EMail { get; set; }
        public bool Habilitado { get; set; }
        public string OficinaSII { get; set; }
        public string ActividadEconomica { get; set; }
    }
}
