using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;

namespace FacturacionElectonicaSBO.Comunes
{
    static class Config
    {
        static ResultMessage result = new ResultMessage();

        public static bool EnvioAutomatico()
        {
            String QueryEnvioAutomatico = "";
            SAPbobsCOM.Recordset oRec = null;
            Boolean respuesta = true;

            try
            {
                oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                QueryEnvioAutomatico = "SELECT \"U_SEI_ENVAUTO\" FROM OADM";
                oRec.DoQuery(QueryEnvioAutomatico);

                if (oRec.Fields.Item(0).Value.ToString().Equals("S"))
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
                result = Msj_Appl.Errores(14, "Config.Cs > EnvioAutomatico " + ex.Message);
                Conexion_SBO.m_SBO_Appl.StatusBar.SetText(result.Mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                return true;
            }
            finally
            {
                FuncionesComunes.LiberarObjetoGenerico(oRec);
            }

            return respuesta;
        }
    }
}
