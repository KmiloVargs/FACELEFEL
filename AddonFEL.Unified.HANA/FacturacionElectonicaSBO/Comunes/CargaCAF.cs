using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using FacturacionElectonicaSBO.Conexiones;
using FacturacionElectonicaSBO.Comunes;
using System.Xml;

namespace FacturacionElectonicaSBO.Comunes
{
    public class CargaCAF
    {


        //public static void CargarCaf(String data)
        //{
        //    long folioDesde;
        //    long folioHasta;
        //    SAPbobsCOM.IAdminInfo oAdminInfo = null;
        //    String rut = "";

        //    try
        //    {
        //        XmlDocument doc = new XmlDocument();
        //        doc.LoadXml(data);
        //        XmlNode GeneralInformationNode = doc.SelectSingleNode("/AUTORIZACION/CAF/DA/RNG");
        //        folioDesde = long.Parse(GeneralInformationNode.SelectSingleNode("D").InnerText);
        //        folioHasta = long.Parse(GeneralInformationNode.SelectSingleNode("H").InnerText);

        //        System.Text.Encoding iso_8859_1 = System.Text.Encoding.GetEncoding("iso-8859-1");
        //        Byte[] bytes = iso_8859_1.GetBytes(data);
        //        data = System.Convert.ToBase64String(bytes);

        //        oAdminInfo = Conexion_SBO.m_oCompany.GetCompanyService().GetAdminInfo();
        //        rut = oAdminInfo.FederalTaxID;
        //        rut = FuncionesComunes.validarut(rut);
        //        if (!rut.Equals(""))
        //        {
        //            //FuncionesComunes.CargarCAF(data, rut, folioDesde, folioHasta);
        //        }
        //        else
        //        {
        //            Comunes.Msj_Appl.Errores(14, "Error: asignar Rut a la sociedad.");
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        Comunes.Msj_Appl.Errores(14, "CargarCaf() > CargaCAF.cs " + ex.Message);
        //    }
        //}
    }
}
