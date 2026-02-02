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

namespace FacturacionElectonicaSBO.Comunes
{
    class GenereDTE_LibroGuias
    {
        public static StringBuilder doc_fe;
        public static ResultMessage result;
        //public static ResultMessage ConstruirDTE(String fecha_documento, String tipo_libro, String tipo_Guia, String cod_rectifica = "")
        //{
        //    //SqlDataReader reader = null;
        //    //SqlDataReader reader2 = null;
        //    FuncionesComunes oFC = null;

        //    SAPbobsCOM.Recordset oRec = null;
        //    SAPbobsCOM.Recordset oRec2 = null;
        //    String query = "";  
        //    String query_taxcode = "";
        //    String query_emisor = "";
        //    String folionum = "";
        //    String Anulado = "";
        //    String TipoOp = "";
        //    String sucursal = "";
        //    String docdate = "";
        //    DateTime fdocdate = new DateTime();
        //    String indicator = "";
        //    String rutoperdor = "";
        //    String rutemisor = "";
        //    String cardname = "";
        //    Double doctotal = 0;
        //    int doctotal_i = 0;
        //    Double vatsum = 0;
        //    int vatsum_i = 0;
        //    int docentry = 0;
        //    Double tasaiva = 0;
        //    int tasaiva_i = 0;
        //    String tasaiva_s = "";

        //    String docnum = "";
        //    Double montoneto = 0;
        //    int montoneto_i = 0;
        //    String space = "";
        //    int QueryVacia = 0;
        //    String rutenvia = "";
        //    DateTime fecharesol = new DateTime();
        //    String numeroresol = "";
        //    String valoriva_s = "";
        //    String tabla = "";

        //    String ruta = "";
        //    String rutatxt = "";
        //    String rutaxls = "";
        //    System.IO.StreamWriter sw = null;
        //    System.IO.StreamWriter sp = null;

        //    int lineas = 0;
        //    int NumLibro = 0;

        //    //ConexionDB oConexion = new ConexionDB();
        //    //ConexionDB oConexion2 = new ConexionDB();

        //    try
        //    {

        //        doc_fe = new StringBuilder();
        //        oFC = new FuncionesComunes();
        //        oRec = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
        //        oRec2 = (SAPbobsCOM.Recordset)Conexion_SBO.m_oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

        //        NumLibro++;
        //        ruta = System.Configuration.ConfigurationManager.AppSettings["rutaLibro"] + "LibroGuia\\" + fecha_documento + "\\";

        //        String fechactual = DateTime.Now.ToString();
        //        fechactual = fechactual.Replace("-", "").Replace(":", "").Replace(" ", "").Replace("/", "");

        //        if (!Directory.Exists(ruta))
        //        {
        //            Directory.CreateDirectory(ruta);
        //        }

        //        rutatxt = ruta + "LG" + fecha_documento + "_" + NumLibro.ToString() + ".txt";
        //        if (File.Exists(rutatxt))
        //            File.Delete(rutatxt);
        //        sw = new System.IO.StreamWriter(rutatxt, true, Encoding.GetEncoding("iso-8859-1"));

        //        rutaxls = ruta + "RLG" + fecha_documento + "_" + NumLibro.ToString() + ".csv";
        //        if (File.Exists(rutaxls))
        //            File.Delete(rutaxls);
        //        sp = new System.IO.StreamWriter(rutaxls, true, Encoding.GetEncoding("iso-8859-1"));




        //        #region Cabecera
        //        /*
        //         * 
        //         * RUT CONTRIBUYENTE	RUT ENVIADOR	PERIODO TRIBUTARIO	FECHA RESOLUCION	NUMERO RESOLUCION	TIPO LIBRO
        //         * 
        //         */
        //        oFC.generalineadocumento(doc_fe, "", "RUT CONTRIBUYENTE".PadLeft(17), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "RUT ENVIADOR".PadLeft(13), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "PERIODO TRIBUTARIO".PadLeft(18), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "FECHA RESOLUCION".PadLeft(16), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "NUMERO RESOLUCION".PadLeft(17), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "TIPO LIBRO".PadLeft(10), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(1), 4);
        //        #endregion

        //        #region Datos Cabecera
        //        query_emisor = "Select TaxIdNum, CompnyAddr, Aliasname, '', '', '', TaxIdNum, u_sei_renv, u_sei_fres, u_sei_nres From oadm";
        //        //reader = oConexion.ejecutarQueryReader(query_emisor.ToString());
        //        oRec2.DoQuery(query_emisor);
        //        if (!oRec2.EoF)
        //        {
        //            rutemisor = oRec2.Fields.Item(6).Value.ToString();
        //            rutenvia = oRec2.Fields.Item(7).Value.ToString();
        //            fecharesol = DateTime.Parse(oRec2.Fields.Item(8).Value.ToString());
        //            numeroresol = oRec2.Fields.Item(9).Value.ToString();
        //            //reader.Close();
        //            //reader.Dispose();
        //        }
        //        else
        //        {
        //            //reader.Close();
        //            //reader.Dispose();
        //        }
        //        //Rut emisor
        //        oFC.generalineadocumento(doc_fe, "", rutemisor.Replace(".", "").PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        //Rut emisor
        //        oFC.generalineadocumento(doc_fe, "", rutenvia.Replace(".", "").PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        //Fecha documento
        //        oFC.generalineadocumento(doc_fe, "", fecha_documento.PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        //Fecha Res
        //        oFC.generalineadocumento(doc_fe, "", fecharesol.ToString("yyyy-MM-dd").PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        //Nuemero Res
        //        oFC.generalineadocumento(doc_fe, "", numeroresol.PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        //Tipo de libro
        //        oFC.generalineadocumento(doc_fe, "", tipo_libro.PadLeft(0), 4);

        //        #endregion

        //        #region Detalles

        //        oFC.generalineadocumento(doc_fe, "", "Folio".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Anulado".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Tipo Operacion".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Fecha".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Rut Receptor".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Razón Social Receptor".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Codigo Sucursal".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Monto Neto".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Tasa IVA".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "IVA".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Monto Total".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Monto Modificado".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Tipo Doc.Ref.".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Folio Doc.Ref".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", "Fecha Doc.Ref.".PadLeft(0), 0);
        //        oFC.generalineadocumento(doc_fe, "", ";".PadLeft(1), 4);
        //        #endregion

        //        #region Datos Detalles
        //        query = @"/* Query detalle libro de guias */
        //                Select 
        //                TX.Folionum, '' as DocAnulado, TX.U_SEI_ITRS, TX.DocDate, 
        //                TY.LicTradNum, TX.CardName, '' as Sucursal,
        //                (TX.DocTotal-TX.VatSum) as Neto,
        //                TX.VatPercent as TasaIva,
        //                TX.VatSum as IVA,
        //                TX.DocTotal as Total,
        //                0 as Modificado,
        //                '' as TipoDocRef, 
        //                '' as FolioDocRef, 
        //                '' as FechaDocRef,
        //                TX.Docentry as Interno,
        //                TX.Indicator,
        //                'ODLN' as origen
        //                from ODLN TX 
        //                INNER JOIN OCRD TY on TX.CardCode = TY.CardCode
        //                where CONVERT(VARCHAR(7), TX.DocDate, 120) = REPLACE('" + fecha_documento + @"', 'FY', '') 
        //                and TX.Indicator IN ('50', '52')
        //                and Folionum IS NOT NULL AND folionum <> 0

        //                Union All

        //                Select 
        //                TX.Folionum, '' as DocAnulado, TX.U_SEI_ITRS, TX.DocDate, 
        //                TY.LicTradNum, TX.CardName, '' as Sucursal,
        //                (TX.DocTotal-TX.VatSum) as Neto,
        //                TX.VatPercent as TasaIva,
        //                TX.VatSum as IVA,
        //                TX.DocTotal as Total,
        //                0 as Modificado,
        //                '' as TipoDocRef, 
        //                '' as FolioDocRef, 
        //                '' as FechaDocRef,
        //                TX.Docentry as Interno,
        //                TX.Indicator,
        //                'OWTR' as origen
        //                from OWTR TX 
        //                INNER JOIN OCRD TY on TX.CardCode = TY.CardCode
        //                where CONVERT(VARCHAR(7), TX.DocDate, 120) = REPLACE('" + fecha_documento + @"', 'FY', '') 
        //                and TX.Indicator IN ('50', '52')
        //                and Folionum IS NOT NULL AND folionum <> 0

        //                Union All

        //                Select 
        //                TX.Folionum, '' as DocAnulado, TX.U_SEI_ITRS, TX.DocDate, 
        //                TY.LicTradNum, TX.CardName, '' as Sucursal,
        //                (TX.DocTotal-TX.VatSum) as Neto,
        //                TX.VatPercent as TasaIva,
        //                TX.VatSum as IVA,
        //                TX.DocTotal as Total,
        //                0 as Modificado,
        //                '' as TipoDocRef, 
        //                '' as FolioDocRef, 
        //                '' as FechaDocRef,
        //                TX.Docentry as Interno,
        //                TX.Indicator,
        //                'OWTQ' as origen
        //                from OWTQ TX 
        //                Left JOIN OCRD TY on TX.CardCode = TY.CardCode
        //                where CONVERT(VARCHAR(7), TX.DocDate, 120) = REPLACE('" + fecha_documento + @"', 'FY', '') 
        //                and TX.Indicator IN ('50', '52')
        //                and Folionum IS NOT NULL AND folionum <> 0";

        //                /*
        //                Select U_SEI_FOLIO as folionum, '' as DocAnulado, TX.U_SEI_ITRS, TX.PickDate as docdate, 
        //                TY.LicTradNum, TY.CardName, '' as Sucursal,
        //                0 as Neto,
        //                0 as TasaIva,
        //                0 as IVA,
        //                0 as Total,
        //                0 as Modificado,
        //                '' as TipoDocRef, 
        //                '' as FolioDocRef, 
        //                '' as FechaDocRef,
        //                TX.AbsEntry as Interno,
        //                TX.U_SEI_IND as Indicator,
        //                'OPKL' as origen
        //                from OPKL TX 
        //                INNER JOIN OCRD TY on TX.U_SEI_CARDCODE = TY.CardCode
        //                where CONVERT(VARCHAR(7), TX.PickDate, 120) = '" + fecha_documento + @"' 
        //                and TX.U_SEI_IND IN ('50', '52')
        //                and TX.U_SEI_FOLIO IS NOT NULL AND TX.U_SEI_FOLIO <> 0
        //                Order By Indicator";*/

        //        oRec.DoQuery(query);

        //        if (oRec.EoF)
        //        {
        //            QueryVacia = 1;
        //        }

        //        while (!oRec.EoF)
        //        {
        //            folionum = oRec.Fields.Item(0).Value.ToString();
        //            Anulado = oRec.Fields.Item(1).Value.ToString();
        //            TipoOp = oRec.Fields.Item(2).Value.ToString();
        //            docdate = oRec.Fields.Item(3).Value.ToString();
        //            fdocdate = DateTime.Parse(docdate);//Convertir las fechas al formato yyyy-mm-dd 
        //            docdate = String.Format("{0:yyyy/MM/dd}", fdocdate).Replace("/", "-");
        //            rutoperdor = oRec.Fields.Item(4).Value.ToString().Replace(".", "");
        //            cardname = oRec.Fields.Item(5).Value.ToString();
        //            sucursal = oRec.Fields.Item(6).Value.ToString();
        //            montoneto = Double.Parse(oRec.Fields.Item(7).Value.ToString());
        //            montoneto_i = Int32.Parse(montoneto.ToString());
        //            tasaiva = Double.Parse(oRec.Fields.Item(8).Value.ToString());
        //            tasaiva_s = String.Format("{0:0.00}", tasaiva).Replace(".", ",").PadRight(5);
        //            tasaiva_i = Int32.Parse(tasaiva.ToString());
        //            vatsum = Double.Parse(oRec.Fields.Item(9).Value.ToString());
        //            vatsum_i = Int32.Parse(vatsum.ToString());
        //            doctotal = Double.Parse(oRec.Fields.Item(10).Value.ToString());
        //            doctotal_i = Int32.Parse(doctotal.ToString());
        //            /*
        //             * 0 as Modificado, (11)
        //             * '' as TipoDocRef, (12)
        //             * '' as FolioDocRef, (13) 
        //             * '' as FechaDocRef, (14)
        //             */
        //            docentry = Int32.Parse(oRec.Fields.Item(15).Value.ToString());
        //            indicator = oRec.Fields.Item(16).Value.ToString();


        //            //Folio
        //            oFC.generalineadocumento(doc_fe, "", folionum.PadRight(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Anulado
        //            oFC.generalineadocumento(doc_fe, "", Anulado.PadRight(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Tipo Operacion
        //            oFC.generalineadocumento(doc_fe, "", TipoOp.PadRight(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Fecha del documento
        //            oFC.generalineadocumento(doc_fe, "", docdate.PadRight(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Rut del operador
        //            oFC.generalineadocumento(doc_fe, "", FuncionesComunes.validarut(rutoperdor).PadRight(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Razon Social
        //            oFC.generalineadocumento(doc_fe, "", cardname.PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Sucursal
        //            oFC.generalineadocumento(doc_fe, "", sucursal.PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Monto Neto
        //            oFC.generalineadocumento(doc_fe, "", montoneto_i.ToString().PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Tasa IVA
        //            oFC.generalineadocumento(doc_fe, "", tasaiva_s.ToString().PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //IVA
        //            oFC.generalineadocumento(doc_fe, "", vatsum.ToString().PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //Monto Total
        //            oFC.generalineadocumento(doc_fe, "", doctotal_i.ToString().PadLeft(0), 0);
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);

        //            // Modificado
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //TipoDocRef
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 0);
        //            //FolioDocRef
        //            oFC.generalineadocumento(doc_fe, "", ";".PadLeft(0), 4);
        //            // FechaDocRef
                     
        //            sw.Write(oFC.Linea_dte);
        //            sp.Write(oFC.Linea_libro);

        //            oFC.Linea_dte = null;
        //            oFC.Linea_libro = null;

        //            lineas++;
        //            if (lineas % 10000 == 0)
        //            {
        //                sw.Close();
        //                sp.Close();
        //            }
        //            oRec.MoveNext();

        //        #endregion

        //        }
        //        sw.Close();
        //        if (QueryVacia == 0)
        //        {
        //            Comunes.Msj_Appl.Exitos(6, ruta);
        //            result = Comunes.Msj_Appl.Exitos(6, rutaxls);
        //        }
        //        else
        //        {
        //            Comunes.Msj_Appl.Exitos(8, ruta);
        //            result = Comunes.Msj_Appl.Exitos(8, rutaxls);
        //        }

        //        sp.Close();
                
        //        return result;

        //    }
        //    catch (Exception ex)
        //    {
        //        result = Comunes.Msj_Appl.Errores(14, "ConstruirDTE_LibroGuia() > GeneraDTE_LibroGuia.cs " + ex.Message);
        //        return result;
        //        //oConexion.cerrarConexion();
                
        //    }


        //}

    }
}
