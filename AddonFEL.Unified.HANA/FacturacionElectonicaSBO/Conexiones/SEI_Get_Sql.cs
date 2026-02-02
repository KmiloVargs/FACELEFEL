using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace FacturacionElectonicaSBO.Conexiones
{
    class SEI_Get_Sql
    {

        public SEI_Get_Sql()
         {
         }

        public String SEI_GetTable()
        {
            String sql = "";
            sql = @"";
            return sql;
        }

        public String SEI_GetHeaderTable()
        {
            String sql = "";

            sql = @"-- =============================================
                    -- Description:	<Get the Header Table of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
                    -- =============================================CREATE FUNCTION SEI_GETHEADERTABLE
                    CREATE FUNCTION SEI_GETHEADERTABLE
                    (
	                    ObjType NVARCHAR
                    )
                    RETURNS TABLE (HTable NVARCHAR)
                    LANGUAGE SQLSCRIPT
                    AS

                    TableName NVARCHAR(20);

                    BEGIN

	                    --HTable := '';
	                    IF		:ObjType = '13'			--Invoices: Factura, Boleta, Nota Debito
		                    THEN
			                    Tablename := 'OINV';
	                    ELSEIF	:ObjType = '14'			--Credit Note
		                    THEN
			                    Tablename := 'ORIN';
	                    ELSEIF  :ObjType = '15'			--Delivery Note
		                    THEN
			                    Tablename := 'ODLN';
	                    ELSEIF  :ObjType = '67'			--Stock Transfer
		                    THEN
			                    Tablename := 'OWTR';
	                    ELSEIF  :ObjType = '156'		--Picking List
		                    THEN
			                    Tablename := 'OPKL';
	                    ELSEIF  :ObjType = '18'			--Purchase Invoice, Debit Note
		                    THEN
			                    Tablename := 'OPCH';
	                    ELSEIF  :ObjType = '19'			--Purchase Credit Note
		                    THEN
			                    Tablename := 'ORPC';
	                    END IF;
	
                    RETURN SELECT TableName as HTable From dummy;

                    END";

            return sql;
        }


    }
}
