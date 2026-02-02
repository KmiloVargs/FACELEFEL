-- =============================================
-- Description:	<Get the Sender Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETSENDERAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicator NVARCHAR(5)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	
	xSqlCommand :=
			'SELECT 
			  REPLACE("TaxIdNum", ''.'', '''')		
									AS RUTEmisor
			, "CompnyName"			AS RazonSocialEmisor
			, REPLACE(REPLACE(OADM."U_SEI_GREM", CHAR(13), '' ''), CHAR(10), '' '') AS GiroEmisor
			, "Phone1"				AS Telefono
			, IFNULL("E_Mail",'''') 	 AS CorreoEmisor
			, REPLACE(IFNULL("U_SEI_ACTEO",''''),'' '','''') AS ACTEO  
			, ''''			AS CodigoEmisorTrasladoE
			, ''''			AS FolioAutorizacion
			, ''''			AS FechaAutorizacion
			, "Street"		AS DireccionOrigen
			, "County"		AS ComunaOrigen
			, "City"		AS CiudadOrigen
			, IFNULL(OADM."U_SEI_NSUC",'''')  AS NombreSucursal
			, IFNULL(OADM."U_SEI_CSUC",'''')  AS CodigoSucursal
			, IFNULL(OADM."U_SEI_CISUC",'''') AS CodigoAdicionalSucursal
			, "SlpName"			AS CodigoVendedor
			, ''''			AS IdentificadorAdicional
			, ''''			AS RUTMandante
			  FROM OADM, ADM1, 
			  '||xHTable||' T0 LEFT JOIN OSLP ON T0."SlpCode" = OSLP."SlpCode"
			  WHERE "DocEntry" = '||:xDocEntry;
	  	
	IF xHTable IS NULL OR xHTable = ''
		THEN
			xSqlCommand := '';
	END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END