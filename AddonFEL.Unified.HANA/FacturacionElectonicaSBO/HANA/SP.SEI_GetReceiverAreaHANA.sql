-- =============================================
-- Description:	<Get the Receiver Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETRECEIVERAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicator NVARCHAR(5)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(10);
	xLTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN 
	
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '12');

	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
	  IFNULL(D0."LicTradNum", T0."LicTradNum")	AS RUT
	, T0."CardCode"								AS CodigoInterno
	, IFNULL(D0."CardName", T0."CardName")	AS RazonSocial
	, ''''				AS IdentificadorExtranjero
	, ''''				AS Nacionalidad
	, ''''				AS IdentificadorAdicionalExtranjero
	, "U_SEI_GNRP"		AS Giro
	, T4."Name"  		AS Contacto
	, REPLACE(IFNULL(T0."E_Mail",''''), 0x1F, '''') AS Correo
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."Address"
		ELSE REPLACE(REPLACE(CAST(IFNULL(D1."StreetB",'''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(D1."StreetNoB",'''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(D1."BuildingB",'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
	  END				AS Direccion
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."County"
		ELSE D1."CountyB"
	  END				AS Comuna
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."City"
		ELSE D1."CityB"		
	  END 			AS Ciudad
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."MailAddres"
		ELSE REPLACE(REPLACE(D1."StreetS", CHAR(13), ''.''), CHAR(10), ''.'')
		END				AS DireccionPostal
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."MailCounty"
		ELSE D1."CountyS" 
	  END		AS ComunaPostal
	, CASE WHEN '|| :xObjType ||' = ''67''
		THEN T0."MailCity"
		ELSE D1."CityS"	
	  END		AS CiudadPostal
	, ''''				AS RUTSolicitanteFactura
	FROM '||xHTable||' D0 LEFT JOIN '||xLTable||' D1 ON D0."DocEntry" = D1."DocEntry"
						  INNER JOIN OCRD T0 ON D0."CardCode" = T0."CardCode"
						  INNER JOIN OCRG T3 ON T3."GroupCode" = T0."GroupCode"
						  LEFT JOIN OCPR T4 ON D0."CntctCode" = T4."CntctCode"
	WHERE D0."DocEntry" = '||:xDocEntry;
	
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END