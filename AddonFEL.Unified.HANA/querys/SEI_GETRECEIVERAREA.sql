CREATE FUNCTION SEI_GETRECEIVERAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5);
	xLTable NVARCHAR(5);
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
	, T0."Phone1"		AS Contacto
	, IFNULL(T0."E_Mail",'''')			AS Correo
	, REPLACE(REPLACE(CAST(IFNULL(D1."StreetB",'''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(D1."StreetNoB",'''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(D1."BuildingB",'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
							AS Direccion
	, D1."CountyB"		AS Comuna
	, D1."CityB"		AS Ciudad
	, REPLACE(REPLACE(D1."StreetS", CHAR(13), ''.''), CHAR(10), ''.'')
							AS DireccionPostal
	, D1."CountyS"		AS ComunaPostal
	, D1."CityS"		AS CiudadPostal
	, ''''				AS RUTSolicitanteFactura
	FROM '||xHTable||' D0 INNER JOIN '||xLTable||' D1 ON D0."DocEntry" = D1."DocEntry"
						  INNER JOIN OCRD T0 ON D0."CardCode" = T0."CardCode"
						  INNER JOIN OCRG T3 ON T3."GroupCode" = T0."GroupCode"
	WHERE D0."DocEntry" = '||:xDocEntry;
	
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END
