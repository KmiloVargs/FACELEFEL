CREATE FUNCTION SEI_GETTRANSPORTAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS Table (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5);
	xLTable NVARCHAR(5);
	xL3Table NVARCHAR(5);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '12');
	SELECT xLTable INTO xL3Table FROM SEI_GETLINETABLE(:xObjType, '3');
	
	
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
	   IFNULL("U_SEI_PTT", '''')
									AS Patente
		, IFNULL("U_SEI_RTTR", '''')
									AS RUTTransportista
		, IFNULL("U_SEI_RTCH", '''')
									AS RUTChofer
		, IFNULL("U_SEI_NCHF", '''')
									AS NombreChofer
		, REPLACE(REPLACE(CAST(IFNULL(T1."StreetS",'''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(T1."StreetNoS", '''') AS NVARCHAR(100)) ||'' ''|| CAST(IFNULL(T1."BuildingS",'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
									AS DireccionDestino
		, T1."CountyS"				AS ComunaDestino
		, T1."CityS"				AS CiudadDestino
		, ''''						AS ModalidadVenta
		, CASE "U_SEI_CLAUSULAV" WHEN 0
			THEN ''''
			ELSE IFNULL(CAST("U_SEI_CLAUSULAV" AS NVARCHAR), '''')
			END 					AS ClausulaVentaExportacion
		, CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN CAST(TO_DECIMAL(ROUND("DocTotal" - "VatSum" - "TotalExpns", 2), 18,2) AS NVARCHAR(30))
			ELSE ''''
			END					AS TotalClausulaVentaExportacion
		, CASE "U_SEI_VIATRANSPORTE" WHEN 0
			THEN ''''
			ELSE IFNULL(CAST("U_SEI_VIATRANSPORTE" AS NVARCHAR), '''')
			END					AS ViaTransporte
		, ''''					AS NombreMedioTransporte
		, ''''					AS RUTCompaniaTransporte
		, ''''					AS NombreCompaniaTransporte
		, ''''					AS IdentificacionAdicionalCT
		, ''''					AS Booking
		, ''''					AS Operador
		, IFNULL("U_SEI_PUERTOEMB", '''')
									AS PuertoEmbarque
		, ''''					AS IdentificadorAdicionalPE
		, IFNULL("U_SEI_PUERTODESEMB", '''')
									AS PuertoDesembarque
		, ''''					AS IdentificadorAdicionalPD
		, ''''					AS Tara
		, ''''					AS UnidadMedidaTara
		, ''''					AS TotalPesoBruto
		, ''''					AS UnidadPesoBruto
		, ''''					AS TotalPesoNeto
		, ''''					AS UnidadPesoNeto
		, ''''					AS TotalItems
		, IFNULL("U_SEI_TBULTOS", '''')
								AS TotalBultos
		, ''''					AS CodigoTipoBultos
		, ''''					AS CantidadBultos
		, ''''					AS Marcas
		, ''''					AS IDContainer
		, ''''					AS Sello
		, ''''					AS EmisorSello

		, ''''					AS CodigoTipoBultos
		, ''''					AS CantidadBultos
		, ''''					AS Marcas
		, ''''					AS IDContainer
		, ''''					AS Sello
		, ''''					AS EmisorSello
	
		, ''''					AS CodigoTipoBultos
		, ''''					AS CantidadBultos
		, ''''					AS Marcas
		, ''''					AS IDContainer
		, ''''					AS Sello
		, ''''					AS EmisorSello
	
		, ''''					AS CodigoTipoBultos
		, ''''					AS CantidadBultos
		, ''''					AS Marcas
		, ''''					AS IDContainer
		, ''''					AS Sello
		, ''''					AS EmisorSello
	
		, IFNULL((SELECT CASE "LineTotal" WHEN 0 THEN '''' ELSE CAST(TO_DECIMAL("LineTotal",18,2) AS NVARCHAR(30)) END 
				FROM ' || xL3Table || ' 
				WHERE "DocEntry" = ' || :xDocEntry || ' AND "ExpnsCode" = 1), '''')
									AS Flete
		, IFNULL((SELECT CASE "LineTotal" WHEN 0 THEN '''' ELSE CAST(TO_DECIMAL("LineTotal",18,2) AS NVARCHAR(30)) END 
				FROM ' || xL3Table || ' 
				WHERE "DocEntry" = ' || :xDocEntry || ' AND "ExpnsCode" = 2), '''')
									AS Seguro
		, IFNULL("U_SEI_PAISRECEPTOR", '''')
									AS CodigoPaisReceptor 
		, IFNULL("U_SEI_PAISDESTINO", '''')
									AS CodigoPaisDestino

	FROM '||xHTable|| ' T0 INNER JOIN '||xLTable|| ' T1 ON T0."DocEntry" = T1."DocEntry"
	WHERE T0."DocEntry" = '||:xDocEntry;

	IF xHTable IS NULL OR xHTable = ''
		THEN
			xSqlCommand := '';
	END IF;
	
	RETURN SELECT xSqlCommand AS xSqlCommand FROM dummy;
END