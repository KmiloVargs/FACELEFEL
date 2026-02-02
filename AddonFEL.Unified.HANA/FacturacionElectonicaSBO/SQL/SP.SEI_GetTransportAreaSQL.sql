-- =============================================
-- Description:	<Get the Transport Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
CREATE FUNCTION [dbo].[SEI_GetTransportArea] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @HTable varchar(MAX), @LTable varchar(MAX), @L3Table varchar(MAX),
			@sqlCommand varchar(MAX)
	
	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @LTable = dbo.SEI_GetLineTable(@ObjType,'12')
	SET @L3Table = dbo.SEI_GetLineTable(@ObjType,'3')
	
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	SET @sqlCommand =
	N'SELECT 
	/*00*/    ISNULL(U_SEI_PTT, '''')
									AS Patente
	/*01*/	, ISNULL(U_SEI_RTTR, '''')
									AS RUTTransportista
	/*02*/	, ISNULL(U_SEI_RTCH, '''')
									AS RUTChofer
	/*03*/	, ISNULL(U_SEI_NCHF, '''')
									AS NombreChofer
	/*04*/	, CASE WHEN ' + @ObjType + N' = 67
			       THEN (Select REPLACE(REPLACE(CAST(ISNULL(T1.Street,'''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(T1.StreetNo, '''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(T1.Building,'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
							From '+@HTable+ N' T0
							INNER JOIN OWHS T1 ON  T0.ToWhsCode = T1.WhsCode
							LEFT JOIN OCRY T2 ON T1.Country = T2.Code
							Where T0.DocEntry = ' + @DocEntry + N')
				   ELSE REPLACE(REPLACE(CAST(ISNULL(T1.StreetS,'''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(T1.StreetNoS, '''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(T1.BuildingS,'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
				   END				AS DireccionDestino
	/*05*/	, CASE WHEN ' + @ObjType + N' = 67
			       THEN (SELECT T1.County
							From '+@HTable+ N' T0
							INNER JOIN OWHS T1 ON  T0.ToWhsCode = T1.WhsCode
							LEFT JOIN OCRY T2 ON T1.Country = T2.Code
							Where T0.DocEntry = ' + @DocEntry + N')
				   ELSE T1.CountyS
				   END				AS ComunaDestino
	/*06*/	, CASE WHEN ' + @ObjType + N' = 67
			       THEN (SELECT T1.City
							From '+@HTable+ N' T0
							INNER JOIN OWHS T1 ON  T0.ToWhsCode = T1.WhsCode
							LEFT JOIN OCRY T2 ON T1.Country = T2.Code
							Where T0.DocEntry = ' + @DocEntry + N')
				   ELSE T1.CityS
				   END				AS CiudadDestino
	/*07*/	, CASE U_SEI_MVENTA WHEN 0
									THEN ''''
									ELSE ISNULL(STR(U_SEI_MVENTA), '''')
			  END					AS ModalidadVenta
	/*08*/	, CASE U_SEI_CLAUSULAV WHEN 0
									THEN ''''
									ELSE ISNULL(STR(U_SEI_CLAUSULAV), '''')
			  END 					AS ClausulaVentaExportacion
	/*09*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN CONVERT(NVARCHAR(30), CONVERT(Decimal(18,2),ROUND(DocTotalFC - VatSumFC - TotalExpFC, 2)))
						ELSE ''''
			  END					AS TotalClausulaVentaExportacion
	/*10*/	, CASE U_SEI_VIATRANSPORTE WHEN 0
									THEN ''''
									ELSE ISNULL(STR(U_SEI_VIATRANSPORTE), '''')
			  END					AS ViaTransporte
	/*11*/	, ''''					AS NombreMedioTransporte
	/*12*/	, ''''					AS RUTCompaniaTransporte
	/*13*/	, ''''					AS NombreCompaniaTransporte
	/*14*/	, ''''					AS IdentificacionAdicionalCT
	/*15*/	, ''''					AS Booking
	/*16*/	, ''''					AS Operador
	/*17*/	, ISNULL(U_SEI_PUERTOEMB, '''')
									AS PuertoEmbarque
	/*18*/	, ''''					AS IdentificadorAdicionalPE
	/*19*/	, ISNULL(U_SEI_PUERTODESEMB, '''')
									AS PuertoDesembarque
	/*20*/	, ''''					AS IdentificadorAdicionalPD
	/*21*/	, ''''					AS Tara
	/*22*/	, ''''					AS UnidadMedidaTara
	/*23*/	, ''''					AS TotalPesoBruto
	/*24*/	, ''''					AS UnidadPesoBruto
	/*25*/	, ''''					AS TotalPesoNeto
	/*26*/	, ''''					AS UnidadPesoNeto
	/*27*/	, ''''					AS TotalItems
	/*28*/	, ISNULL(U_SEI_TBULTOS, '''')
									AS TotalBultos
	/*29*/	, ''''					AS CodigoTipoBultos
	/*30*/	, ''''					AS CantidadBultos
	/*31*/	, ''''					AS Marcas
	/*32*/	, ''''					AS IDContainer
	/*33*/	, ''''					AS Sello
	/*34*/	, ''''					AS EmisorSello

	/*35*/	, ''''					AS CodigoTipoBultos
	/*36*/	, ''''					AS CantidadBultos
	/*37*/	, ''''					AS Marcas
	/*38*/	, ''''					AS IDContainer
	/*39*/	, ''''					AS Sello
	/*40*/	, ''''					AS EmisorSello
	
	/*41*/	, ''''					AS CodigoTipoBultos
	/*42*/	, ''''					AS CantidadBultos
	/*43*/	, ''''					AS Marcas
	/*44*/	, ''''					AS IDContainer
	/*45*/	, ''''					AS Sello
	/*46*/	, ''''					AS EmisorSello
	
	/*47*/	, ''''					AS CodigoTipoBultos
	/*48*/	, ''''					AS CantidadBultos
	/*49*/	, ''''					AS Marcas
	/*50*/	, ''''					AS IDContainer
	/*51*/	, ''''					AS Sello
	/*52*/	, ''''					AS EmisorSello
	
	/*53*/	,  ISNULL((SELECT CASE LineTotal WHEN 0 THEN '''' ELSE CONVERT(NVARCHAR(30), CONVERT(Decimal(18,2),LineTotal)) END 
				FROM ' + @L3Table + N' 
				WHERE DocEntry = ' + @DocEntry + N' AND ExpnsCode = 1), '''')
									AS Flete
	/*54*/	, ISNULL((SELECT CASE LineTotal WHEN 0 THEN '''' ELSE CONVERT(NVARCHAR(30), CONVERT(Decimal(18,2),LineTotal)) END 
				FROM ' + @L3Table + N' 
				WHERE DocEntry = ' + @DocEntry + N' AND ExpnsCode = 2), '''')
									AS Seguro
	/*55*/	, ISNULL(U_SEI_PAISRECEPTOR, '''')
									AS CodigoPaisReceptor 
	/*56*/	, ISNULL(U_SEI_PAISDESTINO, '''')
									AS CodigoPaisDestino

	FROM '+@HTable+ N' T0 LEFT JOIN '+@LTable+ N' T1 ON T0.DocEntry = T1.DocEntry
	
	WHERE T0.DocEntry = '+@DocEntry

	IF @HTable IS NULL OR @HTable = ''
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END