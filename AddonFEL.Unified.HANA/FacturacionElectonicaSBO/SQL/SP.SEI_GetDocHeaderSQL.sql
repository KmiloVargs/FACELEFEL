-- =============================================
-- Description:	<Get the Header of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetDocHeader] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @Table nvarchar(5),
			@LTable nvarchar(5),
			@sqlCommand nvarchar(MAX)
	
	SET @Table = dbo.SEI_GetHeaderTable(@ObjType)
	SET @LTable = dbo.SEI_GetLineTable(@ObjType, '1')

	SET @sqlCommand =
		N'SELECT 
		/*00*/  '''+@Indicator+ N'''	 AS TipoDocumento
		/*01*/  , CASE WHEN ISNULL(CONVERT(varchar(20), T0.FolioNum), '''') = 0
					THEN 
						''''
					ELSE 
						ISNULL(CONVERT(varchar(20), T0.FolioNum), '''')
				 END AS FolioDocumento
		/*02*/	, CASE '+@ObjType+N' WHEN 1250000001
									THEN  CONVERT(char(10), (SELECT TOP 1 PickDate FROM OPKL WHERE OPKL.AbsEntry = T1.PickIdNo),126)
								ELSE CONVERT(char(10), T0.DocDate,126)	
				  END					AS FechaEmision
		/*03*/	, ''''					AS IndicadorNoRebaja
		/*04*/	, ISNULL(U_SEI_TDES, '''')			AS TipoDespacho
		/*05*/	, CASE '''+@Indicator+ N''' WHEN 52
									THEN ISNULL(U_SEI_ITRS, '''')
								 ELSE ''''
				  END					AS IndicadorTraslado
		/*06*/	, ''''/*ISNULL(U_SEI_TIPOIMPR, '''')*/		
													AS TipoImpresion
		/*07*/	, CASE WHEN T0.Indicator IN (39,41)
					THEN ISNULL(U_SEI_ISERB, '''')
					ELSE ISNULL(U_SEI_ISER, '''')
				 END					AS IndicadorServicio
		/*08*/	, ''''					AS IndicadorMontosBrutos
		/*09*/	, ''''					AS IndicadorMontosNetos
		/*10*/	, CASE	WHEN OCTG.PayDuMonth = ''N'' AND
								ISNULL(OCTG.ExtraMonth,0) = 0 AND
								ISNULL(OCTG.ExtraDays,0) = 0 AND
								ISNULL(OCTG.InstNum,0) = 0 AND
								ISNULL(OCTG.TolDays,0) = 0
							THEN ''1'' 
						ELSE ''2''
				  END  + CASE RIGHT(space(1) + ISNULL(U_SEI_TTCOMPRA,'' ''), 1)  
							WHEN 
								0 
							THEN 
								'' '' 
							ELSE RIGHT(space(1) + ISNULL(U_SEI_TTCOMPRA,'' ''), 1) 
						  END      
						+ CASE RIGHT(space(1) + ISNULL(U_SEI_TTVENTA,'' ''), 1) 
							WHEN 
								0 
							THEN 
								'' '' 
							ELSE RIGHT(space(1) + ISNULL(U_SEI_TTVENTA,'' ''), 1) 
						 END 			AS FormaPago         
		/*11*/	, ''''					AS FormaPagoExportacion
		/*12*/	, ''''					AS FechaCancelacion
		/*13*/	, ''''					AS MontoCancelado
		/*14*/	, ''''					AS SaldoInsoluto
		/*15*/	, ''''					AS FechaPago1
		/*16*/	, ''''					AS MontoPago1
		/*17*/	, ''''					AS GlosaPago1
		/*18*/	, ''''					AS FechaPago2
		/*19*/	, ''''					AS MontoPago2
		/*20*/	, ''''					AS GlosaPago2
		/*21*/	, ''''					AS FechaPago3
		/*22*/	, ''''					AS MontoPago3
		/*23*/	, ''''					AS GlosaPago3
		/*24*/	, ''''					AS FechaPago4
		/*25*/	, ''''					AS MontoPago4
		/*26*/	, ''''					AS GlosaPago4
		/*27*/	, ''''					AS PeriodoDesde
		/*28*/	, ''''					AS PeriodoHasta
		/*29*/	, ''''					AS MedioPago
		/*30*/	, ''''					AS TipoCuentaPago
		/*31*/	, ''''					AS NumeroCuentaPago
		/*32*/	, ''''					AS BancoPago
		/*33*/	, ''''					AS CodigoTerminosPago
		/*34*/	, ''''					AS GlosaTerminoPago
		/*35*/	, ''''					AS DiasTerminoPago
		/*36*/	,CASE '+@ObjType+N' WHEN 1250000001
									THEN  CONVERT(char(10), (SELECT TOP 1 PickDate+5 FROM OPKL WHERE OPKL.AbsEntry = T1.PickIdNo),126)
								ELSE CONVERT(char(10), T0.DocDueDate,126)	
				  END					AS FechaVencimiento

			FROM '+@Table+ N' T0 LEFT JOIN OSLP ON T0.SlpCode = OSLP.SlpCode
									LEFT JOIN OCTG ON T0.GroupNum = OCTG.GroupNum
									LEFT JOIN '+@LTable+N' AS T1 ON T1.DocEntry = T0.DocEntry and T1.LineNum=0

			WHERE T0.DocEntry =  '+@DocEntry


		/*
				/*EXTRA*/
			/*03*/	, DocSubType
			/*04*/	, SlpName
			/*05*/	, CardCode
			/*06*/	, ROUND(DocTotal, 0) AS DocTotal
			/*07*/	, ROUND(VatSum, 0) AS VatSum
			/*08*/	, DocEntry
			/*10*/	, ''''					AS TipoTransporte
			/*11*/	, ''''					AS Patente
			/*12*/	, ''''					AS RutChofer
			/*13*/	, ''''					AS NombreChofer
			/*14*/	, CASE	WHEN '+@ObjType+ N'  in (''13'',''14'') /*(''NDEB'',''NCRD'')*/
							 AND '+@Indicator+N' in (''11'',''56'',''12'',''61'')
								THEN Address2 
							ELSE ''''
							END				AS DirDestino
			/*15*/	, '''' AS ComunaDestino
			/*16*/	, '''' AS CiudadDestino
			/*17*/	, CASE	WHEN '+@ObjType+ N'  in (''15'',''67'',''156'') /*(''DELI'',''TS'')*/
							 AND '+@Indicator+N' in (''52'')
								THEN U_SEI_ITRS 
							ELSE ''''
							END				AS IndTraslado
			/*18*/	, ROUND(DocTotal, 0) - ROUND(VatSum, 0) AS MontoNeto
			/*19*/	, DiscSum				AS DescuentoTotal
			/*20*/	, DocType
			/*21*/	, PayToCode
			/*22*/	, ShiptoCode
			/*23*/	, Header
			/*24*/	, ISNULL(U_SEI_FEBOSID, '''')
			/*25*/	, DocNum
			/*26*/	, OSLP.SlpCode
			/*27*/	/*, U_SEI_CSUC AS CodigoSucursal*/
			/*28*/  , CASE	WHEN '+@ObjType+ N'  in (''15'',''67'',''156'') /*(''DELI'',''TS'')*/
							 AND '+@Indicator+N' in (''52'')
								THEN TOWHSCODE 
							ELSE ''''
							END AS CodigoSucursalDestino
			/*29*/  , CASE	WHEN '+@ObjType+ N'  in (''14'') /*(''NCRD'')*/
							 AND '+@Indicator+N' in (''12'',''61'')
								THEN NumAtCard 
							ELSE ''''
							END NumAtCard
			/*30*/  , CASE	WHEN '+@ObjType+ N'  in (''14'') /*(''NCRD'')*/
							 AND '+@Indicator+N' in (''12'',''61'')
								THEN U_SEI_CRef 
							ELSE ''''
							END AS CodigoReferencia
				*/

	IF @Table IS NULL OR @Table = ''
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END