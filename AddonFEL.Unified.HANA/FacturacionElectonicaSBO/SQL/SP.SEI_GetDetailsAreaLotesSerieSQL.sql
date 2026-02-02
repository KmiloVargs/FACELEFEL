-- =============================================
-- Description:	<Get the Details Amounts Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetDetailsArea] 
(
	@ObjType nvarchar(20),
	@DocEntry varchar(MAX),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @HTable varchar(MAX), @LTable varchar(MAX), @L5Table varchar(MAX),@L10Table varchar(MAX),
			@sqlCommand varchar(MAX), @TDetail varchar (2)				
		
	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @LTable = dbo.SEI_GetLineTable(@ObjType,'1')
	SET @L5Table = dbo.SEI_GetLineTable(@ObjType,'5')
	SET @L10Table = dbo.SEI_GetLineTable(@ObjType,'10')
	SET @TDetail = (SELECT CASE ISNULL(U_SEI_TIDETA,'') WHEN '' THEN '1' ELSE U_SEI_TIDETA END FROM OADM)
			
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	SET @sqlCommand =
	N'SELECT 
	/*DISTINCT*/ T0.DocNum,
	/*00*/    ISNULL(U_SEI_IDEX, '''') AS IndicadorExecion

	/*01*/	, ''''					AS TipoDocLiquidacion
	/*02*/	, ISNULL(U_SEI_CODMIN, '''')			AS TipoCodigoMineras						
	/*03*/	, ISNULL(U_SEI_ITEMIN, '''')			AS CodigoItemMineras
	/*04*/	, ''INT''				AS TipoCodigo
	/*05*/	, CASE T0.DocType WHEN ''S'' 
				THEN ''SERV''
				ELSE T1.ItemCode
			  END					AS CodigoItem
	/*06*/	, ''''					AS TipoCodigo
	/*07*/	, ''''					AS CodigoItem

	/*08*/	, ''''					AS ItemEspeculado
	/*09*/	, ''''					AS RUTMandante
	/*10*/	, ''''					AS FolioTicket
	/*11*/	, ''''					AS FechaTicket
	/*12*/	, ''''					AS NombreEvento
	/*13*/	, ''''					AS TipoTicket
	/*14*/	, ''''					AS CodigoEvento
	/*15*/	, ''''					AS FechaHoraEvento
	/*16*/	, ''''					AS LugarEvento
	/*17*/	, ''''					AS UbicacionEvento
	/*18*/	, ''''					AS FilaUbicacion
	/*19*/	, ''''					AS AsientoUbicacion
	/*20*/	, ''''					AS IndicadorAgenteRetenedor
	/*21*/	, ''''					AS MontoBaseFaenamiento
	/*22*/	, ''''					AS MontoBaseMargenes
	/*23*/	, ''''					AS PrecioUnitarioNetoConsumidorFinal
	/*24*/	, CASE T0.DocType WHEN ''S'' 
								THEN SUBSTRING(Dscription,0,80)
						      ELSE SUBSTRING(Dscription,0,60)
		      END					AS NOMBREITEM
	/*25*/	, CASE T0.DocType WHEN ''S'' 
								THEN SUBSTRING(Dscription,0,1000)
						      ELSE SUBSTRING(Dscription,0,60)
		      END					AS DESCRIPCIONITEM
	/*26*/	, ''''					AS CantidadReferencia
	/*27*/	, ''''					AS UnidadReferencia
	/*28*/	, ''''					AS PrecioReferencia
	/*29*/	, CASE T0.DocType WHEN ''S'' 
				THEN ''1''
				ELSE 
					CASE WHEN  T4.AbsEntry IS NULL 
							THEN 
								Replace(CONVERT(DECIMAL(18, 2),ISNULL(L0.Quantity,T1.Quantity)),'','', ''.'') 
							ELSE 
								''1'' 
					END 
			  END					AS CANTIDAD			  
	/*30*/	, ''''					AS SubCantidadDistribuida1
	/*31*/	, ''''					AS CodigoSubCantidad
	/*32*/	, ''''					AS TipoCodigoSubcantidad

	/*33*/	, ''''					AS SubCantidadDistribuida2
	/*34*/	, ''''					AS CodigoSubCantidad
	/*35*/	, ''''					AS TipoCodigoSubcantidad

	/*36*/	, ''''					AS SubCantidadDistribuida3
	/*37*/	, ''''					AS CodigoSubCantidad
	/*38*/	, ''''					AS TipoCodigoSubcantidad

	/*39*/	, ''''					AS SubCantidadDistribuida4
	/*40*/	, ''''					AS CodigoSubCantidad
	/*41*/	, ''''					AS TipoCodigoSubcantidad

	/*42*/	, ''''					AS SubCantidadDistribuida5
	/*43*/	, ''''					AS CodigoSubCantidad
	/*44*/	, ''''					AS TipoCodigoSubcantidad
	/*45*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
				THEN 
					CASE DocType WHEN ''S''
						THEN 
							CONVERT(nvarchar(30), CONVERT(int ,ROUND(TotalSumSy, 0)))									
						ELSE 
							(CASE Price WHEN  0
								THEN ''''
								ELSE REPLACE(CONVERT(Decimal(16,2), ROUND(Price, 2)), '','', ''.'')
							END)
					END
				ELSE 
					CASE DocType WHEN ''S''
						THEN 
							(CASE T1.LineTotal WHEN  0
								THEN ''''
								ELSE CONVERT(nvarchar(30), CONVERT(int, ROUND(T1.LineTotal, 0)))		
							END)
						ELSE 
							(CASE Price WHEN  0
								THEN ''''
								ELSE REPLACE(CONVERT(Decimal(16,2), ROUND(T1.LineTotal/Quantity, 2)), '','', ''.'')		
							END)
					END
			  END					AS PRECIOUNITARIO
	/*46*/	, ''''					AS FechaElaboracion
	/*47*/	, ''''					AS FechaVencimiento
	/*48*/  , SUBSTRING (I0.InvntryUom, 1, 4)		AS UnidadMedida
	
	/*49*/	,   CASE T1.Currency WHEN ''USD''
					THEN	CASE DocType WHEN ''S''
											THEN REPLACE(CONVERT(Decimal(16,2), LineTotal), '','', ''.'') 
										 ELSE	REPLACE(CONVERT(Decimal(16,2), Price), '','', ''.'')
							END 
					ELSE ''''
				END					AS PrecioOtraMoneda1
	/*50*/	,	CASE T1.Currency WHEN ''USD''
						THEN T1.Currency
						ELSE ''''
				END					AS Moneda						
	/*51*/	,   CASE T1.Currency WHEN ''USD''
						THEN  CASE T1.Rate WHEN 0
											THEN ISNULL(CONVERT(Decimal(18,4),(T2.Rate)),0.0)
										ELSE ISNULL(CONVERT(Decimal(18,4),(T1.Rate)),0.0)
							  END
						ELSE 0.0
				END					AS FactorConversion
	/*52*/	, ''''					AS DescuentoOtraMoneda
	/*53*/	, ''''					AS RecargoOtraMoneda
	/*54*/	,   CASE T1.Currency WHEN ''USD''
						THEN ISNULL(STR(LineTotal),'''')
						ELSE ''''
				END						AS ValorItemOtraMoneda

	/*55*/	, ''''					AS PrecioOtraMoneda2
	/*56*/	, ''''					AS Moneda			
	/*57*/	, ''''					AS FactorConversion
	/*58*/	, ''''					AS DescuentoOtraMoneda
	/*59*/	, ''''					AS RecargoOtraMoneda
	/*60*/	, ''''					AS ValorItemOtraMoneda
	/*61*/	, CASE  WHEN T1.DiscPrcnt = 0 OR T1.DiscPrcnt < 0.01
				THEN ''''
				ELSE SUBSTRING (REPLACE(CONVERT(Decimal(5,2), ROUND(T1.DiscPrcnt, 2)), '','', ''.''), 1, 5)
			  END					AS PorcentajeDescuento
	/*62*/	, ''''					AS MontoDescuento

	/*63*/	, ''''					AS TipoDescuento1
	/*64*/	, ''''					AS ValorDescuento

	/*65*/	, ''''					AS TipoDescuento2
	/*66*/	, ''''					AS ValorDescuento

	/*67*/	, ''''					AS TipoDescuento3
	/*68*/	, ''''					AS ValorDescuento

	/*69*/	, ''''					AS TipoDescuento4
	/*70*/	, ''''					AS ValorDescuento

	/*71*/	, ''''					AS TipoDescuento5
	/*72*/	, ''''					AS ValorDescuento

	/*73*/	, ''''					AS PorcentajeRecargo
	/*74*/	, ''''					AS MontoRecargo

	/*75*/	, ''''					AS TipoRecargo1
	/*76*/	, ''''					AS ValorRecargo

	/*77*/	, ''''					AS TipoRecargo2
	/*78*/	, ''''					AS ValorRecargo

	/*79*/	, ''''					AS TipoRecargo3
	/*80*/	, ''''					AS ValorRecargo

	/*81*/	, ''''					AS TipoRecargo4
	/*82*/	, ''''					AS ValorRecargo

	/*83*/	, ''''					AS TipoRecargo5
	/*84*/	, ''''					AS ValorRecargo
	
	/*85*/	, ISNULL(T5.WTCode, '''')	AS CodigoImpuestoAdicional
	/*86*/	, ''''						AS CodigoImpuestoAdicional

	/*87*/	, CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
				THEN	
					REPLACE(CONVERT(Decimal(16,4), "TotalFrgn"), '','', ''.'')
				ELSE	
					REPLACE(CONVERT(Decimal(16,0), ROUND(LineTotal, 0)), '','', ''.'')	
			  END						   AS MONTOITEM
	/*88*/	, ISNULL(T1.UomCode, ''--'')   AS UNIDADVENTACP1
	/*89*/	, CASE T1.Currency WHEN ''USD''
						THEN REPLACE(CONVERT(Decimal(16,2), LineTotal), '','', ''.'') 
						ELSE ''''
				END					AS MONTOOTRAMONEDACp2
	/*90*/	, ISNULL(T4.DistNumber,'''')	AS CampoPersonalizado3
	/*91*/	, ISNULL(L0.BatchNum,'''')		AS CampoPersonalizado4
	/*92*/	, ''''					AS CampoPersonalizado5
	/*93*/	, ''''					AS CampoPersonalizado6
	/*94*/	, CASE  '+@TDetail+ N'  
				WHEN 2 THEN /* 1 Linea de Texto Final */
					CASE T1.LineNum WHEN(SELECT MAX(LineNum)
										FROM '+@LTable+ N'
										WHERE DocEntry = '+ @DocEntry + N')	
						THEN  	
							ISNULL(SUBSTRING(Dscription, 0, 101) + ''****'' + REPLACE ( CAST((SELECT TOP 1 LineText FROM '+@L10Table+ N' WHERE DocEntry = '+ @DocEntry + N' AND LineType=''T'' ORDER BY LineSeq DESC) AS NVARCHAR(100)) , CHAR(13), ''**''), SUBSTRING(Dscription, 0, 101))

						ELSE
							SUBSTRING(Dscription, 0, 101)
					END
				WHEN 3 THEN /* Intercalado (Articulo-Texto) */
							ISNULL(SUBSTRING(Dscription, 0, 101) + ''**'' + REPLACE ( CAST((SELECT TOP 1 LineText FROM '+@L10Table+ N' WHERE DocEntry = '+ @DocEntry + N' AND LineType=''T'' AND AftLineNum = T1.LineNum ORDER BY LineSeq ASC) AS NVARCHAR(100)) , CHAR(13), ''**''), SUBSTRING(Dscription, 0, 101))

				ELSE  /* Sin Linea de Texto */
					SUBSTRING(Dscription, 0, 101)
			 END			AS DescripcionExtendida

	FROM '+@HTable+ N'  T0 INNER JOIN '+@LTable+ N' T1 ON T0.DocEntry=T1.DocEntry
				LEFT JOIN '+@L5Table+ N'  T5 ON T1.LineNum=T5.LineNum AND T0.DocEntry = T5.AbsEntry
				LEFT JOIN OITM I0 ON T1.ItemCode=I0.ItemCode
				LEFT JOIN ORTT T2 ON T2.RateDate = T0.TaxDate and T2.Currency=''CLP''
				LEFT JOIN IBT1 L0 ON T1."DocEntry" = L0."BaseEntry" AND T1."LineNum" = L0."BaseLinNum" AND T1."ObjType" = L0."BaseType" AND L0."Direction"=1
				LEFT JOIN OBTN L1 ON L0."ItemCode" = L1."ItemCode" AND L0."BatchNum" = L1."DistNumber"
				LEFT JOIN SRI1 T3 ON T3.BaseEntry = T0.DocEntry AND T3.BaseType = T1.ObjType  AND T3.BaseLinNum = T1.LineNum 
				LEFT JOIN OSRN AS T4 ON T3.ItemCode = T4.ItemCode AND T3.SysSerial = T4.SysNumber 
	WHERE T1.DocEntry = '+ @DocEntry + N'

	ORDER BY T0.DOCNUM'
	
	IF (@HTable IS NULL OR @LTable = '') OR (@LTable IS NULL OR @LTable = '')
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END