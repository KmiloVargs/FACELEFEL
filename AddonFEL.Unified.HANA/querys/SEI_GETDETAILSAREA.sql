CREATE FUNCTION SEI_GETDETAILSAREA 
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5000);
	xLTable NVARCHAR(5000);
	xL5Table NVARCHAR(5000);
	xsqlCommand NVARCHAR(5000);
BEGIN
		
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '1');
	SELECT xLTable INTO xL5Table FROM SEI_GETLINETABLE(:xObjType, '5');
			
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
		 T0."DocNum"
	 	,IFNULL("U_SEI_IDEX", '''') AS IndicadorExecion
		, ''''					AS TipoDocLiquidacion
		, IFNULL("U_SEI_CODMIN", '''')			AS TipoCodigoMineras						
		, IFNULL("U_SEI_ITEMIN", '''')			AS CodigoItemMineras
		, ''INT''				AS TipoCodigo
		, CASE T0."DocType" WHEN ''S'' 
			THEN ''SERV''
			ELSE T1."ItemCode"
			END					AS CodigoItem
		, ''''					AS TipoCodigo
		, ''''					AS CodigoItem
		, ''''					AS ItemEspeculado
		, ''''					AS RUTMandante
		, ''''					AS FolioTicket
		, ''''					AS FechaTicket
		, ''''					AS NombreEvento
		, ''''					AS TipoTicket
		, ''''					AS CodigoEvento
		, ''''					AS FechaHoraEvento
		, ''''					AS LugarEvento
		, ''''					AS UbicacionEvento
		, ''''					AS FilaUbicacion
		, ''''					AS AsientoUbicacion
		, ''''					AS IndicadorAgenteRetenedor
		, ''''					AS MontoBaseFaenamiento
		, ''''					AS MontoBaseMargenes
		, ''''					AS PrecioUnitarioNetoConsumidorFinal
		, CASE T0."DocType" WHEN ''S'' 
			THEN SUBSTRING("Dscription",0,80)
			ELSE SUBSTRING("Dscription",0,60)
		    END					AS NOMBREITEM
		, CASE T0."DocType" WHEN ''S'' 
			THEN SUBSTRING("Dscription",0,1000)
			ELSE SUBSTRING("Dscription",0,60)
		    END					AS DESCRIPCIONITEM
		, ''''					AS CantidadReferencia
		, ''''					AS UnidadReferencia
		, ''''					AS PrecioReferencia
		, CASE T0."DocType" WHEN ''S'' 
			THEN ''1''
			ELSE REPLACE(TO_DECIMAL("Quantity",18,2), '','', ''.'')
			END					AS CANTIDAD
		, ''''					AS SubCantidadDistribuida1
		, ''''					AS CodigoSubCantidad
		, ''''					AS TipoCodigoSubcantidad
		, ''''					AS SubCantidadDistribuida2
		, ''''					AS CodigoSubCantidad
		, ''''					AS TipoCodigoSubcantidad
		, ''''					AS SubCantidadDistribuida3
		, ''''					AS CodigoSubCantidad
		, ''''					AS TipoCodigoSubcantidad
		, ''''					AS SubCantidadDistribuida4
		, ''''					AS CodigoSubCantidad
		, ''''					AS TipoCodigoSubcantidad
		, ''''					AS SubCantidadDistribuida5
		, ''''					AS CodigoSubCantidad
		, ''''					AS TipoCodigoSubcantidad
		, CASE "DocType" WHEN ''S''
			THEN CAST(TO_INTEGER(ROUND("TotalSumSy", 0)) AS NVARCHAR)
			ELSE 
				(CASE "Price" WHEN  0
					THEN ''''
					ELSE REPLACE(TO_DECIMAL(ROUND("Price", 2),16,2), '','', ''.'')
					END)
			END					AS PRECIOUNITARIO
		, ''''					AS FechaElaboracion
		, ''''					AS FechaVencimiento
	  	, I0."InvntryUom"		AS UnidadMedida
		, ''''					AS PrecioOtraMoneda1
		, ''''					AS Moneda						
		, ''''					AS FactorConversion
		, ''''					AS DescuentoOtraMoneda
		, ''''					AS RecargoOtraMoneda
		, ''''					AS ValorItemOtraMoneda
		, ''''					AS PrecioOtraMoneda2
		, ''''					AS Moneda			
		, ''''					AS FactorConversion
		, ''''					AS DescuentoOtraMoneda
		, ''''					AS RecargoOtraMoneda
		, ''''					AS ValorItemOtraMoneda
		, CASE T1."DiscPrcnt" WHEN 0
			THEN ''''
			ELSE REPLACE(TO_DECIMAL(ROUND(T1."DiscPrcnt", 2),5,2), '','', ''.'')
			END		AS PorcentajeDescuento
		, ''''					AS MontoDescuento
		, ''''					AS TipoDescuento1
		, ''''					AS ValorDescuento
		, ''''					AS TipoDescuento2
		, ''''					AS ValorDescuento
		, ''''					AS TipoDescuento3
		, ''''					AS ValorDescuento
		, ''''					AS TipoDescuento4
		, ''''					AS ValorDescuento
		, ''''					AS TipoDescuento5
		, ''''					AS ValorDescuento
		, ''''					AS PorcentajeRecargo 
		, ''''					AS MontoRecargo
		, ''''					AS TipoRecargo1
		, ''''					AS ValorRecargo
		, ''''					AS TipoRecargo2
		, ''''					AS ValorRecargo
		, ''''					AS TipoRecargo3
		, ''''					AS ValorRecargo
		, ''''					AS TipoRecargo4
		, ''''					AS ValorRecargo
		, ''''					AS TipoRecargo5
		, ''''					AS ValorRecargo
		, IFNULL(T5."WTCode", '''')	AS CodigoImpuestoAdicional
		, ''''						AS CodigoImpuestoAdicional
		, "LineTotal"			AS MONTOITEM
		, ''''				AS MONTOOTRAMONEDA
		, ''''					AS CampoPersonalizado2
		, ''''					AS CampoPersonalizado3
		, ''''					AS CampoPersonalizado4
		, ''''					AS CampoPersonalizado5
		, ''''					AS CampoPersonalizado6
		, ''''					AS DescripcionExtendida
	FROM '||xHTable||'  T0 INNER JOIN '||xLTable||' T1 ON T0."DocEntry"=T1."DocEntry"
				LEFT JOIN '||xL5Table||'  T5 ON T1."LineNum"=T5."LineNum" AND T0."DocEntry" = T5."AbsEntry"
				LEFT JOIN OITM I0 ON T1."ItemCode"=I0."ItemCode"
				LEFT JOIN ORTT T2 ON T2."RateDate" = T0."TaxDate" and T2."Currency"=''CLP''
	WHERE T1."DocEntry" = '||:xDocEntry||'
	ORDER BY T0."DocNum"';
	
	IF (xHTable IS NULL OR xHTable = '') OR (xLTable IS NULL OR xLTable = '')
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END