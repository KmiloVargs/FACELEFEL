CREATE FUNCTION SEI_GETDOCHEADER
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
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '1');

	xSqlCommand :=
		'SELECT 
		  	'''||:xIndicator||'''	 AS TipoDocumento
			, IFNULL(CAST("FolioNum" AS NVARCHAR(12)), '''') AS FolioDocumento
			, CASE '||:xObjType||' WHEN 1250000001
				THEN  CAST((SELECT "PickDate" FROM OPKL WHERE OPKL."AbsEntry" = T1."PickIdNo") AS VARCHAR(10))
				ELSE CAST(T0."DocDate" AS VARCHAR(10))	
				END					AS FechaEmision
			, ''''					AS IndicadorNoRebaja
			, IFNULL("U_SEI_TDES", '''')			AS TipoDespacho
			, CASE '||:xIndicator||' WHEN 52
				THEN IFNULL("U_SEI_ITRS", '''')
				ELSE ''''
				END					AS IndicadorTraslado
			, ''''					AS TipoImpresion
			, IFNULL("U_SEI_ISER", '''')			AS IndicadorServicio
			, ''''					AS IndicadorMontosBrutos
			, ''''					AS IndicadorMontosNetos
			, CASE	WHEN OCTG."PayDuMonth" = ''N'' AND
				IFNULL(OCTG."ExtraMonth",0) = 0 AND
				IFNULL(OCTG."ExtraDays",0) = 0 AND
				IFNULL(OCTG."InstNum",0) = 0 AND
				IFNULL(OCTG."TolDays",0) = 0
				THEN ''1'' 
				ELSE ''2''
				END					AS FormaPago
			, ''''					AS FormaPagoExportacion
			, ''''					AS FechaCancelacion
			, ''''					AS MontoCancelado
			, ''''					AS SaldoInsoluto
			, ''''					AS FechaPago1
			, ''''					AS MontoPago1
			, ''''					AS GlosaPago1
			, ''''					AS FechaPago2
			, ''''					AS MontoPago2
			, ''''					AS GlosaPago2
			, ''''					AS FechaPago3
			, ''''					AS MontoPago3
			, ''''					AS GlosaPago3
			, ''''					AS FechaPago4
			, ''''					AS MontoPago4
			, ''''					AS GlosaPago4
			, ''''					AS PeriodoDesde
			, ''''					AS PeriodoHasta
			, ''''					AS MedioPago
			, ''''					AS TipoCuentaPago
			, ''''					AS NumeroCuentaPago
			, ''''					AS BancoPago
			, ''''					AS CodigoTerminosPago
			, ''''					AS GlosaTerminoPago
			, ''''					AS DiasTerminoPago
			, CASE '||:xObjType||' WHEN 1250000001
				THEN  CAST((SELECT "PickDate" FROM OPKL WHERE OPKL."AbsEntry" = T1."PickIdNo") AS VARCHAR(10))
				ELSE CAST( T0."DocDueDate" AS VARCHAR(10))	
				END					AS FechaVencimiento

			FROM '||xHTable||' T0 LEFT JOIN OSLP ON T0."SlpCode" = OSLP."SlpCode"
									LEFT JOIN OCTG ON T0."GroupNum" = OCTG."GroupNum"
									LEFT JOIN '||:xLTable||' T1 ON T1."DocEntry" = T0."DocEntry" and T1."LineNum"=0

			WHERE T0."DocEntry" = '||:xDocEntry;


	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END