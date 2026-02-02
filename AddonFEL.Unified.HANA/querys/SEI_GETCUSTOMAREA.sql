CREATE FUNCTION SEI_GETCUSTOMAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5000);
	xLTable NVARCHAR(5000);
	xSqlCommand NVARCHAR(5000);
BEGIN

	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;
	Select xLTable INTO xLTable From SEI_GETLINETABLE(:xObjType, '1') LIMIT 1;

	xSqlCommand =
	'SELECT 
	      "DocTotal"			AS "Monto Palabras"
		, OCTG."PymntGroup"		AS "Condicion de Pago"
		, "NumAtCard"			AS "OC o GD"
		, OSLP."SlpName"		AS Vendedor
		, "DocNum"				AS CodigoSAP
		, T0."Comments"			AS Observaciones
		, ''''					AS CorreoPDF
		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''''
			ELSE ''''
			  END				AS Juramento
		, IFNULL(T0."TrackNo",'''')
			AS "TrackNo"
		, T0."CardCode"			AS CardCode
		, CASE "U_SEI_CLAUSULAV" WHEN 0
			THEN ''''
			ELSE IFNULL(CAST("U_SEI_CLAUSULAV" AS NVARCHAR), '''')
			  END 				AS ClausulaV
		, ''''
		, REPLACE(REPLACE(T0."Address", CHAR(10), '' ''), CHAR(13), '' '')	
								AS Address
		, ''''
		, T0."DocCur"			AS Moneda
		, ''''					AS NOUSAR

		, ''6''					AS COLUMNAS_DETALLE
			
		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''CODIGO CODE''
			ELSE ''CODIGO''
			  END					AS COLUMNA_DETALLE_1
		, ''3.0cm''				AS ANCHO_COLUMNA_1
		, ''D6''				AS DATO_COLUMNA_1

		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''DESCRIPCION DESCRIPTION''
			ELSE ''DESCRIPCION''
			  END					AS COLUMNA_DETALLE_2
		, CASE T0."DocType" WHEN ''S''
			THEN ''9.0cm''	
		  ELSE ''10.4cm''
			  END					AS ANCHO_COLUMNA_2
		, ''D26''				AS DATO_COLUMNA_2

		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''U. MEDIDA U. MEASURE''
			ELSE ''U. MEDIDA''
			  END					AS COLUMNA_DETALLE_3
		, ''1.7cm''				AS ANCHO_COLUMNA_3
		, ''D49''				AS DATO_COLUMNA_3

		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''CANTIDAD QUANTITY''
			ELSE ''CANTIDAD''
			  END					AS COLUMNA_DETALLE_4
		, ''1.7cm''				AS ANCHO_COLUMNA_4
		, ''D30''				AS DATO_COLUMNA_4

		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN ''PRECIO UNITARIO UNIT PRICE''
						ELSE ''PRECIO UNITARIO''
			  END					AS COLUMNA_DETALLE_5
		, CASE T0."DocType" WHEN ''S''
			THEN ''2.7cm''	
			ELSE ''1.8cm''
			  END					AS ANCHO_COLUMNA_5

		, CASE (SELECT TOP 1 "Currency" FROM '||xLTable||' T1 WHERE T1."DocEntry" = '||xDocEntry||') 
			WHEN ''CLP'' 
			THEN  ''D46'' 
			ELSE ''D50'' 
			  END					AS DATO_COLUMNA_5

		, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''TOTAL AMOUNT''
			ELSE ''SUB-TOTAL''
			  END					AS COLUMNA_DETALLE_6
		, CASE T0."DocType" WHEN ''S''
			THEN ''2.7cm''	
		  	ELSE ''2.0cm''
			  END					AS ANCHO_COLUMNA_6
		, CASE (SELECT TOP 1 "Currency" FROM '||xLTable||' T1 WHERE T1."DocEntry" = '||xDocEntry||') 
			WHEN ''CLP'' 
			THEN  ''D88'' 
			ELSE ''D89'' 
			  END				AS DATO_COLUMNA_6

		, ''''				AS COLUMNA_DETALLE_7
		, ''''				AS ANCHO_COLUMNA_7
		, ''''				AS DATO_COLUMNA_7

		, ''''				AS COLUMNA_DETALLE_8
		, ''''				AS ANCHO_COLUMNA_8
		, ''''				AS DATO_COLUMNA_8

	    , ''''				AS COLUMNA_DETALLE_9
		, ''''				AS ANCHO_COLUMNA_9
	    , ''''				AS DATO_COLUMNA_9
	
		FROM '||xHTable||' T0	LEFT JOIN OSLP ON T0."SlpCode" = OSLP."SlpCode"
								LEFT JOIN OCTG ON T0."GroupNum" = OCTG."GroupNum"
								LEFT JOIN OCRD C0 ON C0."CardCode" = T0."CardCode"
								LEFT JOIN OPLN P0 ON C0."ListNum" = P0."ListNum"
		WHERE T0."DocEntry" = '||xDocEntry;
	
	IF :xHTable IS NULL OR :xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
	
END