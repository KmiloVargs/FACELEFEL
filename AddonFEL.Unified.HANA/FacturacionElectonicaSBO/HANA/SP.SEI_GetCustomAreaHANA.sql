-- =============================================
-- Description:	<Get the Custom Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETCUSTOMAREA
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

	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;
	Select xLTable INTO xLTable From SEI_GETLINETABLE(:xObjType, '1') LIMIT 1;

	xSqlCommand =
	'SELECT 
		/*00*/	CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN "DocTotalFC"
					ELSE "DocTotal"
				END					AS "MontoPalabras"
	    /*01*/, OCTG."PymntGroup"		AS "CondicionPago"
		/*02*/, OSLP."SlpName"		AS Vendedor
		/*03*/, "DocNum"				AS "FolioSAP"
		/*04*/, REPLACE(REPLACE(T0."Comments", CHAR(13), '' ''), CHAR(10), '' '') AS Observaciones
		/*05*/, ''''					AS "NotificacionesSII-Acepta"
		/*06*/, ''''					AS "NotificacionesSII-Reparo"
		/*07*/, REPLACE(REPLACE(SUBSTRING(IFNULL((SELECT IFNULL("U_SEI_CRESII",'''') FROM OADM),''''), 1, 100), CHAR(13), '' ''), CHAR(10), '' '') AS "NotificacionesSII-Rechazo"
		/*08*/, ''''					AS "NotificacionesCliente-Acepta"
		/*09*/, REPLACE(REPLACE(SUBSTRING(IFNULL((Select IFNULL("U_SEI_CRECLI",'''') FROM OADM),''''), 1, 100), CHAR(13), '' ''), CHAR(10), '' '') AS "NotificacionesCliente-Rechaza"
	    /*10*/, ''''					AS "NotificacionesReboteCorreo"
	    /*11*/, ''''					AS "PlantillaEnivioCorreoCliente"
		/*12*/, ''''					AS "PlantillaEnvioCorreoInterno"
		/*13*/, ''''					AS "CorreoPDF"
		/*14*/, ''''					AS "CorreoXML"
		/*15*/, ''''					AS "Imagen"
		/*16*/, ''''					AS "ImpresoraRemota"
		/*17*/, ''''					AS "CopiasNormal"
		/*18*/, ''''					AS "CopiasCedibles"
		/*19*/, ''''					AS "TipoDetalle"
		/*20*/, ''''					AS "Personalizado General"
		/*21*/, (Select IFNULL("U_SEI_OFISII",'''') FROM OADM)		AS "OficinaSII"
		/*22*/, IFNULL(T0."TrackNo",'''') AS "TrackNo"
		/*23*/, T0."CardCode"			AS CardCode
		/*24*/, CASE "U_SEI_CLAUSULAV" WHEN 0
					THEN ''''
					ELSE IFNULL(CAST("U_SEI_CLAUSULAV" AS NVARCHAR), '''')
				END 				AS ClausulaV
		/*25*/, ''''
		/*26*/, REPLACE(REPLACE(T0."Address", CHAR(10), '' ''), CHAR(13), '' '')	AS Address
		/*27*/, ''''
		/*28*/, T0."DocCur"			AS Moneda
		/*29*/, ''''				AS NOUSAR

		/*30*/, ''6''				AS COLUMNAS_DETALLE
			
		/*31*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''CODIGO CODE''
					ELSE ''CODIGO''
				END					AS COLUMNA_DETALLE_1
		/*32*/, ''3.0cm''			AS ANCHO_COLUMNA_1
		/*33*/, ''D4''				AS DATO_COLUMNA_1
		/*34*/, ''C''				AS ALINEACION_COLUMNA_1

		/*35*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''DESCRIPCION DESCRIPTION''
					ELSE ''DESCRIPCION''
				END					AS COLUMNA_DETALLE_2
		/*36*/, CASE T0."DocType" WHEN ''S''
					THEN ''8.7cm''	
					ELSE ''10.1cm''
				END					AS ANCHO_COLUMNA_2
		/*37*/, ''D95''				AS DATO_COLUMNA_2
		/*38*/, ''L''				AS ALINEACION_COLUMNA_2

		/*39*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''U. MEDIDA U. MEASURE''
					ELSE ''U. MEDIDA''
				END					AS COLUMNA_DETALLE_3
		/*40*/, ''1.7cm''				AS ANCHO_COLUMNA_3
	    /*41*/, ''D49''				AS DATO_COLUMNA_3
		/*42*/, ''C''				AS ALINEACION_COLUMNA_3

		/*43*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''CANTIDAD QUANTITY''
					ELSE ''CANTIDAD''
				END					AS COLUMNA_DETALLE_4
		/*44*/, ''2.0cm''				AS ANCHO_COLUMNA_4
		/*45*/, ''D30''				AS DATO_COLUMNA_4
		/*46*/, ''C''				AS ALINEACION_COLUMNA_4

	    /*47*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''PRECIO UNITARIO UNIT PRICE''
					ELSE ''PRECIO UNITARIO''
				END					AS COLUMNA_DETALLE_5
		/*48*/, CASE T0."DocType" WHEN ''S''
					THEN ''2.7cm''	
					ELSE ''1.8cm''
				END					AS ANCHO_COLUMNA_5

		/*49*/,  ''D46'' 			AS DATO_COLUMNA_5
		/*50*/, ''C''				AS ALINEACION_COLUMNA_5

		/*51*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
					THEN ''TOTAL AMOUNT''
					ELSE ''SUB-TOTAL''
				END					AS COLUMNA_DETALLE_6
		/*52*/, CASE T0."DocType" WHEN ''S''
					THEN ''2.7cm''	
					ELSE ''2.0cm''
				END					AS ANCHO_COLUMNA_6
		/*53*/,  ''D88'' 			AS DATO_COLUMNA_6
		/*54*/, ''C''				AS ALINEACION_COLUMNA_6

		/*55*/, ''''				AS COLUMNA_DETALLE_7
		/*56*/, ''''				AS ANCHO_COLUMNA_7
		/*57*/, ''''				AS DATO_COLUMNA_7
		/*58*/, ''''				AS ALINEACION_COLUMNA_7

		/*59*/, ''''				AS COLUMNA_DETALLE_8
	    /*60*/, ''''				AS ANCHO_COLUMNA_8
	    /*61*/, ''''				AS DATO_COLUMNA_8
		/*62*/, ''''				AS ALINEACION_COLUMNA_8

	    /*63*/, ''''				AS COLUMNA_DETALLE_9
		/*64*/, ''''				AS ANCHO_COLUMNA_9
		/*65*/, ''''				AS DATO_COLUMNA_9
		/*66*/, ''''				AS ALINEACION_COLUMNA_9
		
		/*67*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN 
							CASE T0."DocCur" 
								WHEN ''EUR'' THEN '' EUROS''
								WHEN ''USD'' THEN '' DOLARES US''
								WHEN ''US$'' THEN '' DOLARES US''
								ELSE ''DOLARES US''
							END
						ELSE ''PESOS''
			  END				 AS MONEDACONCAT
	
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