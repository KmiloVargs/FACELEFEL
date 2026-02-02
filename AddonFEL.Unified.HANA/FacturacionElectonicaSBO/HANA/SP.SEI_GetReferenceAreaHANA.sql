CREATE FUNCTION SEI_GETREFERENCEAREA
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
	xRef NVARCHAR(10);
BEGIN
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '1');
	SELECT U_SEI_AREF INTO xRef FROM OADM;
	
	IF (xRef = 'S')
	THEN
		xSqlCommand := 'SELECT	 Tipodocumentoreferencia , 
			 '''' AS IndicadorReferanciaGlobal , 
              Folioreferencia , 
              Fechareferencia , 
              Codigoreferencia, 
              Razonreferencia 
			FROM  ( 
			SELECT DISTINCT (CASE T1."BaseType" 
                    WHEN 15 THEN Cast(T15."FolioNum" AS NVARCHAR(100)) 
                    WHEN 14 THEN Cast(T14."FolioNum" AS NVARCHAR(100)) 
                    WHEN 13 THEN Cast(T13."FolioNum" AS NVARCHAR(100)) 
                    WHEN 17 THEN Cast(T17."DocNum" AS NVARCHAR(100)) 
                    ELSE '''' 
                  END)   AS FolioReferencia, 
                CASE T1."BaseType" 
                  WHEN 15 THEN T15."Indicator" 
                  WHEN 14 THEN T14."Indicator" 
                  WHEN 13 THEN T13."Indicator" 
                  WHEN 17 THEN ''802''
                  ELSE '''' 
                END       AS TipoDocumentoReferencia, 
                CASE T1."BaseType" 
                  WHEN 15 THEN (TO_NVARCHAR(T15."DocDate", ''YYYY-MM-DD''))
                  WHEN 14 THEN (TO_NVARCHAR(T14."DocDate", ''YYYY-MM-DD''))
                  WHEN 13 THEN (TO_NVARCHAR(T13."DocDate", ''YYYY-MM-DD'')) 
                  WHEN 17 THEN (TO_NVARCHAR(T17."DocDate", ''YYYY-MM-DD'')) 
                  ELSE '''' 
                END        AS FechaReferencia, 
                CASE IFNULL(T0.U_SEI_CREF, 0) 
                  WHEN 0 THEN '''' 
                  ELSE T0.U_SEI_CREF 
                END        AS CodigoReferencia, 
                T0.U_SEI_RAREF AS RazonReferencia 
FROM '||xLTable||' T1 INNER JOIN '||xHTable||' T0 ON T0."DocEntry" = T1."DocEntry"LEFT JOIN odln T15  ON T1."BaseEntry" = T15."DocEntry" AND T15."Indicator" IS NOT NULL 
AND T15."Indicator" != ''NT'' AND T1."BaseType" = ''15'' LEFT JOIN orin T14  ON T1."BaseEntry" = T14."DocEntry" AND T14."Indicator" IS NOT NULL AND T14."Indicator" != ''NT'' AND T1."BaseType" = ''14'' 
LEFT JOIN '||xHTable||' T13 ON T1."BaseEntry" = T13."DocEntry" AND T13."Indicator" IS NOT NULL AND T13."Indicator" != ''NT'' AND T13."Indicator" != ''11'' AND T1."BaseType" = ''13'' 
LEFT JOIN ordr T17  ON T1."BaseEntry" = T17."DocEntry" AND T1."BaseType" = ''17'' WHERE  T0."DocEntry" = '||:xDocEntry||' AND((T1."BaseType" = ''15'' AND T15."FolioNum" IS NOT NULL)OR (T1."BaseType" = ''14''  AND		T14."FolioNum" IS NOT NULL ) OR 
(T1."BaseType" = ''13'' AND T13."FolioNum" IS NOT NULL )  OR ( T1."BaseType" = ''17'' AND T17."DocNum" IS NOT NULL)) 
 UNION     
(SELECT 
''1''                            AS FolioReferencia, 
''OB1''                           AS TipoDocumentoReferencia, 
(TO_NVARCHAR("DocDate", ''YYYY-MM-DD'')) AS FechaReferencia, 
''''                              AS CodigoReferencia, 
Substring(IFNULL(Replace(Replace("Comments", Char(10), '' ''), Char(13), '' '' ), ''''), 1, 90)  AS RazonReferencia 
FROM   '||xHTable||' T0      WHERE "DocEntry" = '||:xDocEntry||') 
UNION 
(SELECT 
''1''                             AS FolioReferencia, 
''OB2''                           AS TipoDocumentoReferencia, 
(TO_NVARCHAR("DocDate", ''YYYY-MM-DD''))  AS FechaReferencia, 
''''                              AS CodigoReferencia, 
Substring(IFNULL(Replace(Replace("Comments", Char(10), '' ''), Char(13), '' '' ), ''''), 91, 90)  AS RazonReferencia 
FROM   '||xHTable||' T0 
WHERE "DocEntry" = '||:xDocEntry||')
UNION 
(SELECT 
''1''                             AS FolioReferencia, 
''OB3''                           AS TipoDocumentoReferencia, 
(TO_NVARCHAR("DocDate", ''YYYY-MM-DD''))  AS FechaReferencia, 
''''                              AS CodigoReferencia, 
Substring(IFNULL(Replace(Replace("Comments", Char(10), '' ''), Char(13), '' '' ), ''''), 181, 90)  AS RazonReferencia 
FROM   '||xHTable||' T0 
WHERE "DocEntry" = '||:xDocEntry||')
UNION
(SELECT 
	  CAST(T0."U_SEI_FOREF" AS NVARCHAR(100))	AS FolioReferencia
	, T0."U_SEI_INREF"	AS TipoDocumentoReferencia
	, TO_NVARCHAR(T0."U_SEI_FEREF", ''YYYY-MM-DD'') AS FechaReferencia
	, CASE IFNULL(T0."U_SEI_CREF",0) WHEN 0 
									THEN ''''	
								   ELSE T0."U_SEI_CREF"
	  END				AS CodigoReferencia
	, T0."U_SEI_RAREF"	AS RazonReferencia
FROM '||xHTable||' T0
WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF" IS NOT NULL)
UNION
(SELECT 
	  CAST(T0."U_SEI_FOREF2" AS NVARCHAR(100))		AS FolioReferencia
	, T0."U_SEI_INREF2"		AS TipoDocumentoReferencia
	, TO_NVARCHAR(T0."U_SEI_FEREF2", ''YYYY-MM-DD'') AS FechaReferencia
	, CASE IFNULL(T0."U_SEI_CREF2",0) WHEN 0 
									THEN ''''	
								   ELSE T0."U_SEI_CREF2" 
	  END				AS CodigoReferencia
	, T0."U_SEI_RAREF2"		AS RazonReferencia
FROM '||xHTable||' T0
WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF2" IS NOT NULL)
UNION
(SELECT 
	  CAST(T0."U_SEI_FOREF3" AS NVARCHAR(100))		AS FolioReferencia
	, T0."U_SEI_INREF3"		AS TipoDocumentoReferencia
	, TO_NVARCHAR(T0."U_SEI_FEREF3", ''YYYY-MM-DD'') AS FechaReferencia
	, CASE IFNULL(T0."U_SEI_CREF3",0) WHEN 0 
									THEN ''''	
								   ELSE T0."U_SEI_CREF3"
	  END					AS CodigoReferencia
	, T0."U_SEI_RAREF3"		AS RazonReferencia
FROM '||xHTable||' T0
WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF3" IS NOT NULL)
) REF ';
	ELSE
		/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
		TipoDocumentoReferencia
		, '''' AS IndicadorReferanciaGlobal
		, FolioReferencia
		, FechaReferencia
		, CodigoReferencia
		, RazonReferencia
	FROM					
		(SELECT 
			  CAST(T0."U_SEI_FOREF" AS NVARCHAR(100))	AS FolioReferencia
			, T0."U_SEI_INREF"	AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."U_SEI_FEREF", ''YYYY-MM-DD'') AS FechaReferencia
			, CASE IFNULL(T0."U_SEI_CREF",0) WHEN 0 
											THEN ''''	
										   ELSE T0."U_SEI_CREF"
			  END				AS CodigoReferencia
			, T0."U_SEI_RAREF"	AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF" IS NOT NULL
		UNION						
		SELECT 
			  CAST(T0."U_SEI_FOREF2" AS NVARCHAR(100))		AS FolioReferencia
			, T0."U_SEI_INREF2"		AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."U_SEI_FEREF2", ''YYYY-MM-DD'') AS FechaReferencia
			, CASE IFNULL(T0."U_SEI_CREF2",0) WHEN 0 
											THEN ''''	
										   ELSE T0."U_SEI_CREF2" 
			  END				AS CodigoReferencia
			, T0."U_SEI_RAREF2"		AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF2" IS NOT NULL	
		UNION		
		SELECT 
			  CAST(T0."U_SEI_FOREF3" AS NVARCHAR(100))		AS FolioReferencia
			, T0."U_SEI_INREF3"		AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."U_SEI_FEREF3", ''YYYY-MM-DD'') AS FechaReferencia
			, CASE IFNULL(T0."U_SEI_CREF3",0) WHEN 0 
											THEN ''''	
										   ELSE T0."U_SEI_CREF3"
			  END					AS CodigoReferencia
			, T0."U_SEI_RAREF3"		AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF3" IS NOT NULL	
		UNION
		SELECT 
			  CAST(T0."U_SEI_FOREF4" AS NVARCHAR(100))		AS FolioReferencia
			, T0."U_SEI_INREF4"		AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."U_SEI_FEREF4", ''YYYY-MM-DD'') AS FechaReferencia
			, CASE IFNULL(T0."U_SEI_CREF4",0) WHEN 0 
											THEN ''''	
										   ELSE T0."U_SEI_CREF4"
			  END					AS CodigoReferencia
			, T0."U_SEI_RAREF4"		AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||' AND "U_SEI_FOREF4" IS NOT NULL		
		UNION						
		SELECT 
			  CAST(T0."U_SEI_FOREF5" AS NVARCHAR(100))		AS FolioReferencia
			, T0."U_SEI_INREF5"		AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."U_SEI_FEREF5", ''YYYY-MM-DD'') AS FechaReferencia
			, CASE IFNULL(T0."U_SEI_CREF5",0) WHEN 0 
											THEN ''''	
										   ELSE T0."U_SEI_CREF5"
			  END					AS CodigoReferencia
			, T0."U_SEI_RAREF5"		AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||' AND U_SEI_FOREF5 IS NOT NULL
		UNION
		SELECT
			  ''1'' 			AS FolioReferencia
			, ''OB1''		 	AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."DocDate", ''YYYY-MM-DD'') AS FechaReferencia
			, ''''				AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(IFNULL(T0."Comments",''''), 1, 90), CHAR(13), '' ''), CHAR(10), '' '') AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||'	
		UNION
		SELECT
			  ''1'' 			AS FolioReferencia
			, ''OB2''		 	AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."DocDate", ''YYYY-MM-DD'') AS FechaReferencia
			, ''''				AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(IFNULL(T0."Comments",''''), 91, 90), CHAR(13), '' ''), CHAR(10), '' '') AS RazonReferencia
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||'
		UNION
		SELECT
			  ''1'' 			AS FolioReferencia
			, ''OB3''		 	AS TipoDocumentoReferencia
			, TO_NVARCHAR(T0."DocDate", ''YYYY-MM-DD'') AS FechaReferencia
			, ''''				AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(IFNULL(T0."Comments",''''), 181, 90), CHAR(13), '' ''), CHAR(10), '' '') AS RazonReferencia			
		FROM '||xHTable||' T0
		WHERE "DocEntry" = '||:xDocEntry||')';
	END IF;
	
	IF (xHTable IS NULL OR xLTable = '') OR (xLTable IS NULL OR xLTable = '')
		THEN
			xSqlCommand := '';
		END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END