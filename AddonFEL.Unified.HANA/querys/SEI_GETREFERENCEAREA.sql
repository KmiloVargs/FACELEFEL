CREATE FUNCTION SEI_GETREFERENCEAREA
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
		WHERE "DocEntry" = '||:xDocEntry||' AND U_SEI_FOREF5 IS NOT NULL)';
				
		/*UNION 
		(SELECT 
				NumAtCard	AS FolioReferencia,
				''801''		AS TipoDocumentoReferencia,
				CONVERT(char(10), DocDate,126) AS FechaReferencia,
				''''		AS CodigoReferencia,
				''''		AS RazonReferencia
		FROM '+@HTable+ N' T0		
		WHERE DocEntry = '||:xDocEntry||' AND NumAtCard IS NOT NULL AND NumAtCard != '''')   
		) REF'*/

		/*AND ISNUMERIC(NumAtCard) = 1*/
	

	IF (xHTable IS NULL OR xLTable = '') OR (xLTable IS NULL OR xLTable = '')
		THEN
			xSqlCommand := '';
		END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END