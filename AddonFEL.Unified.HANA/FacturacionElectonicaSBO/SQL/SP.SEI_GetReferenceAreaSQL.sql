CREATE FUNCTION [dbo].[SEI_GetReferenceArea] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @HTable varchar(MAX), @LTable varchar(MAX),
			@sqlCommand varchar(MAX), @Ref varchar(10)

	
	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @LTable = dbo.SEI_GetLineTable(@ObjType,'1')
	SET @Ref = (select U_SEI_AREF FROM OADM);
		
IF (@Ref = 'S')
	BEGIN
		SET @sqlCommand =
	N'SELECT 
	/*00*/	TipoDocumentoReferencia
	/*01*/, '''' AS IndicadorReferanciaGlobal
	/*02*/, FolioReferencia
	/*03*/, FechaReferencia
	/*04*/, CodigoReferencia
	/*05*/, RazonReferencia
	FROM
		/*REFERENCIAS AUTOMATICAS POR LINEAS DEL DOCUMENTO*/
		(SELECT 
			DISTINCT (CASE T1.BaseType WHEN 15
								THEN CAST(T15.FolioNum AS NVARCHAR(100))
							WHEN 14
								THEN CAST(T14.FolioNum AS NVARCHAR(100))
							WHEN 13
								THEN CAST(T13.FolioNum AS NVARCHAR(100))
							WHEN 17
								THEN CAST(T17.DocNum AS NVARCHAR(100))
							ELSE ''''
					END)	AS FolioReferencia
		,	CASE T1.BaseType WHEN 15
								THEN T15.Indicator
							WHEN 14
								THEN T14.Indicator
							WHEN 13
								THEN T13.Indicator
							WHEN 17
								THEN ''802''
							ELSE ''''
			END				AS TipoDocumentoReferencia
		,	CASE T1.BaseType WHEN 15
								THEN CONVERT(char(10), T15.DocDate,126)
							WHEN 14
								THEN CONVERT(char(10), T14.DocDate,126)
							WHEN 13
								THEN CONVERT(char(10), T13.DocDate,126)
							WHEN 17
								THEN CONVERT(char(10), T17.DocDate,126)
							ELSE ''''
			END			AS FechaReferencia
		, CASE ISNULL(T0.U_SEI_CREF,0)		WHEN 0 
											THEN ''''	
										    ELSE T0.U_SEI_CREF 
		  END								AS CodigoReferencia
		, T0.U_SEI_RAREF					AS RazonReferencia
		FROM '+@LTable+ N' T1	INNER JOIN '+@HTable+ N' T0 ON T0.DocEntry= T1.DocEntry 

						LEFT JOIN ODLN T15 ON	T1.BaseEntry = T15.DocEntry 
											AND T15.Indicator IS NOT NUll 
											AND T15.Indicator != ''NT''
											AND T1.BaseType = ''15''
						LEFT JOIN ORIN T14 ON T1.BaseEntry = T14.DocEntry
											AND T14.Indicator IS NOT NUll 
											AND T14.Indicator != ''NT''
											AND T1.BaseType = ''14''
						LEFT JOIN OINV T13 ON T1.BaseEntry = T13.DocEntry  
											AND T13.Indicator IS NOT NUll 
											AND T13.Indicator != ''NT''
											AND T13.Indicator !=''11''
											AND T1.BaseType = ''13''
						LEFT JOIN ORDR T17 ON T1.BaseEntry = T17.DocEntry  
											AND T1.BaseType = ''17''									
		WHERE T0.DocEntry = '+@DocEntry+ N'
				AND (	(T1.BaseType = ''15'' AND T15.FolioNum IS NOT NULL)
					OR	(T1.BaseType = ''14'' AND T14.FolioNum IS NOT NULL)
					OR	(T1.BaseType = ''13'' AND T13.FolioNum IS NOT NULL)
					OR	(T1.BaseType = ''17'' AND T17.DocNum IS NOT NULL))	
		UNION				
		(SELECT 
				NumAtCard	AS FolioReferencia,
				''801''		AS TipoDocumentoReferencia,
				CONVERT(char(10), DocDate,126) AS FechaReferencia,
				''''		AS CodigoReferencia,
				''''		AS RazonReferencia
		FROM '+@HTable+ N' T0		
		WHERE DocEntry = '+@DocEntry+ N' AND NumAtCard IS NOT NULL AND NumAtCard != '''') 
		
		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB1''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 1, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')

		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB2''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 91, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')
		 
		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB3''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 181, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')

		UNION
		(SELECT 
				CAST(T0.U_SEI_FOREF AS NVARCHAR(100))	AS FolioReferencia
			, T0.U_SEI_INREF	AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF 
			  END				AS CodigoReferencia
			, T0.U_SEI_RAREF	AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF IS NOT NULL)
		
		UNION						
		(SELECT 
				CAST(T0.U_SEI_FOREF2 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF2		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF2,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF2,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF2 
			  END				AS CodigoReferencia
			, T0.U_SEI_RAREF2		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF2 IS NOT NULL)		
		
		UNION		
		(SELECT 
				CAST(T0.U_SEI_FOREF3 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF3		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF3,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF3,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF3
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF3		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF3 IS NOT NULL)		
		
		UNION
		(SELECT 
				CAST(T0.U_SEI_FOREF4 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF4		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF4,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF4,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF4
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF4		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF4 IS NOT NULL)		
		
		UNION						
		(SELECT 
				CAST(T0.U_SEI_FOREF5 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF5		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF5,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF5,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF5
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF5		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF5 IS NOT NULL)

		) REF'
	END
	ELSE
	BEGIN
		SET @sqlCommand =
	N'SELECT 
	/*00*/	TipoDocumentoReferencia
	/*01*/, '''' AS IndicadorReferanciaGlobal
	/*02*/, FolioReferencia
	/*03*/, FechaReferencia
	/*04*/, CodigoReferencia
	/*05*/, RazonReferencia
	FROM
		(
							
		(SELECT 
				CAST(T0.U_SEI_FOREF AS NVARCHAR(100))	AS FolioReferencia
			, T0.U_SEI_INREF	AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF 
			  END				AS CodigoReferencia
			, T0.U_SEI_RAREF	AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF IS NOT NULL)
		
		UNION						
		(SELECT 
				CAST(T0.U_SEI_FOREF2 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF2		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF2,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF2,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF2 
			  END				AS CodigoReferencia
			, T0.U_SEI_RAREF2		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF2 IS NOT NULL)		
		UNION		
		(SELECT 
				CAST(T0.U_SEI_FOREF3 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF3		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF3,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF3,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF3
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF3		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF3 IS NOT NULL)		
		UNION
		(SELECT 
				CAST(T0.U_SEI_FOREF4 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF4		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF4,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF4,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF4
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF4		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF4 IS NOT NULL)		
		
		UNION						
		(SELECT 
				CAST(T0.U_SEI_FOREF5 AS NVARCHAR(100))		AS FolioReferencia
			, T0.U_SEI_INREF5		AS TipoDocumentoReferencia
			, CONVERT(char(10), T0.U_SEI_FEREF5,126) AS FechaReferencia
			, CASE ISNULL(T0.U_SEI_CREF5,0) WHEN 0 
											THEN ''''	
										   ELSE T0.U_SEI_CREF5
			  END					AS CodigoReferencia
			, T0.U_SEI_RAREF5		AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N' AND U_SEI_FOREF5 IS NOT NULL)
				
		/*UNION 
		(SELECT 
				NumAtCard	AS FolioReferencia,
				''801''		AS TipoDocumentoReferencia,
				CONVERT(char(10), DocDate,126) AS FechaReferencia,
				''''		AS CodigoReferencia,
				''''		AS RazonReferencia
		FROM '+@HTable+ N' T0		
		WHERE DocEntry = '+@DocEntry+ N' AND NumAtCard IS NOT NULL AND NumAtCard != '''')*/
		
		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB1''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 1, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')

		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB2''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 91, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')
		 
		UNION
		(SELECT 
			  ''1''		AS FolioReferencia
			, ''OB3''		AS TipoDocumentoReferencia
			, CONVERT(char(10), DocDate,126) AS FechaReferencia
			, ''''					AS CodigoReferencia
			, REPLACE(REPLACE(SUBSTRING(ISNULL(Comments,''''), 181, 90), CHAR(13), ''''), CHAR(10), '''') AS RazonReferencia
		FROM '+@HTable+ N' T0
		WHERE DocEntry = '+@DocEntry+ N')
		  
		) REF
		ORDER BY TipoDocumentoReferencia'

		/*AND ISNUMERIC(NumAtCard) = 1*/
	

	END
	
	

	IF (@HTable IS NULL OR @LTable = '') OR (@LTable IS NULL OR @LTable = '')
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END