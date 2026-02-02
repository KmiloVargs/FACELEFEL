-- =============================================
-- Description:	<Get the LC Details. This info will be required to build the file that will be send to FEBOS>
-- =============================================
CREATE FUNCTION [dbo].[SEI_LC_Details] 
(
	xObjType NVARCHAR(20),
	xFecha NVARCHAR(20)
)
RETURNS VARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN
	Declare @HTable VARCHAR(MAX),
			@L1Table VARCHAR(MAX),
			@L4Table VARCHAR(MAX),
			@L5Table VARCHAR(MAX),
			@sqlCommand VARCHAR(MAX),
			@condition VARCHAR(MAX)

			
	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @L1Table = dbo.SEI_GetLineTable(@ObjType,'1')
	SET @L4Table = dbo.SEI_GetLineTable(@ObjType,'4')
	SET @L5Table = dbo.SEI_GetLineTable(@ObjType,'5')


	IF @ObjType  = '18'
		BEGIN
			SET @condition = N' Indicator IN (''01'', ''03'', ''33'', ''30'', ''32'', ''34'', ''35'', ''39'', ''45'', ''46'', ''55'', ''56'', ''DI'') '
		END
	IF @ObjType  = '19'
		BEGIN
			SET @condition = N' Indicator IN (''60'', ''61'', ''DI'') '
		END


	SET @sqlCommand =
	N'	
WITH OI AS  
(  
	SELECT 
		  CONVERT(Decimal(18,0),SUM(TaxSumSys))	AS Total
		, CONVERT(Decimal(3,0),TaxRate)			AS Tasa
		, U_SEI_COIM							AS Codigo
		, DocEntry
		, ROW_NUMBER() OVER(PARTITION BY DocEntry ORDER BY T1.DocEntry, StaCode) AS RowNumber
	FROM '+@L4Table+N' T1 INNER JOIN OSTA II ON T1.StaCode = II.Code
	WHERE Type <> 1 AND U_SEI_NREC = ''N''
	GROUP BY TaxRate, U_SEI_COIM, DocEntry, StaCode

	UNION

	SELECT
	  CONVERT(DECIMAL(18,0),SUM(T1.WTAmntSC))	AS Total
	, T1.Rate									AS Tasa
	, II.WtCode									AS Codigo
	, AbsEntry as DocEntry
	, ROW_NUMBER() OVER(PARTITION BY AbsEntry ORDER BY T1.AbsEntry, T1.WtCode) AS RowNumber
	FROM '+@L5Table+N' T1 INNER JOIN OWHT II ON T1.WtCode = II.WtCode				
	GROUP BY T1.WtCode,T1.Rate, II.WtCode,AbsEntry

)  
	SELECT
/*00*/	  CASE Indicator WHEN ''01'' THEN ''30'' 
						 WHEN ''02'' THEN ''32'' 
						 WHEN ''03'' THEN ''33'' 
						 WHEN ''04'' THEN ''34'' 
						 WHEN ''05'' THEN ''55'' 
						 WHEN ''06'' THEN ''56'' 
						 WHEN ''07'' THEN ''60'' 
						 WHEN ''08'' THEN ''61'' 
						 WHEN ''DI'' THEN ''914''							
						ELSE Indicator
		  END			AS ''Tipo''
/*01*/	, ''''			AS ''Emisor''
/*02*/	, FolioNum		AS ''Folio''
/*03*/	, ''''			AS ''Anulado''
/*04*/	, VI.Tasa		AS ''Tipo Imp''
/*05*/	, ''''			AS ''Tasa Imp.''
/*06*/	, T0.DocEntry	AS ''Folio Interno''
/*07*/	, CONVERT(char(10), TaxDate,126)		
						AS ''Fecha''
/*08*/	, ''''			AS ''Sucursal''
/*09*/	, LicTradNum	AS ''Rut Receptor''
/*10*/	, CardName		AS ''Razon Social''
/*11*/	, VE.Total		AS ''Monto Exento''
/*12*/	, CASE Indicator WHEN ''34''
							THEN 0	
						 WHEN ''02''
							THEN 0	
						 WHEN ''04''
							THEN 0	
						 ELSE (ISNULL(DoctotalSy,0) - ISNULL(VatSumSy,0) - ISNULL(VE.Total,0) + ISNULL(T0.WTSumSC,0))
		  END			AS ''Monto Neto''
/*13*/	, VI.Total		AS ''Monto IVA''
/*14*/	, CASE  WHEN Indicator IN (''01'', ''03'',''05'',''06'',''07'',''08'')
					THEN (ISNULL(DoctotalSy,0) - ISNULL(VatSumSy,0) - ISNULL(VE.Total,0) + ISNULL(T0.WTSumSC,0))
				ELSE 0
		  END			AS ''MontoNeto AF''
/*15*/	, CASE WHEN Indicator IN (''01'', ''02'', ''03'', ''04'',''05'',''06'',''07'',''08'')
					THEN VI.Total
			   ELSE 0
		  END			AS ''IVA Activo Fijo''
/*16*/	, VNR.Codigo	AS ''Cod. No Recuperable''
/*17*/	, VNR.Total		AS ''Monto Iva No Recuperable''
/*18*/	, ''''			AS ''IVA Uso Comun''
/*19*/	, VO1.Codigo	AS ''Cod. Imp. 1''
/*20*/	, VO1.Tasa		AS ''Tas Imp. 1''
/*21*/	, VO1.Total		AS ''Monto Imp. 1''
/*22*/	, VO2.Codigo	AS ''Cod. Imp. 2''
/*23*/	, VO2.Tasa		AS ''Tas Imp. 2''
/*24*/	, VO2.Total		AS ''Monto Imp. 2''
/*25*/	, VO3.Codigo	AS ''Cod. Imp. 3''
/*26*/	, VO3.Tasa		AS ''Tas Imp. 3''
/*27*/	, VO3.Total		AS ''Monto Imp. 3''
/*28*/	, VO4.Codigo	AS ''Cod. Imp. 4''
/*29*/	, VO4.Tasa		AS ''Tas Imp. 4''
/*30*/	, VO4.Total		AS ''Monto Imp. 4''
/*31*/	, VO5.Codigo	AS ''Cod. Imp. 5''
/*32*/	, VO5.Tasa		AS ''Tas Imp. 5''
/*33*/	, VO5.Total		AS ''Monto Imp. 5''
/*34*/	, ONR.Total		AS ''Monto Sin Credito''
/*35*/	, T0.DocTotalSy	AS ''Monto Total''
/*36*/	, ''''			AS ''IVA no Retenido''
/*37*/	, ''''			AS ''Tabacos (Cigarros y Puros)''
/*38*/	, ''''			AS ''Tabacos (Cigarrillos)''
/*39*/	, ''''			AS ''Tabacos (Elaborados)''
/*40*/	, ''''			AS ''Imp. Vehiculos'' 
/*41*/	, DocNum
/*42*/	, Indicator

	FROM '+@HTable+N' T0 
		LEFT JOIN (SELECT  
						  CONVERT(Decimal(18,0),SUM(TaxSumSys))	AS Total
						, CONVERT(Decimal(3,0),TaxRate)			AS Tasa
						, StaCode								AS Codigo
						, DocEntry
					FROM '+@L4Table+N' T1
					WHERE StaCode = ''IVA''
					GROUP BY TaxRate, DocEntry, StaCode) VI ON T0.DocEntry = VI.DocEntry
		LEFT JOIN (SELECT  
						  CONVERT(Decimal(18,0),SUM(BaseSumSys))	AS Total
						, CONVERT(Decimal(3,0),TaxRate)			AS Tasa
						, StaCode								AS Codigo
						, DocEntry
					FROM '+@L4Table+N' T1
					WHERE StaCode = ''IVA_EXE''
					GROUP BY TaxRate, DocEntry, StaCode) VE ON T0.DocEntry = VE.DocEntry
		
		LEFT JOIN (SELECT --TOP 1 
					  CONVERT(DECIMAL(18,0),SUM(T1.TaxSumSys)) AS Total
					, TaxRate								   AS Tasa
					, II1.U_SEI_COIM						   AS Codigo
					, T1.DocEntry
					FROM '+@L4Table+N' T1 INNER JOIN OSTA II ON T1.StaCode = II.Code
										  INNER JOIN '+@L1Table+N' II1 ON T1.LineNum = II1.LineNum AND T1.DocEntry = II1.DocEntry

					WHERE Type = 1 AND U_SEI_NREC = ''Y'' 
					GROUP BY StaCode,TaxRate, II1.U_SEI_COIM,T1.DocEntry) VNR ON T0.DocEntry = VNR.DocEntry
		
		LEFT JOIN (SELECT --TOP 1 
					  CONVERT(DECIMAL(18,0),SUM(T1.TaxSumSys)) AS Total
					, TaxRate								   AS Tasa
					, II.U_SEI_COIM							   AS Codigo
					, T1.DocEntry
					FROM '+@L4Table+N' T1 INNER JOIN OSTA II ON T1.StaCode = II.Code
					WHERE Type <> 1 AND U_SEI_NREC = ''Y'' 
					GROUP BY StaCode,TaxRate, II.U_SEI_COIM,T1.DocEntry) ONR ON T0.DocEntry = ONR.DocEntry

		LEFT JOIN (SELECT * FROM OI WHERE RowNumber = 1) VO1 ON	T0.DocEntry = VO1.DocEntry
		LEFT JOIN (SELECT * FROM OI WHERE RowNumber = 2) VO2 ON	T0.DocEntry = VO2.DocEntry
		LEFT JOIN (SELECT * FROM OI WHERE RowNumber = 3) VO3 ON	T0.DocEntry = VO3.DocEntry
		LEFT JOIN (SELECT * FROM OI WHERE RowNumber = 4) VO4 ON	T0.DocEntry = VO4.DocEntry
		LEFT JOIN (SELECT * FROM OI WHERE RowNumber = 5) VO5 ON	T0.DocEntry = VO4.DocEntry
		
    WHERE	CONVERT(VARCHAR(7), T0.DocDate, 120) =  REPLACE(''' + @Fecha + N''', ''FY'', '''')  
		    AND '+@condition+'
            AND FolioNum IS NOT NULL 
		    AND FolioNum <> 0'
	
	IF @HTable IS NULL OR @HTable = ''
		BEGIN
			SET @sqlCommand = N''
		END

	RETURN @sqlCommand
END



