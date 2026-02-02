-- =============================================
-- Description:	<Get the Tax IVA Information of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetDocTaxIVA] 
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
			@sqlCommand nvarchar(MAX)

	
	SET @Table = dbo.SEI_GetLineTable(@ObjType,'4')

	SET @sqlCommand =
	N'SELECT 
	/*00*/  StaCode
	/*01*/,  CASE	WHEN '+@ObjType+ N'  in (''13'')
					 AND '+@Indicator+N' in (''33'')
						THEN ROUND(SUM(TaxSum), 0) 
					
					WHEN '+@Indicator+N' in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  
						THEN ''''
					ELSE CONVERT(Decimal(16,2),SUM(TaxSum))
					END AS TotalIVA
	/*02*/, CONVERT(Decimal(16,2),TaxRate) AS ValorIVA
	/*03*/, ''''
	FROM '+@Table+ N' T0
	WHERE DocEntry = '+@DocEntry+N'
			AND StaCode != ''IVA''  
	GROUP BY StaCode, TaxRate
	ORDER BY StaCode DESC'
	
	
	IF @Table IS NULL OR @Table = ''
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END
