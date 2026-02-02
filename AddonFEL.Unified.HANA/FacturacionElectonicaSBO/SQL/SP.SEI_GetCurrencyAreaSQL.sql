-- =============================================
-- Description:	<Get the Currency Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetCurrencyArea] 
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

	SET @Table = dbo.SEI_GetHeaderTable(@ObjType)

	SET @sqlCommand =
	N'SELECT 
	/*00*/	CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
				THEN ''PESO CL''
				ELSE ''''
			END				AS TipoMoneda
	/*01*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') AND DocTotalFC != 0
				THEN  CAST(CONVERT(decimal(10,2), "DocTotal"/"DocTotalFC") AS NVARCHAR) 
				ELSE ''''
			END				AS TipoCambio
	/*02*/, ''''			AS MontoNetoOtraMoneda
	/*03*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  	
				THEN  CAST(CONVERT(decimal(16,0), "DocTotal") AS NVARCHAR) 
				ELSE ''''
			END				AS MontoExentoOtraMoneda
	/*04*/, ''''			AS MontoBaseFaenamientoCarneOtraMoneda
	/*05*/, ''''			AS MontoMargenCOtraMoneda
	/*06*/, ''''			AS IVAOtraMoneda
	/*07*/, ''''			AS TipoImpOtraMoneda
	/*08*/, ''''			AS TasaImpOtraMoneda
	/*09*/, ''''			AS ValorImpOtraMoneda
	/*10*/, ''''			AS IVANoRetenidoOtraMoneda
	/*11*/, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  	
				THEN  CAST(CONVERT(decimal(16,0), "DocTotal") AS NVARCHAR) 
				ELSE ''''
			END				AS MontoTotalOtraMoneda
		FROM '+@Table+ N' T0 
		WHERE DocEntry = '+@DocEntry
	
	IF @Table IS NULL OR @Table = ''
		BEGIN
			SET @sqlCommand = N''
		END

	RETURN @sqlCommand
END

