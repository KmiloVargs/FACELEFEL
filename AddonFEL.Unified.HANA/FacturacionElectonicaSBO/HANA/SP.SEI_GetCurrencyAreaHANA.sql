-- =============================================
-- Description:	<Get the Currency Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETCURRENCYAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicator NVARCHAR(5)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	

	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;

	xSqlCommand :=
	'SELECT 
	  CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN ''PESO CL''
			ELSE ''''
		END			AS TipoMoneda
	, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN CAST(TO_DECIMAL("DocTotal"/"DocTotalFC", 10, 2) AS NVARCHAR)
			ELSE ''''
		END			AS TipoCambio
	, ''''			AS MontoNetoOtraMoneda
	, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  	
			THEN CAST(TO_DECIMAL("DocTotal", 16, 0) AS NVARCHAR)
			ELSE ''''
		END				AS MontoExentoOtraMoneda
	, ''''			AS MontoBaseFaenamientoCarneOtraMoneda
	, ''''			AS MontoMargenCOtraMoneda
	, ''''			AS IVAOtraMoneda
	, ''''			AS TipoImpOtraMoneda
	, ''''			AS TasaImpOtraMoneda
	, ''''			AS ValorImpOtraMoneda
	, ''''			AS IVANoRetenidoOtraMoneda
	, CASE WHEN T0."Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  	
			THEN CAST(TO_DECIMAL("DocTotal", 16, 0) AS NVARCHAR)
			ELSE ''''
		END			AS MontoTotalOtraMoneda
		FROM '|| xHTable ||' T0
		WHERE "DocEntry" = '||:xDocEntry;
	
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END