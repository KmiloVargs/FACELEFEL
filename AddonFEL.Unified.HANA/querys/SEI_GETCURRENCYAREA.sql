CREATE FUNCTION SEI_GETCURRENCYAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	

	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;

	xSqlCommand :=
	'SELECT 
	  ''''			AS TipoMoneda
	, ''''			AS TipoCambio
	, ''''			AS MontoNetoOtraMoneda
	, ''''			AS MontoExentoOtraMoneda
	, ''''			AS MontoBaseFaenamientoCarneOtraMoneda
	, ''''			AS MontoMargenCOtraMoneda
	, ''''			AS IVAOtraMoneda
	, ''''			AS TipoImpOtraMoneda
	, ''''			AS TasaImpOtraMoneda
	, ''''			AS ValorImpOtraMoneda
	, ''''			AS IVANoRetenidoOtraMoneda
	, ''''			AS MontoTotalOtraMoneda
		FROM '|| xHTable ||' T0
		WHERE "DocEntry" = '||:xDocEntry;
	
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END
