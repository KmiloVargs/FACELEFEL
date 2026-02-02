CREATE FUNCTION SEI_GETDOCOTHERTAX
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5);
	xSqlCommand NVARCHAR(5000);
BEGIN
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	
	xSqlCommand =
	'SELECT 
	  "StaCode"
	, CASE WHEN '||:xObjType||'  in (''13'')
		   AND '||:xIndicator||' in (''33'')
		THEN ROUND(SUM("TaxSum"), 0) 
		ELSE TO_DECIMAL(SUM("TaxSum"),16,2)
		END 		AS TotalIVA
	, TO_DECIMAL("TaxRate",16,2) AS ValorIVA
	, "U_SEI_COIM" 	AS CodImpuestoAdicional
	FROM '||xHTable||' T0 LEFT JOIN [@SEI_CIMA] on "StaCode" = "Code"
	WHERE "DocEntry" = '||:xDocEntry||'
	AND "StaCode" = ''IVA''
	GROUP BY "StaCode", "TaxRate", "U_SEI_COIM"
	ORDER BY "StaCode" DESC';
	
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END
