SELECT * FROM SEI_GETDOCTAXIVA('13','7','33')
SET SCHEMA PRUEBAS_AGF
CREATE FUNCTION SEI_GETDOCTAXIVA 
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xLTable NVARCHAR(5);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '4');

	xSqlCommand :=
	'SELECT 
	  "StaCode"
	, CASE	WHEN '||:xObjType||'  in (''13'')
		AND '||:xIndicator||' in (''33'')
		THEN ROUND(SUM("TaxSumSys"), 0) 
			WHEN '||:xIndicator||' in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  
		THEN ''''
		ELSE TO_DECIMAL(SUM("TaxSumSys"),16,2)
		END		AS TotalIVA
	, TO_DECIMAL("TaxRate",16,2) AS ValorIVA
	, ''''
	FROM '||xLTable||' T0
	WHERE "DocEntry" = '||:xDocEntry||'
	AND "StaCode" != ''IVA''  
	GROUP BY "StaCode", "TaxRate"
	ORDER BY "StaCode" DESC';
	
	
	IF xLTable IS NULL OR xLTable = ''
	   THEN xSqlCommand := '';
	END IF;

	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END
