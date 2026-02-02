-- =============================================
-- Description:	<Get the Tax IVA Information of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETDOCTAXIVA 
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicator NVARCHAR(10)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xLTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '4');

	xSqlCommand :=
	'SELECT 
	  "StaCode"
	, CASE	WHEN '||:xObjType||'  in (''13'')
		AND '||:xIndicator||' in (''33'')
		THEN ROUND(SUM("TaxSum"), 0) 
			WHEN '||:xIndicator||' in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'')  
		THEN ''''
		ELSE TO_DECIMAL(SUM("TaxSum"),16,2)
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