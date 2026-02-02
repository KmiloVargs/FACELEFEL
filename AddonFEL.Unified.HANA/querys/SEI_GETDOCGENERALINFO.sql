CREATE FUNCTION SEI_GETDOCGENERALINFO(
	xObjType NVARCHAR,
	xDocEntry NVARCHAR,
	xIndicador NVARCHAR
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT

AS
	xHTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;
	--xHTable := SEI_GETHEADERTABLE(:xObjType);
	
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
	IFNULL(''U_SEI_FEBOSID'', '''') AS "FEBOS_ID",
	"CardCode" AS CardCode,
	"GroupNum" AS GroupNum, 
	"PayToCode" AS PayToCode,
	"ShipToCode" AS ShipToCode,
	"DiscPrcnt" AS DiscPrcnt,
	CASE WHEN 1250000001 = '|| :xObjType ||'
	THEN 52 
	ELSE "Indicator"  
	END AS Indicador 
	FROM '|| :xHTable ||' T0
	WHERE "DocEntry" =' || :xDocEntry;
	
		
	IF :xHTable IS NULL OR :xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

RETURN SELECT xSqlCommand as xSqlCommand From dummy;
		
END

