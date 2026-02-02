-- =============================================
-- Description:	<Get the General Info of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETDOCGENERALINFO(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicador NVARCHAR(5)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT

AS
	xHTable NVARCHAR(10);
	xSqlCommand NVARCHAR(5000);
BEGIN
	
	--xTable := 
	Select xHTable INTO xHTable From SEI_GETHEADERTABLE(:xObjType) LIMIT 1;
	--xTable := PRUEBAS_AGF.SEI_GetHeaderTable(:xObjType);
	
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
	IFNULL("U_SEI_FEBOSID", '''') AS "FEBOS_ID",
	"CardCode"		AS CardCode,
	"GroupNum"		AS GroupNum, 
	"PayToCode"		AS PayToCode,
	"ShipToCode"	AS ShipToCode,
	TO_DECIMAL(ROUND(IFNULL("DiscPrcnt",0), 2), 16, 9) AS DiscPrcnt,
	CASE WHEN 67 = '|| :xObjType ||'
		THEN T0."U_SEI_IND"
		ELSE "Indicator"  
	END				AS Indicador,
	"DocSubType",
	IFNULL("BPLId", 0) AS "BPLId"
	FROM '|| xHTable ||' T0
	WHERE "DocEntry" =' || :xDocEntry;
	
		
	IF xHTable IS NULL OR xHTable = ''
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;

RETURN SELECT xSqlCommand as xSqlCommand From dummy;
		
END