CREATE FUNCTION SEI_GETHEADERTABLE
(
	xObjType NVARCHAR
)
RETURNS TABLE (xHTable NVARCHAR)
LANGUAGE SQLSCRIPT
AS

xTableName NVARCHAR(20);
xHTable NVARCHAR(20);

BEGIN

	--xHTable := 'Prueba';
	IF		:xObjType = '13'			--Invoices: Factura, Boleta, Nota Debito
		THEN
			xTableName := 'OINV';
	ELSEIF	:xObjType = '14'			--Credit Note
		THEN
			xTableName := 'ORIN';
	ELSEIF  :xObjType = '15'			--Delivery Note
		THEN
			xTableName := 'ODLN';
	ELSEIF  :xObjType = '67'			--Stock Transfer
		THEN
			xTableName := 'OWTR';
	ELSEIF  :xObjType = '156'		--Picking List
		THEN
			xTableName := 'OPKL';
	ELSEIF  :xObjType = '18'			--Purchase Invoice, Debit Note
		THEN
			xTableName := 'OPCH';
	ELSEIF  :xObjType = '19'			--Purchase Credit Note
		THEN
			xTableName := 'ORPC';
	END IF;
	
RETURN SELECT xTableName as xHTable From dummy;

END
