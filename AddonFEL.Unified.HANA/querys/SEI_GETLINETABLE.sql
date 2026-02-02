CREATE FUNCTION SEI_GETLINETABLE
(
	xObjType NVARCHAR(20),
	xLineNum NVARCHAR(5)
)
RETURNS TABLE (xLTable NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xLTable NVARCHAR(5);
BEGIN
	xLTable := '';
	
	IF		:xObjType = '13'			--Invoices: Factura, Boleta, Nota Debito
		THEN
			 xLTable := 'INV'||:xLineNum;
		
	ELSEIF  :xObjType = '14'			--Credit Note
		THEN
			 xLTable := 'RIN'||:xLineNum;
		
	ELSEIF  :xObjType = '15'			--Delivery Note
		THEN
			 xLTable := 'DLN'||:xLineNum;
		
	ELSEIF  :xObjType = '67'			--Stock Transfer
		THEN
			 xLTable := 'WTR'||:xLineNum;
		
	ELSEIF  :xObjType = '156'		--Picking List
		THEN
			 xLTable := 'PKL'||:xLineNum;
		
	ELSEIF  :xObjType = '18'		--Purchase Invoice
		THEN
			 xLTable := 'PCH'||:xLineNum;
		
	ELSEIF  :xObjType = '18'		--Purchase Invoice
		THEN
			 xLTable := 'PCH'||:xLineNum;
		
	ELSEIF  :xObjType = '19'		--Purchase Credit Note
		THEN
			 xLTable := 'RPC'||:xLineNum;
	END IF;

RETURN SELECT xLTable as xLTable From dummy;
END