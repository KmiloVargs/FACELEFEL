-- =============================================
-- Description:	<Get the Header Table of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETHEADERTABLE
(
	xObjType NVARCHAR(20)
)
RETURNS TABLE (xHTable NVARCHAR(20))
LANGUAGE SQLSCRIPT
AS

xTableName NVARCHAR(10);
xHTable NVARCHAR(10);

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
	ELSEIF  :xObjType = '21'			--Purchase Returns
		THEN
			xTableName := 'ORPD';
	ELSEIF  :xObjType = '67'			--Stock Transfer
		THEN
			xTableName := 'OWTR';
	ELSEIF  :xObjType = '156'			--Picking List
		THEN
			xTableName := 'OPKL';
	ELSEIF  :xObjType = '18'			--Purchase Invoice, Debit Note
		THEN
			xTableName := 'OPCH';
	ELSEIF  :xObjType = '60'			--Purchase Invoice, Debit Note
		THEN
			xTableName := 'OIGE';
	ELSEIF  :xObjType = '19'			--Purchase Credit Note
		THEN
			xTableName := 'ORPC';
	ELSEIF  :xObjType = '203'			--Down Payments
		THEN
			xTableName := 'ODPI';
	END IF;
	
RETURN SELECT xTableName as xHTable From dummy;

END