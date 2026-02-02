-- =============================================
-- Description:	<Get the Respective Line Table of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetLineTable] 
(
	@ObjType nvarchar(20),
	@LineNum nvarchar(5)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @LTable nvarchar(5)

	SET @LTable = ''
	
	IF		@ObjType = '13'			--Invoices: Factura, Boleta, Nota Debito
		BEGIN
			SET @LTable= 'INV'+@LineNum
		END
	ELSE IF @ObjType = '14'			--Credit Note
		BEGIN
			SET @LTable= 'RIN'+@LineNum
		END
	ELSE IF @ObjType = '15'			--Delivery Note
		BEGIN
			SET @LTable= 'DLN'+@LineNum
		END
	ELSE IF @ObjType = '21'			--Purchase Returns
		BEGIN
			SET @LTable= 'RPD'+@LineNum
		END
	ELSE IF @ObjType = '67'			--Stock Transfer
		BEGIN
			SET @LTable= 'WTR'+@LineNum
		END
	ELSE IF @ObjType = '156'		--Picking List
		BEGIN
			SET @LTable= 'PKL'+@LineNum
		END
	ELSE IF @ObjType = '18'		--Purchase Invoice
		BEGIN
			SET @LTable= 'PCH'+@LineNum
		END
	ELSE IF @ObjType = '18'		--Purchase Invoice
		BEGIN
			SET @LTable= 'PCH'+@LineNum
		END
	ELSE IF @ObjType = '60'		--Purchase Invoice
		BEGIN
			SET @LTable= 'IGE'+@LineNum
		END
	ELSE IF @ObjType = '19'		--Purchase Credit Note
		BEGIN
			SET @LTable= 'RPC'+@LineNum
		END

RETURN @LTable
END