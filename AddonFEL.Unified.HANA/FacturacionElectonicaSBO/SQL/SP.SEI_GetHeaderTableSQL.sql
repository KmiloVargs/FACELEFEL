-- =============================================
-- Description:	<Get the Header Table of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetHeaderTable] 
(
	@ObjType nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @HTable nvarchar(5)

	SET @HTable = ''
	
	IF		@ObjType = '13'			--Invoices: Factura, Boleta, Nota Debito
		BEGIN
			SET @HTable= 'OINV'
		END
	ELSE IF @ObjType = '14'			--Credit Note
		BEGIN
			SET @HTable= 'ORIN'
		END
	ELSE IF @ObjType = '15'			--Delivery Note
		BEGIN
			SET @HTable= 'ODLN'
		END
	ELSE IF @ObjType = '21'			--Purchase Returns
		BEGIN
			SET @HTable= 'ORPD'
		END
	ELSE IF @ObjType = '67'			--Stock Transfer
		BEGIN
			SET @HTable= 'OWTR'
		END
	ELSE IF @ObjType = '156'		--Picking List
		BEGIN
			SET @HTable= 'OPKL'
		END
	ELSE IF @ObjType = '18'		--Purchase Invoice, Debit Note
		BEGIN
			SET @HTable= 'OPCH'
		END
	ELSE IF @ObjType = '60'		--Purchase Invoice, Debit Note
		BEGIN
			SET @HTable= 'OIGE'
		END
	ELSE IF @ObjType = '19'		--Purchase Credit Note
		BEGIN
			SET @HTable= 'ORPC'
		END
		
RETURN @HTable
END