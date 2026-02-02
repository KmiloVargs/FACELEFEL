-- =============================================
-- Description:	<Get the General Info of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetDocGeneralInfo] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN

	Declare @Table nvarchar(5),
			@sqlCommand nvarchar(MAX)
				
	SET @Table = dbo.SEI_GetHeaderTable(@ObjType)
	
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	SET @sqlCommand =
	N'SELECT 
	/*00*/	 ISNULL(U_SEI_FEBOSID, '''')
	/*01*/	, CardCode
	/*02*/	, GroupNum
	/*03*/	, PayToCode
	/*04*/	, ShiptoCode
	/*05*/	, CAST(ROUND(ISNULL(DiscPrcnt,0),2) AS decimal(16,9)) AS PorcentajeDescuento
	/*06*/	, CASE '+@ObjType+N' WHEN 67 
				THEN T0.U_SEI_IND 
				ELSE Indicator 
			 END	AS Indicador
	/*07*/  , DocSubType
		FROM '+@Table+ N' T0
		WHERE DocEntry = '+@DocEntry
			
	IF @Table IS NULL OR @Table = ''
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END