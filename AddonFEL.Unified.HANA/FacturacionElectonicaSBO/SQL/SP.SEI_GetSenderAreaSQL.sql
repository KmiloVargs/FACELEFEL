-- =============================================
-- Description:	<Get the Sender Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetSenderArea] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN
	
	Declare @Table nvarchar(5),@sqlCommand nvarchar(MAX)
	
	SET @Table = dbo.SEI_GetHeaderTable(@ObjType)
	
	SET @sqlCommand =
			N'SELECT 
			/*00*/  REPLACE(TaxIdNum, ''.'', '''')		
									AS RUTEmisor
			/*01*/,	CompnyName		AS RazonSocialEmisor
			/*02*/, REPLACE(REPLACE(OADM.U_SEI_GREM, CHAR(13), ''''), CHAR(10), '''')	AS GiroEmisor 
			/*03*/, Phone1				AS Telefono
			/*04*/, ISNULL(E_mail,'''') AS CorreoEmisor
			/*05*/, REPLACE(ISNULL(U_SEI_ACTEO,''''),'' '','''') AS ACTEO 
			/*06*/, ''''			AS CodigoEmisorTrasladoE
			/*07*/, ''''			AS FolioAutorizacion
			/*08*/, ''''			AS FechaAutorizacion
			/*09*/, Street			AS DireccionOrigen
			/*10*/, County			AS ComunaOrigen
			/*11*/, City			AS CiudadOrigen
			/*12*/, ISNULL(OADM.U_SEI_NSUC,'''')  AS NombreSucursal
			/*13*/, ISNULL(OADM.U_SEI_CSUC,'''')  AS CodigoSucursal
			/*14*/, ISNULL(OADM.U_SEI_CISUC,'''') AS CodigoAdicionalSucursal
			/*15*/, SlpName			AS CodigoVendedor
			/*16*/, ''''			AS IdentificadorAdicional
			/*17*/, ''''			AS RUTMandante
			  FROM OADM, ADM1, 
			  '+@Table+ N' T0 LEFT JOIN OSLP ON T0.SlpCode = OSLP.SlpCode
			  WHERE DocEntry = '+@DocEntry
	  	
	IF @Table IS NULL OR @Table = ''
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END