-- =============================================
-- Description:	<Get the Receiver Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
CREATE FUNCTION [dbo].[SEI_GetReceiverArea] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN 
	Declare @HTable varchar(MAX), @LTable varchar(MAX),
			@sqlCommand varchar(MAX)		
		
	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @LTable = dbo.SEI_GetLineTable(@ObjType,'12')
	
	IF	@ObjType != '60'
		BEGIN 
			SET @sqlCommand =
			N'SELECT 
			/*00*/	ISNULL(D0.LicTradNum, T0.LicTradNum)	AS RUT
			/*01*/, T0.CardCode								AS CodigoInterno
			/*02*/, ISNULL(D0.CardName, T0.CardName)	AS RazonSocial
			/*03*/, ''''			AS IdentificadorExtranjero
			/*04*/, ''''			AS Nacionalidad
			/*05*/, ''''			AS IdentificadorAdicionalExtranjero
			/*06*/, U_SEI_GNRP		AS Giro
			/*07*/, T0.Phone1	AS Contacto
			/*08*/, REPLACE(ISNULL(T0.E_mail,''''), 0x1F, '''') AS Correo	
			/*09*/, CASE WHEN '+@ObjType+ N' = ''67''  
						THEN T0.Address
						ELSE  REPLACE(REPLACE(CAST(ISNULL(D1.StreetB,'''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(D1.StreetNoB,'''') AS NVARCHAR(100)) +'' ''+ CAST(ISNULL(D1.BuildingB,'''') AS NVARCHAR(100)), CHAR(13), ''.''), CHAR(10), ''.'')
					END						AS Direccion
			/*10*/, CASE WHEN '+@ObjType+ N' = ''67'' 
						THEN T0.County
						ELSE D1.CountyB	
					END				AS Comuna
			/*11*/, CASE WHEN '+@ObjType+ N' = ''67''  
						THEN T0.City
						ELSE D1.CityB
					END 			AS Ciudad
			/*12*/, CASE WHEN '+@ObjType+ N' = ''67'' 
						THEN T0.MailAddres
						ELSE REPLACE(REPLACE(D1.StreetS, CHAR(13), ''.''), CHAR(10), ''.'')	
					END		AS DireccionPostal	
			/*13*/, CASE WHEN '+@ObjType+ N' = ''67'' 
						THEN T0.MailCounty
						ELSE D1.CountyS	
					END				AS ComunaPostal
			/*14*/, CASE WHEN '+@ObjType+ N' = ''67'' 
						THEN T0.MailCity
						ELSE D1.CityS	
					END				AS CiudadPostal
			/*15*/, ''''			AS RUTSolicitanteFactura
			FROM '+@HTable+ N' D0 LEFT JOIN '+@LTable+ N' D1 ON D0.DocEntry = D1.DocEntry
								  INNER JOIN OCRD T0 ON D0.CardCode = T0.CardCode
								  INNER JOIN OCRG T3 ON T3.GroupCode = T0.GroupCode
			WHERE D0.DocEntry = '+@DocEntry;
		END
		ELSE 
			BEGIN
			SET @sqlCommand =
			N'SELECT 
			/*00*/	ISNULL(T0.LicTradNum,'''')				AS RUT
			/*01*/, T0.CardCode								AS CodigoInterno
			/*02*/, T0.CardName 	AS RazonSocial
			/*03*/, ''''			AS IdentificadorExtranjero
			/*04*/, ''''			AS Nacionalidad
			/*05*/, ''''			AS IdentificadorAdicionalExtranjero
			/*06*/, U_SEI_GNRP		AS Giro
			/*07*/, T4."Name" 		AS Contacto
			/*08*/, REPLACE(ISNULL(T0.E_mail,''''), 0x1F, '''') AS Correo	
			/*09*/, T0.Address AS Direccion
			/*10*/, T0.County AS Comuna
			/*11*/, T0.City  AS Ciudad
			/*12*/, T0.MailAddres AS DireccionPostal	
			/*13*/, T0.MailCounty AS ComunaPostal
			/*14*/, T0.MailCity  AS CiudadPostal
			/*15*/, ''''			AS RUTSolicitanteFactura
			FROM OIGE D0 INNER JOIN OCRD T0 ON D0."U_SEI_SOCIONEGOCIO" = T0."CardCode"
						 LEFT JOIN OCPR T4 ON D0."CntctCode" = T4."CntctCode"
			WHERE D0."DocEntry" =  '+@DocEntry;
		END
			
	RETURN @sqlCommand
END
