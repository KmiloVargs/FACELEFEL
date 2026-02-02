-- =============================================
-- Description:	<Get the Total Amounts Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL SERVER--
CREATE FUNCTION [dbo].[SEI_GetTotalsArea] 
(
	@ObjType nvarchar(20),
	@DocEntry nvarchar(50),
	@Indicator nvarchar(20)
)
RETURNS NVARCHAR(MAX)
WITH EXECUTE AS CALLER
AS
BEGIN


	Declare @HTable nvarchar(5), @L1Table nvarchar(5),@LTable nvarchar(5), @L5Table nvarchar(5),
			@sqlCommand nvarchar(MAX)

	SET @HTable = dbo.SEI_GetHeaderTable(@ObjType)
	SET @L1Table = dbo.SEI_GetLineTable(@ObjType,'1')
	SET @LTable = dbo.SEI_GetLineTable(@ObjType,'4')
	SET @L5Table = dbo.SEI_GetLineTable(@ObjType,'5')

	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	SET @sqlCommand =
	N'SELECT	
	/*00*/    CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN 
							CASE T0."DocCur" 
								WHEN ''EUR'' THEN ''EURO''
								WHEN ''USD'' THEN ''DOLAR USA''
								WHEN ''US$'' THEN ''DOLAR USA''
								ELSE ''''
							END
						ELSE 
							''''
			  END					AS TipoMoneda
	/*01*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
				THEN	"DocTotalFC"
				ELSE
					CASE Indicator WHEN ''34''
							THEN ''0''
							ELSE
								CASE WHEN	ROUND(VatSum, 0) > 0
									THEN 
										CAST(CONVERT(DECIMAL(18,0),ROUND("DocTotal", 0) - ROUND("VatSum", 0) - ROUND(ISNULL((SELECT SUM("LineTotal")
										From '+@L1Table+ N' 
										Where "DocEntry" = '+@DocEntry+N' and "VatPrcnt"=0), 0), 0)) AS NVARCHAR)
									ELSE 
										''0''
								END
					 END					
			  END		AS MontoNeto

	/*02*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
				THEN 
					REPLACE(CAST(CONVERT(DECIMAL(16,4),"DocTotalFC")AS NVARCHAR), '','', ''.'')		
				ELSE 	
					CAST(CONVERT(DECIMAL(16,0), ROUND(ISNULL((SELECT SUM("LineTotal") 
					FROM '+@L1Table+ N' 
					WHERE "DocEntry" = '+@DocEntry+N' AND "VatPrcnt"=0),0),0)) AS NVARCHAR)		
	   END							AS MontoExento										
	/*03*/	, ''''					AS MontoBaseFaenamientoCarne
	/*04*/	, ''''					AS MontoBaseComercializacion

	/*05*/	, CASE Indicator WHEN ''34''
					THEN ''''
					ELSE  ISNULL((Select TOP 1 REPLACE(CONVERT(Decimal(16,2),TaxRate), '','', ''.'') 
						  From '+@LTable+ N' 
						  Where DocEntry = T0.DocEntry and StaCode = ''IVA''), '''')
			  END					AS TasaIVA

	/*06*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN	''0''
						ELSE 	ISNULL(CONVERT(Decimal(16,0),(Select REPLACE(ROUND(SUM(TaxSum), 0), '','', ''.'') 
								From '+@LTable+ N' 
								Where DocEntry = T0.DocEntry and StaCode = ''IVA'')), ''0'')
			  END					AS IVA

	/*07*/	, ''''					AS IVAPropio
	/*08*/	, ''''					AS IVATerceros

	/*09*/	, ISNULL((SELECT WTCode FROM '+@L5Table+ N' Where AbsEntry = T0.DocEntry),'''')
									AS CodigoImpuestoAdicional1
	/*10*/	, ISNULL((SELECT REPLACE(CONVERT(Decimal(16,2),Rate), '','', ''.'') FROM '+@L5Table+ N'  Where AbsEntry = T0.DocEntry),'''')
									AS TasaImpuesto
	/*11*/	, ISNULL((SELECT REPLACE(CONVERT(Decimal(16,0),WTAmntSC), '','', ''.'') FROM '+@L5Table+ N'  Where AbsEntry = T0.DocEntry),'''')
									AS MontoImpuesto

	/*12*/	, ''''					AS CodigoImpuestoAdicional2
	/*13*/	, ''''					AS TasaImpuesto
	/*14*/	, ''''					AS MontoImpuesto

	/*15*/	, ''''					AS CodigoImpuestoAdicional3
	/*16*/	, ''''					AS TasaImpuesto
	/*17*/	, ''''					AS MontoImpuesto

	/*18*/	, ''''					AS CodigoImpuestoAdicional4
	/*19*/	, ''''					AS TasaImpuesto
	/*20*/	, ''''					AS MontoImpuesto

	/*21*/	, ''''					AS CodigoImpuestoAdicional5
	/*22*/	, ''''					AS TasaImpuesto
	/*23*/	, ''''					AS MontoImpuesto

	/*24*/	, ''''					AS CodigoImpuestoAdicional6
	/*25*/	, ''''					AS TasaImpuesto
	/*26*/	, ''''					AS MontoImpuesto

	/*27*/	, ''''					AS IVANoRetenido
	/*28*/	, ''''					AS CreditoEspecialEmpConstructoras
	/*29*/	, ''''					AS GarantiaPorDepositoEnvases
	/*30*/	, ''''					AS ValorNetoComisiones
	/*31*/	, ''''					AS ValorExentoComisiones
	/*32*/	, ''''					AS IVAComisiones
	/*33*/	, CASE WHEN Indicator in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN REPLACE(CAST(CONVERT(DECIMAL(16,4),"DocTotalFC")AS NVARCHAR), '','', ''.'')
						ELSE CONVERT(NVARCHAR(30),CONVERT(Decimal(16,0), ROUND(DocTotal, 0)))
			  END
									AS MontoTotal
	/*34*/	, ''''					AS MontoNoFacturable
	/*35*/	, ''''					AS MontoPeriodo
	/*36*/	, ''''					AS SaldoAnterior
	/*37*/	, ''''					AS ValoraPagar

		FROM '+@HTable+ N' T0 /*LEFT JOIN '+@LTable+ N' T1 ON T0.DocEntry = T1.DocEntry*/
		WHERE DocEntry = '+@DocEntry
	
	IF (@HTable IS NULL OR @LTable = '') OR (@LTable IS NULL OR @LTable = '')
		BEGIN
			SET @sqlCommand = N''
		END
	
	RETURN @sqlCommand
END