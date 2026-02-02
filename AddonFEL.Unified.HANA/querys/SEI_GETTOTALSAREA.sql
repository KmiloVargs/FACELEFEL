CREATE FUNCTION SEI_GETTOTALSAREA
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(50),
	xIndicator NVARCHAR(20)
)
RETURNS TABLE (xSqlCommand NVARCHAR)
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(5);
	xLTable NVARCHAR(5);
	xL5Table NVARCHAR(5);
	xSqlCommand NVARCHAR(5000);
BEGIN

	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '4');
	SELECT xLTable INTO xL5Table FROM SEI_GETLINETABLE(:xObjType, '5');

	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT	
	      CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
						THEN ''DOLAR USA''
						ELSE ''''
			  END				AS TipoMoneda
		, CAST(TO_DECIMAL(ROUND("DocTotal", 2) - ROUND("VatSum", 2),18,2) AS NVARCHAR(30))
								AS MontoNeto
		, CASE WHEN	ROUND("VatSum", 0) = 0
			THEN CAST(TO_DECIMAL(ROUND("DocTotal", 2),18,2) AS NVARCHAR(30))
			ELSE ''0.0''
			END					AS MontoExento										
		, ''''					AS MontoBaseFaenamientoCarne
		, ''''					AS MontoBaseComercializacion

		, IFNULL((Select REPLACE(TO_DECIMAL("TaxRate",16,2), '','', ''.'') 
				From '||xLTable||' 
				Where "DocEntry" = T0."DocEntry" and "StaCode" = ''IVA''), '''')
								AS TasaIVA

		, CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN	''0''
			ELSE 	IFNULL(TO_DECIMAL((Select REPLACE(ROUND(SUM("TaxSum"), 0), '','', ''.'') 
								From '||xLTable|| ' 
								Where "DocEntry" = T0."DocEntry" and "StaCode" = ''IVA''),16,0), ''0'')
			END					AS IVA

		, ''''					AS IVAPropio
		, ''''					AS IVATerceros

		, IFNULL((SELECT "WTCode" FROM '||xL5Table||' Where "AbsEntry" = T0."DocEntry"),'''')
								AS CodigoImpuestoAdicional1
		, IFNULL((SELECT REPLACE(TO_DECIMAL("Rate",16,2), '','', ''.'') FROM '||xL5Table|| '  Where "AbsEntry" = T0."DocEntry"),'''')
								AS TasaImpuesto
		, IFNULL((SELECT REPLACE(TO_DECIMAL("WTAmntSC",16,2), '','', ''.'') FROM '||xL5Table|| '  Where "AbsEntry" = T0."DocEntry"),'''')
								AS MontoImpuesto

		, ''''					AS CodigoImpuestoAdicional2
		, ''''					AS TasaImpuesto
		, ''''					AS MontoImpuesto

		, ''''					AS CodigoImpuestoAdicional3
		, ''''					AS TasaImpuesto
		, ''''					AS MontoImpuesto

		, ''''					AS CodigoImpuestoAdicional4
		, ''''					AS TasaImpuesto
		, ''''					AS MontoImpuesto

		, ''''					AS CodigoImpuestoAdicional5
		, ''''					AS TasaImpuesto
		, ''''					AS MontoImpuesto

		, ''''					AS CodigoImpuestoAdicional6
		, ''''					AS TasaImpuesto
		, ''''					AS MontoImpuesto

		, ''''					AS IVANoRetenido
		, ''''					AS CreditoEspecialEmpConstructoras
		, ''''					AS GarantiaPorDepositoEnvases
		, ''''					AS ValorNetoComisiones
		, ''''					AS ValorExentoComisiones
		, ''''					AS IVAComisiones
		, CAST(TO_DECIMAL(ROUND("DocTotal", 2),18,2) AS NVARCHAR(30))
								AS MontoTotal
		, ''''					AS MontoNoFacturable
		, ''''					AS MontoPeriodo
		, ''''					AS SaldoAnterior
		, ''''					AS ValoraPagar

		FROM '||xHTable|| ' T0
		WHERE "DocEntry" = '||:xDocEntry;
	
	IF (xHTable IS NULL OR xHTable = '') OR (xLTable IS NULL OR xLTable = '')
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END