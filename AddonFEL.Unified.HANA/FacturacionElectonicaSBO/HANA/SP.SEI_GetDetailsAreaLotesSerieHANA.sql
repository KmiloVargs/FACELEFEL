-- =============================================
-- Description:	<Get the Details Amounts Area of any Marketing Document For Electronic Invoicing. This info will be required to build the XML that will be send to FEBOS>
-- =============================================
--SQL HANA--
CREATE FUNCTION SEI_GETDETAILSAREA 
(
	xObjType NVARCHAR(20),
	xDocEntry NVARCHAR(11),
	xIndicator NVARCHAR(5)
)
RETURNS TABLE (xSqlCommand NVARCHAR(5000))
LANGUAGE SQLSCRIPT
AS
	xHTable NVARCHAR(10);
	xLTable NVARCHAR(10);
	xL5Table NVARCHAR(10);
	xL10Table NVARCHAR(10);
	xsqlCommand NVARCHAR(5000);
	xTDetail NVARCHAR(2);
BEGIN
		
	SELECT xHTable INTO xHTable FROM SEI_GETHEADERTABLE(:xObjType);
	SELECT xLTable INTO xLTable FROM SEI_GETLINETABLE(:xObjType, '1');
	SELECT xLTable INTO xL5Table FROM SEI_GETLINETABLE(:xObjType, '5');
	SELECT xLTable INTO xL10Table FROM SEI_GETLINETABLE(:xObjType, '10');
	SELECT CASE IFNULL("U_SEI_TIDETA",'') WHEN '' THEN '1' ELSE "U_SEI_TIDETA" END INTO xTDetail FROM OADM ;	
			
	/*QUERY FOR ELECTRONIC DOCUMENTS*/
	xSqlCommand :=
	'SELECT 
		 T0."DocNum"
	 	,IFNULL("U_SEI_IDEX",'''') AS IndExe
		, ''''					AS TipDocLiq
		, IFNULL("U_SEI_CODMIN",'''')	AS TiCodMin						
		, IFNULL("U_SEI_ITEMIN",'''')	AS CoIteMin
		, ''INT''				AS TipCod
		, CASE T0."DocType" WHEN ''S'' 
			THEN ''SERV''
			ELSE T1."ItemCode"
		  END					AS CIte
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''				
		, ''''					
		, ''''				
		, ''''					
		, ''''					
		, SUBSTRING("Dscription",0,80)	AS NOMITEM
		, "Dscription"			AS DESCITEM
		, ''''					AS CantRefer
		, ''''					AS UniRefe
		, ''''					AS PreciRefe
		, CASE T0."DocType" WHEN ''S'' 
			THEN ''1''
			ELSE 
				CASE WHEN  T4."AbsEntry" IS NULL 
							THEN  REPLACE(TO_DECIMAL(IFNULL(L0."Quantity",T1."Quantity"),18,2), '','', ''.'') 
							ELSE ''1''
			   END 
			END					AS CANTIDA
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, ''''					
		, CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN	 
				CASE "DocType" WHEN ''S''
					THEN 
						CAST(TO_INTEGER(ROUND("TotalSumSy", 0)) AS NVARCHAR)
					ELSE 
						(CASE "Price" WHEN  0
							THEN ''''
							ELSE REPLACE(TO_DECIMAL(ROUND("Price", 2),16,2), '','', ''.'')
						END)
				END	
		  ELSE
			CASE "DocType" WHEN ''S''
				THEN 
					(CASE "LineTotal" WHEN  0
						THEN ''''
						ELSE CAST(TO_INTEGER(ROUND("LineTotal", 0)) AS NVARCHAR)
						END)
				ELSE 
					(CASE "Price" WHEN  0
						THEN ''''
						ELSE CAST(REPLACE(TO_DECIMAL(ROUND("Price", 2),16,0), '','', ''.'')AS NVARCHAR)
						END)
			END					
		 END 					AS PRECIO
		, ''''					AS FechElabo
		, ''''					AS FechVen
	  	, SUBSTRING(I0."InvntryUom",1,4) AS UniMedida
		, ''''					AS PrOtMon1
		, ''''					AS Moned						
		, ''''					AS FacConv
		, ''''					AS DesOtrMon
		, ''''					AS RecOtrMon
		, ''''					AS ValItetrMon
		, ''''					AS PreOtMon2
		, ''''					AS Moned			
		, ''''					AS FacConv
		, ''''					AS DeOtMon
		, ''''					AS ReOtMon
		, ''''					AS VaOtMon
		, CASE WHEN T1."DiscPrcnt" < 0.01
			THEN ''''
			ELSE SUBSTRING(REPLACE(TO_DECIMAL(ROUND(T1."DiscPrcnt", 2),5,2),'','',''.''),1,5)
			END		AS PorcDesc
		, ''''					AS MontDes
		, ''''					AS TiDes1
		, ''''					AS VaDesc
		, ''''					AS TiDes2
		, ''''					AS VaDesc
		, ''''					AS TiDes3
		, ''''					AS VaDesc
		, ''''					AS TiDes4
		, ''''					AS VaDesc
		, ''''					AS TiDes5
		, ''''					AS VaDesc
		, ''''					AS PorRec
		, ''''					AS MonRec
		, ''''					AS TRec1
		, ''''					AS VRec
		, ''''					AS TRec2
		, ''''					AS VRec
		, ''''					AS TRec3
		, ''''					AS VRec
		, ''''					AS TRec4
		, ''''					AS VRec
		, ''''					AS TRec5
		, ''''					AS VRec
		, IFNULL(T5."WTCode", '''')	AS CodImpAd
		, ''''						AS CodImpAd
		, CASE WHEN "Indicator" in (''10'', ''11'', ''12'', ''13'', ''14'', ''16'') 
			THEN 
				REPLACE(TO_DECIMAL(ROUND("TotalFrgn", 2),18,4),'','',''.'') 	 	
			ELSE 
				REPLACE(TO_DECIMAL(ROUND("LineTotal", 2),18,0),'','',''.'')										
		  END 					AS MONTO
		, IFNULL(L0."BatchNum",''-'')	AS LOTE
		, IFNULL(T4."DistNumber",''-'')	AS SERIE
		, ''''					AS CP3
		, ''''					AS CP4
		, ''''					AS CP5
		, ''''					AS CP6
		, CASE '||xTDetail||'
			WHEN 2
				THEN 
					CASE T1."LineNum" WHEN(SELECT MAX("LineNum")
										FROM '||xLTable||' 
										WHERE "DocEntry" = '||:xDocEntry||')	
						THEN  	
					 		IFNULL("Dscription" || ''****'' || REPLACE ((SELECT TOP 1 "LineText" FROM '||xL10Table||' WHERE "DocEntry" = '||:xDocEntry||' AND "LineType"=''T'' ORDER BY "LineSeq" DESC),CHAR(13),''**''),"Dscription")
						ELSE
							"Dscription"
					END
			WHEN 3
				THEN
					IFNULL("Dscription" || ''**'' || REPLACE ((SELECT "LineText" FROM '||xL10Table||' WHERE "DocEntry" = '||:xDocEntry||' AND "LineType"=''T'' AND "AftLineNum" = T1."VisOrder" AND "LineSeq" = (SELECT MAX("LineSeq") FROM '||xL10Table||' WHERE "DocEntry" = '||:xDocEntry||' AND "LineType"=''T'' AND "AftLineNum" = T1."VisOrder")),CHAR(13),''**''),"Dscription")
			ELSE
				"Dscription"				
		  END						AS DescExte
	FROM '||xHTable||'  T0 INNER JOIN '||xLTable||' T1 ON T0."DocEntry"=T1."DocEntry"
				LEFT JOIN '||xL5Table||'  T5 ON T1."LineNum"=T5."LineNum" AND T0."DocEntry" = T5."AbsEntry"
				LEFT JOIN OITM I0 ON T1."ItemCode"=I0."ItemCode"
				LEFT JOIN ORTT T2 ON T2."RateDate" = T0."TaxDate" and T2."Currency"=''CLP''
				LEFT JOIN IBT1 L0 ON T1."DocEntry" = L0."BaseEntry" AND T1."LineNum" = L0."BaseLinNum" AND T1."ObjType" = L0."BaseType" AND L0."Direction"=1
				LEFT JOIN OBTN L1 ON L0."ItemCode" = L1."ItemCode" AND L0."BatchNum" = L1."DistNumber"
				LEFT JOIN SRI1 T3 ON T3."BaseEntry" = T0."DocEntry" AND T3."BaseType" = T1."ObjType"  AND T3."BaseLinNum" = T1."LineNum" 
				LEFT JOIN OSRN AS T4 ON T3."ItemCode" = T4."ItemCode" AND T3."SysSerial" = T4."SysNumber" 
	WHERE T1."DocEntry" = '||:xDocEntry||'
	ORDER BY T0."DocNum"';
	
	IF (xHTable IS NULL OR xHTable = '') OR (xLTable IS NULL OR xLTable = '')
	   THEN xSqlCommand := 'Tipo de objeto invalido';
	END IF;
	
	RETURN SELECT xSqlCommand as xSqlCommand From dummy;
END