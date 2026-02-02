CREATE PROCEDURE SEI_SP_FEL(ObjType varchar(20), DocEntry VARCHAR(50), Indicatore VARCHAR(20), NumeroQuery int)
  LANGUAGE SQLSCRIPT AS
  BEGIN
  DECLARE query varchar(5000);
  
  IF :NumeroQuery = 1
		THEN
		  	 SELECT * INTO query FROM "SEI_GETDOCGENERALINFO"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 2
		THEN	
			SELECT * INTO query FROM "SEI_GETDOCHEADER"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 3
		THEN
			 SELECT * INTO query FROM "SEI_GETSENDERAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 4
		THEN
			 SELECT * INTO query FROM "SEI_GETRECEIVERAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 5
		THEN
			 SELECT * INTO query FROM "SEI_GETTRANSPORTAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 6
		THEN
			SELECT * INTO query FROM "SEI_GETTOTALSAREA"(:ObjType,:DocEntry,:Indicatore);
 			  EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 7
		THEN
			SELECT * INTO query FROM "SEI_GETCURRENCYAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 8
		THEN
			 SELECT * INTO query FROM "SEI_GETDETAILSAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 9
		THEN
			 SELECT * INTO query FROM "SEI_GETREFERENCEAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);
		ELSEIF 	:NumeroQuery = 10
		THEN
			 SELECT * INTO query FROM "SEI_GETCUSTOMAREA"(:ObjType,:DocEntry,:Indicatore);
 			 EXECUTE IMMEDIATE (:query);											
	END IF;
  END