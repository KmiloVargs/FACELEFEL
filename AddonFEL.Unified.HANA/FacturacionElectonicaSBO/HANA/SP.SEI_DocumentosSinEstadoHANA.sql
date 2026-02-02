CREATE FUNCTION SEI_DOCUMENTOSSINESTADO()
 RETURNS TABLE ("DocEntry" INT, "DocNum" INT, "Tabla" VARCHAR(10), "CreateDate" TIMESTAMP, "U_SEI_FEBOSID" NVARCHAR(50),"FolioNum" INT) LANGUAGE SQLSCRIPT 
 AS
 
 /*Se especifica la cantidad de tiempo en dias con la cual se buscaran los documentos.*/
 dias int = -7;
 
 BEGIN
     RETURN    
     SELECT "DocEntry","DocNum", 'OINV' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" FROM OINV WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > ADD_DAYS(CURRENT_DATE , dias))
     UNION ALL 
     SELECT "DocEntry","DocNum", 'ODLN',"CreateDate","U_SEI_FEBOSID","FolioNum" FROM ODLN WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > ADD_DAYS(CURRENT_DATE , dias))
     UNION ALL 
     SELECT "DocEntry","DocNum", 'OWTR',"CreateDate","U_SEI_FEBOSID","FolioNum" FROM OWTR WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > ADD_DAYS(CURRENT_DATE , dias))
     UNION ALL 
     SELECT "DocEntry","DocNum", 'ORIN',"CreateDate","U_SEI_FEBOSID","FolioNum" FROM ORIN WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > ADD_DAYS(CURRENT_DATE , dias))
	  UNION ALL 
     SELECT "DocEntry","DocNum", 'ODPI',"CreateDate","U_SEI_FEBOSID","FolioNum" FROM ODPI WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > ADD_DAYS(CURRENT_DATE , dias));
 END;