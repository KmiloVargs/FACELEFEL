CREATE FUNCTION [dbo].[SEI_DOCUMENTOSSINESTADO] (
)
RETURNS TABLE
AS

RETURN
(
	 SELECT "DocEntry","DocNum", 'OINV' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" 
	 FROM OINV WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > dateadd(day,-7,getdate()))
	 UNION ALL
	 SELECT "DocEntry","DocNum", 'ODLN' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" 
	 FROM ORIN WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > dateadd(day,-7,getdate()))
	  UNION ALL
	 SELECT "DocEntry","DocNum", 'OWTR' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" 
	 FROM OINV WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > dateadd(day,-7,getdate()))
	 UNION ALL
	 SELECT "DocEntry","DocNum", 'ORIN' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" 
	 FROM ORIN WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > dateadd(day,-7,getdate()))
	 UNION ALL
	 SELECT "DocEntry","DocNum", 'ODPI' AS "Tabla","CreateDate","U_SEI_FEBOSID","FolioNum" 
	 FROM ORIN WHERE ("FolioNum" IS NOT NULL AND "FolioNum" != 0) AND ("U_SEI_FEBOSID" != '') AND ("U_SEI_ESTDOC"  NOT IN (4,5,6)) AND ("CreateDate" > dateadd(day,-7,getdate()))
);