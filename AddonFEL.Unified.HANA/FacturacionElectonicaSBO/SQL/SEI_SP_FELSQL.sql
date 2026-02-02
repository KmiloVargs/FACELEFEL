CREATE PROCEDURE [dbo].[SEI_SP_FEL] @ObjType VARCHAR(20), @DocEntry VARCHAR(50), @Indicator VARCHAR(20), @NumeroQuery int
AS
DECLARE @query VARCHAR(max);  

IF	@NumeroQuery  = 1
BEGIN
     SET @query = [dbo].[SEI_GetDocGeneralInfo] (@ObjType, @DocEntry, @Indicator);
	 EXEC (@query)
END
ELSE IF @NumeroQuery  = 2
BEGIN
    SET @query = [dbo].[SEI_GetDocHeader] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 3
BEGIN
    SET @query = [dbo].[SEI_GetSenderArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 4
BEGIN
    SET @query = [dbo].[SEI_GetReceiverArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 5
BEGIN
    SET @query = [dbo].[SEI_GetTransportArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 6
BEGIN
    SET @query = [dbo].[SEI_GetTotalsArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 7
BEGIN
    SET @query = [dbo].[SEI_GetCurrencyArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 8
BEGIN
    SET @query = [dbo].[SEI_GetDetailsArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 9
BEGIN
    SET @query = [dbo].[SEI_GetReferenceArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END
ELSE IF @NumeroQuery  = 10
BEGIN
    SET @query = [dbo].[SEI_GetCustomArea] (@ObjType, @DocEntry, @Indicator);
	EXEC (@query)
END