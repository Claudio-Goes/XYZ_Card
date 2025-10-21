USE [fin_card]
GO

/****** Object:  UserDefinedFunction [dbo].[fnRetornaCategoria]    Script Date: 20/10/2025 00:22:45 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO


CREATE FUNCTION [dbo].[fnRetornaCategoria] (@VLR DECIMAL(19, 2))
RETURNS VARCHAR(10)
AS
BEGIN
	
	DECLARE 
		@CATEGORIA VARCHAR(10) = ''

		SET @CATEGORIA = CASE  
							WHEN @VLR > 2000 THEN
								'Premium'
							WHEN @VLR BETWEEN 1000 AND 2000 THEN
								'Alta'
							WHEN @VLR BETWEEN 500 AND 1000 THEN
								'Média'
							WHEN @VLR < 500 THEN
								'Baixa'
						  END
    
	RETURN @CATEGORIA

END

GO


