USE [fin_card]
GO

/****** Object:  UserDefinedFunction [dbo].[fnTvfTransacoesCategorizadas]    Script Date: 20/10/2025 00:42:47 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE FUNCTION [dbo].[fnTvfTransacoesCategorizadas] (	
	@Data_Inicial DATETIME,
	@Data_Final DATETIME 
) 
RETURNS TABLE
AS 
RETURN (
	SELECT 
		A.Id_Transacao AS ID, 
		A.Numero_Cartao AS NumCartao, 
		A.Valor_Transacao AS Valor, 
		A.Data_Transacao AS Data,  
		A.Descricao AS 'Desc', 
		CASE A.Status_Transacao 
			WHEN 0 THEN 
				'Aprovada' 
			WHEN 1 THEN 
				'Pendente'  
			WHEN 2 THEN 
				'Cancelada' 
		END AS Status,
		dbo.fnRetornaCategoria(A.Valor_Transacao) AS Categoria	 
	FROM tb_card_transacoes A
	WHERE
		A.Data_Transacao BETWEEN @Data_Inicial AND @Data_Final
)
GO


