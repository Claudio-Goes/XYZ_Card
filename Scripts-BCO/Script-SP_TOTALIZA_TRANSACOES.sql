USE [fin_card]
GO

/****** Object:  StoredProcedure [dbo].[SP_TOTALIZA_TRANSACOES]    Script Date: 20/10/2025 00:01:27 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE PROCEDURE [dbo].[SP_TOTALIZA_TRANSACOES] 
	@Data_Inicial DATETIME,
	@Data_Final DATETIME,
	@Status_Transacao VARCHAR(10)
AS 
BEGIN

	/*********************************************************************************************************************/
	/*********************************************************************************************************************/
	/******************************************** MODO DE USO ************************************************************/
	/***				 DECLARE @T TABLE(																			   ***/
	/***				 NUMERO_CARTAO NUMERIC(16, 0),                                                                 ***/
	/***				 VALOR_TOTAL DECIMAL(19, 2),                                                                   ***/
	/***				 QUANTIDADE_TRANSACOES NUMERIC(18),                                                            ***/
	/***				 STATUS_TRANSACAO VARCHAR(10))                                                                 ***/
	/***				                                                                                               ***/
	/***				 INSERT @T                                                                                     ***/
	/***				 EXEC SP_TOTALIZA_TRANSACOES '1978-12-14 21:52:00.000', '2002-07-15 01:02:03.000', 'Pendente'  ***/
	/***				                                                                                               ***/
	/***				 SELECT                                                                                        ***/
	/***				  	*                                                                                          ***/
	/***				 FROM @T                                                                                       ***/
	/*********************************************************************************************************************/
	/*********************************************************************************************************************/
	/*********************************************************************************************************************/

	DECLARE @T TABLE(
		NUMERO_CARTAO NUMERIC(16, 0), 
		VALOR_TOTAL DECIMAL(19, 2), 
		QUANTIDADE_TRANSACOES NUMERIC(18),
		STATUS_TRANSACAO VARCHAR(10))

	INSERT INTO @T (
		NUMERO_CARTAO,
		VALOR_TOTAL,
		QUANTIDADE_TRANSACOES,
		STATUS_TRANSACAO
	) 
	SELECT
		A.Numero_Cartao,
		SUM(A.Valor_Transacao) AS VALOR_TOTAL,
		COUNT(*) AS QUANTIDADE_TRANSACOES,
		CASE A.Status_Transacao 
			WHEN 0 THEN 
				'Aprovada' 
			WHEN 1 THEN 
				'Pendente' 
			WHEN 2 THEN 
				'Cancelada' 
		END AS Status
	FROM tb_card_transacoes A
	WHERE
		A.Data_Transacao BETWEEN @Data_Inicial AND @Data_Final
		AND A.Status_Transacao = CASE LTRIM(RTRIM(@Status_Transacao)) 
									 WHEN 'Aprovada' THEN 
											0
									 WHEN 'Pendente' THEN 
											1
									 WHEN 'Cancelada' THEN 
											2
								  END
	GROUP BY
		A.Numero_Cartao,
		A.Status_Transacao

	SELECT
		*
	FROM @T

END
GO


