USE [fin_card]
GO

/****** Object:  View [dbo].[vwConsolidacaoUltimoMes]    Script Date: 20/10/2025 01:43:27 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE VIEW [dbo].[vwConsolidacaoUltimoMes] AS
SELECT
	A.NumCartao,
	SUM(A.Valor) AS Total,
	COUNT(*) AS QdtTransacao,
	CONVERT(VARCHAR(20), A.Data, 101) AS Data ,
	A.Status,
	A.Categoria
FROM dbo.fnTvfTransacoesCategorizadas(DATEADD(MONTH,-1,CONVERT(VARCHAR,(YEAR(GETDATE()))) + '-' + CONVERT(VARCHAR,(MONTH(GETDATE()))) + '-01'), DATEADD(DAY,-1,CONVERT(VARCHAR,(YEAR(GETDATE()))) + '-' + CONVERT(VARCHAR,(MONTH(GETDATE()))) + '-01')) A
GROUP BY
	A.NumCartao,
	A.Status,
	A.Categoria,
	CONVERT(VARCHAR(20), A.Data, 101)

GO


