USE [fin_card]
GO

/****** Object:  Table [dbo].[tb_card_transacoes]    Script Date: 29/10/2025 14:32:29 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE TABLE [dbo].[tb_card_transacoes](
	[Id_Transacao] [bigint] IDENTITY(1,1) NOT NULL,
	[Numero_Cartao] [numeric](16, 0) NOT NULL,
	[Valor_Transacao] [decimal](19, 2) NOT NULL,
	[Data_Transacao] [datetime] NOT NULL,
	[Descricao] [varchar](255) NOT NULL,
	[Status_Transacao] [tinyint] NOT NULL,
 CONSTRAINT [PK_tb_card_transacoes] PRIMARY KEY CLUSTERED 
(
	[Id_Transacao] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]
) ON [PRIMARY]
GO

EXEC sys.sp_addextendedproperty @name=N'MS_Description', @value=N'0 = Aprovada, 1 = Pendente, 2 =Cancelada ' , @level0type=N'SCHEMA',@level0name=N'dbo', @level1type=N'TABLE',@level1name=N'tb_card_transacoes', @level2type=N'COLUMN',@level2name=N'Status_Transacao'
GO


