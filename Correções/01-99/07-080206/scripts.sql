use principal
alter table apagar add sacado int null

CREATE TABLE [SACADO] (
	[CODIGO] [int] IDENTITY (1, 1) NOT NULL ,
	[NOME] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ENDERECO] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[BAIRRO] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CIDADE] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[FONE] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CNPJ] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[RESPONSAVEL] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[LOJA] [int] NULL 
) ON [PRIMARY]
GO


