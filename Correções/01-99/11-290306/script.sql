if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Itensgradeproduto_busca_extra]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Itensgradeproduto_busca_extra]
GO

CREATE TABLE [dbo].[Itensgradeproduto_busca_extra] (
	[id] [int] IDENTITY (1, 1) NOT FOR REPLICATION  NOT NULL ,
	[codigo_grade] [int] NOT NULL ,
	[NomeCodigo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Codigo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[Itensgradeproduto_busca_extra] WITH NOCHECK ADD 
	CONSTRAINT [PK_Itensgradeproduto_busca_extra] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
GO

 CREATE  INDEX [IX_Itensgradeproduto_busca_extra] ON [dbo].[Itensgradeproduto_busca_extra]([codigo_grade]) ON [PRIMARY]
GO

 CREATE  INDEX [IX_Itensgradeproduto_busca_extra_1] ON [dbo].[Itensgradeproduto_busca_extra]([Codigo]) ON [PRIMARY]
GO

ALTER TABLE [dbo].[Itensgradeproduto_busca_extra] ADD 
	CONSTRAINT [FK_Itensgradeproduto_busca_extra_itensgradeproduto] FOREIGN KEY 
	(
		[codigo_grade]
	) REFERENCES [dbo].[itensgradeproduto] (
		[chaveunica]
	) ON DELETE CASCADE 
GO