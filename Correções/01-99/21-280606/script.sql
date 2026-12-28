

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-280606'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'Dadosorc') AND (syscolumns.name = 'Filial')
	) =0
	 ALTER TABLE Dadosorc ADD Filial int  null 
	

	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'DadosMoviEstoque') AND (syscolumns.name = 'CodigoFilial')
	) =0
	 ALTER TABLE DadosMoviEstoque ADD CodigoFilial int  null 


	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'Caixas') AND (syscolumns.name = 'Filial')
	) =0
	 ALTER TABLE Caixas ADD Filial int  null 

	CREATE TABLE [Filial] (
		[CodigoFilial] [int] IDENTITY (1, 1) NOT NULL ,
		[CodigoLoja] [int] NOT NULL ,
		[NomeFilial] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[CentroAdministrativo] [int] NULL
		
	) ON [PRIMARY]


	ALTER TABLE [dbo].[Filial] WITH NOCHECK ADD 
		CONSTRAINT [PK_Filial] PRIMARY KEY  CLUSTERED 
		(
			[CodigoFilial],
			[CodigoLoja]

		)  ON [PRIMARY] 
	



	if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[EstoqueFilial]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
	drop table [dbo].[EstoqueFilial]
	 
	
	CREATE TABLE [dbo].[EstoqueFilial] (
		[id] [bigint] IDENTITY (1, 1) NOT NULL ,
		[CodigoLoja] [int] NULL ,
		[CodigoFilial] [int] NULL ,
		[CodigoProduto] [int] NULL ,
		[Estoque] [money] NULL 
	) ON [PRIMARY]
	 
	
	ALTER TABLE [dbo].[EstoqueFilial] ADD 
	CONSTRAINT [FK_EstoqueFilial_Filial] FOREIGN KEY 
	(
		[CodigoFilial],
		[CodigoLoja]
	) REFERENCES [dbo].[Filial] (
		[CodigoFilial],
		[CodigoLoja]
	) ON DELETE CASCADE ,
	CONSTRAINT [FK_EstoqueFilial_itensgradeproduto] FOREIGN KEY 
	(
		[CodigoProduto]
	) REFERENCES [dbo].[itensgradeproduto] (
		[chaveunica]
	) ON DELETE CASCADE 	 
	
	CREATE TABLE [dbo].[CentroAdministrativo] (
		[CodigoCentroADM] [int] IDENTITY (1, 1) NOT NULL ,
		[NomeCentroAdm] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
	) ON [PRIMARY]
	
	
	ALTER TABLE [dbo].[CentroAdministrativo] WITH NOCHECK ADD 
		CONSTRAINT [PK_CentroAdministrativo] PRIMARY KEY  CLUSTERED 
		(
			[CodigoCentroADM]
		)  ON [PRIMARY] 
	


	ALTER TABLE [dbo].[Filial] ADD 
		CONSTRAINT [FK_Filial_CentroAdministrativo] FOREIGN KEY 
		(
			[CentroAdministrativo]
		) REFERENCES [dbo].[CentroAdministrativo] (
			[CodigoCentroADM]
		) ON DELETE CASCADE  ON UPDATE CASCADE 
	

	 CREATE  INDEX [IX_loja_filial_dadosorc] ON [dbo].[dadosorc]([loja], [Filial]) ON [PRIMARY]

	 CREATE  INDEX [IX_Loja_CodigoFilial_DadosMoviEstoque] ON [dbo].[DadosMoviEstoque]([loja], [CodigoFilial]) ON [PRIMARY]

	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


