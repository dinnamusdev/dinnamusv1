
 
use principal
go

BEGIN TRAN
 
If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-060806' )  >0 
   begin	
      print '1.1-DTI-060806 JA FOI EXECUTADO NESTE BANCO'
       	
   end
 
else
begin
	    
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---

if object_id(N'[dbo].[PK_vendedor]')IS  NULL 
   BEGIN
    ALTER TABLE [dbo].[vendedor] WITH NOCHECK ADD 
	CONSTRAINT [PK_vendedor] PRIMARY KEY  CLUSTERED 
	(
		[CHAVEUNICA]
	) WITH  FILLFACTOR = 90  ON [PRIMARY] 
   END 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_PerfilComissao_Produto_PerfilComissao]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[PerfilComissao_Produto] DROP CONSTRAINT FK_PerfilComissao_Produto_PerfilComissao
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_PerfilComissao_Servico_PerfilComissao]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[PerfilComissao_Servico] DROP CONSTRAINT FK_PerfilComissao_Servico_PerfilComissao
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[PerfilComissao]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[PerfilComissao]
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[PerfilComissao_Produto]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[PerfilComissao_Produto]
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[PerfilComissao_Servico]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[PerfilComissao_Servico]
 

CREATE TABLE [dbo].[PerfilComissao] (
	[CodPerfilComissao] [int] IDENTITY (1, 1) NOT NULL ,
	[NomePerfilComissao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Ativo] [bit] NULL ,
	[Loja] [int] NULL 
) ON [PRIMARY]
 

CREATE TABLE [dbo].[PerfilComissao_Produto] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodPerfilComissao] [int] NOT NULL ,
	[CodigoGrupo] [int] NULL ,
	[Percentual] [float] NOT NULL 
) ON [PRIMARY]
 

CREATE TABLE [dbo].[PerfilComissao_Servico] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodPerfilComissao] [int] NULL ,
	[CodigoGrupo] [int] NULL ,
	[Percentual] [float] NOT NULL 
) ON [PRIMARY]
 

ALTER TABLE [dbo].[PerfilComissao] WITH NOCHECK ADD 
	CONSTRAINT [PK_PerfilComissao] PRIMARY KEY  CLUSTERED 
	(
		[CodPerfilComissao]
	) WITH  FILLFACTOR = 90  ON [PRIMARY] 
 

ALTER TABLE [dbo].[PerfilComissao] ADD 
	CONSTRAINT [DF_PerfilComissao_Ativo] DEFAULT (1) FOR [Ativo]
 

 CREATE  INDEX [IX_PerfilComissao_Produto] ON [dbo].[PerfilComissao_Produto]([CodPerfilComissao]) WITH  FILLFACTOR = 90 ON [PRIMARY]
 

 CREATE  INDEX [IX_PerfilComissao_Servico] ON [dbo].[PerfilComissao_Servico]([CodPerfilComissao]) WITH  FILLFACTOR = 90 ON [PRIMARY]
 

ALTER TABLE [dbo].[PerfilComissao_Produto] ADD 
	CONSTRAINT [FK_PerfilComissao_Produto_PerfilComissao] FOREIGN KEY 
	(
		[CodPerfilComissao]
	) REFERENCES [dbo].[PerfilComissao] (
		[CodPerfilComissao]
	)
 

ALTER TABLE [dbo].[PerfilComissao_Servico] ADD 
	CONSTRAINT [FK_PerfilComissao_Servico_PerfilComissao] FOREIGN KEY 
	(
		[CodPerfilComissao]
	) REFERENCES [dbo].[PerfilComissao] (
		[CodPerfilComissao]
	)
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Itensorc') AND (syscolumns.name = 'ComissaoVendedor')
) =0
   alter table itensorc add ComissaoVendedor money null

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Itensorc') AND (syscolumns.name = 'DataComissao')
) =0
   alter table itensorc add DataComissao datetime null 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'ComissaoVendedor')
) =0
   alter table ItensAcrescentados add ComissaoVendedor money null 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'DataComissao')
) =0
   alter table ItensAcrescentados add DataComissao datetime null 


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ServicosRealizados') AND (syscolumns.name = 'ComissaoVendedor')
) =0
alter table ServicosRealizados add ComissaoVendedor money null


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ServicosRealizados') AND (syscolumns.name = 'DataComissao')
) =0
alter table ServicosRealizados add DataComissao datetime null


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Dadosorc') AND (syscolumns.name = 'COO')
) =0
  begin	
    alter table Dadosorc add COO varchar(15) null
    CREATE  INDEX [IX_dadosorc_COO] ON [dbo].[dadosorc]([COO]) ON [PRIMARY]
  end

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_Vendedor_Grupo_Produto_Vendedor_ComissaoPerfilModulo]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[Vendedor_Grupo_Produto] DROP CONSTRAINT FK_Vendedor_Grupo_Produto_Vendedor_ComissaoPerfilModulo
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_Vendedor_Grupo_Servico_Vendedor_ComissaoPerfilModulo]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[Vendedor_Grupo_Servico] DROP CONSTRAINT FK_Vendedor_Grupo_Servico_Vendedor_ComissaoPerfilModulo
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_Vendedor_ComissaoPerfilModulo_Vendedor_ModuloVenda]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[Vendedor_ComissaoPerfilModulo] DROP CONSTRAINT FK_Vendedor_ComissaoPerfilModulo_Vendedor_ModuloVenda
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Vendedor_ComissaoPerfilModulo]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Vendedor_ComissaoPerfilModulo]
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Vendedor_Grupo_Produto]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Vendedor_Grupo_Produto]
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Vendedor_Grupo_Servico]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Vendedor_Grupo_Servico]
 

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Vendedor_ModuloVenda]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Vendedor_ModuloVenda]
 

CREATE TABLE [dbo].[Vendedor_ComissaoPerfilModulo] (
	[CodPerfilComissaoModulo] [int] IDENTITY (1, 1) NOT NULL ,
	[CodVendedor] [int] NULL ,
	[CodModulo] [int] NULL ,
	[CodPerfilComissao] [int] NULL 
) ON [PRIMARY]
 

CREATE TABLE [dbo].[Vendedor_Grupo_Produto] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodPerfilComissaoModulo] [int] NOT NULL ,
	[CodigoGrupo] [int] NULL ,
	[Percentual] [float] NOT NULL ,
	[Loja] [int] NULL 
) ON [PRIMARY]
 

CREATE TABLE [dbo].[Vendedor_Grupo_Servico] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodPerfilComissaoModulo] [int] NOT NULL ,
	[CodigoGrupo] [int] NULL ,
	[Percentual] [float] NOT NULL ,
	[Loja] [int] NULL 
) ON [PRIMARY]
 

CREATE TABLE [dbo].[Vendedor_ModuloVenda] (
	[CodModulo] [int] IDENTITY (1, 1) NOT NULL ,
	[NomeModulo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
 
INSERT INTO Vendedor_ModuloVenda (NomeModulo) values ('ORÇAMENTO')
INSERT INTO Vendedor_ModuloVenda (NomeModulo) values ('VENDA')
INSERT INTO Vendedor_ModuloVenda (NomeModulo) values ('CHECKOUT')
INSERT INTO Vendedor_ModuloVenda (NomeModulo) values ('ORDERM DE SERVICO')

ALTER TABLE [dbo].[Vendedor_ComissaoPerfilModulo] WITH NOCHECK ADD 
	CONSTRAINT [PK_Vendedor_PerfilComissaoModulo] PRIMARY KEY  CLUSTERED 
	(
		[CodPerfilComissaoModulo]
	)  ON [PRIMARY] 
 

ALTER TABLE [dbo].[Vendedor_ModuloVenda] WITH NOCHECK ADD 
	CONSTRAINT [PK_Vendedor_ModuloVenda] PRIMARY KEY  CLUSTERED 
	(
		[CodModulo]
	)  ON [PRIMARY] 
 

 CREATE  INDEX [IX_Vendedor_Grupo_Produto] ON [dbo].[Vendedor_Grupo_Produto]([CodPerfilComissaoModulo]) WITH  FILLFACTOR = 90 ON [PRIMARY]
  

 CREATE  INDEX [IX_Vendedor_Grupo_Servico] ON [dbo].[Vendedor_Grupo_Servico]([CodPerfilComissaoModulo]) WITH  FILLFACTOR = 90 ON [PRIMARY]
 

ALTER TABLE [dbo].[Vendedor_ComissaoPerfilModulo] ADD 
	CONSTRAINT [FK_Vendedor_ComissaoPerfilModulo_vendedor] FOREIGN KEY 
	(
		[CodVendedor]
	) REFERENCES [dbo].[vendedor] (
		[CHAVEUNICA]
	),
	CONSTRAINT [FK_Vendedor_ComissaoPerfilModulo_Vendedor_ModuloVenda] FOREIGN KEY 
	(
		[CodModulo]
	) REFERENCES [dbo].[Vendedor_ModuloVenda] (
		[CodModulo]
	)
 

ALTER TABLE [dbo].[Vendedor_Grupo_Produto] ADD 
	CONSTRAINT [FK_Vendedor_Grupo_Produto_Vendedor_ComissaoPerfilModulo] FOREIGN KEY 
	(
		[CodPerfilComissaoModulo]
	) REFERENCES [dbo].[Vendedor_ComissaoPerfilModulo] (
		[CodPerfilComissaoModulo]
	)
 

ALTER TABLE [dbo].[Vendedor_Grupo_Servico] ADD 
	CONSTRAINT [FK_Vendedor_Grupo_Servico_Vendedor_ComissaoPerfilModulo] FOREIGN KEY 
	(
		[CodPerfilComissaoModulo]
	) REFERENCES [dbo].[Vendedor_ComissaoPerfilModulo] (
		[CodPerfilComissaoModulo]
	)


   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---
  
    -- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
   If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-060806' )  =0 
       begin
          insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-060806' ,getdate(),'Fernando')
          Print 'Script 1.1-DTI-060806 EXECUTADO COM SUCESSO !!!!'
       end
end 

IF @@ERROR <> 0 
   ROLLBACK TRAN
ELSE
   COMMIT TRAN	
 










