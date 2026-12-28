use principal
go


----------------------------------
------ ( TABELA situacaoch )------
----------------------------------



IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'situacaoch') AND (syscolumns.name = 'devolucao')
) =0
 ALTER TABLE situacaoch 	ADD devolucao char(1)  NULL 
 GO



----------------------------------
------ ( TABELA situacaoch )------
----------------------------------



IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'cliente') AND (syscolumns.name = 'cpfconjuge')
) =0
 ALTER TABLE clientes 	ADD cpfconjuge varchar(15)  NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'cliente') AND (syscolumns.name = 'rgconjuge')
) =0
 ALTER TABLE clientes 	ADD rgconjuge varchar(15)  NULL 
 GO



----------------------------------
------ ( TABELA caixa )------
----------------------------------



IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'caixa') AND (syscolumns.name = 'numero_duplicata')
) =0
 ALTER TABLE caixa ADD numero_duplicata varchar(30)  NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'caixa') AND (syscolumns.name = 'parcela_duplicata')
) =0
 ALTER TABLE caixa ADD parcela_duplicata varchar(30)  NULL 
 GO




----------------------------------
------ ( TABELA clientes )------
----------------------------------



IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'clientes') AND (syscolumns.name = 'salario')
) =0
 ALTER TABLE clientes ADD salario money  NULL 
 GO



----------------------------------
-------- ( TABELA LOJAS  )--------
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Lojas') AND (syscolumns.name = 'TabelaPrecoPadraoClienteCheckOut')
) =0
 ALTER TABLE lojas add TabelaPrecoPadraoClienteCheckOut smallint  NULL 
 GO




IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Lojas') AND (syscolumns.name = 'ControleLimiteCredito')
) =0
 ALTER TABLE lojas add ControleLimiteCredito bit  NULL 
 GO



IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Lojas') AND (syscolumns.name = 'PermitirVendaAbaixoCusto')
) =0
 ALTER TABLE lojas add PermitirVendaAbaixoCusto bit  NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Lojas') AND (syscolumns.name = 'UtilizarDescMaximoGrupoProduto')
) =0
 ALTER TABLE lojas add UtilizarDescMaximoGrupoProduto bit  NULL 
 GO

----------------------------------
-------- ( TABELA CAIXA  )--------
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Caixa') AND (syscolumns.name = 'Numero_Duplicata')
) =0
 ALTER TABLE caixa add numero_duplicata varchar(20)  NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'Caixa') AND (syscolumns.name = 'Parcela_Duplicata')
) =0
 ALTER TABLE caixa add numero_parcela varchar(20)  NULL 
 GO



----------------------------------
------- (TABELA BAIXAREC )--------
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'baixarec') AND (syscolumns.name = 'vencimento')
) =0
 ALTER TABLE baixarec add vencimento smalldatetime NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'baixarec') AND (syscolumns.name = 'idRecebimento')
) =0
 ALTER TABLE baixarec add idRecebimento varchar(20) NULL 
 GO


----------------------------------
------- (TABELA ITENSORC )--------
----------------------------------

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'custo_av')
) =0
 ALTER TABLE itensorc add custo_av money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'custo_ap')
) =0
 ALTER TABLE itensorc add custo_ap money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'lucro_av')
) =0
 ALTER TABLE itensorc add lucro_av money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'lucro_ap')
) =0
 ALTER TABLE itensorc add lucro_ap money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'perc_desc_autorizado')
) =0
 ALTER TABLE itensorc add perc_desc_autorizado money NULL 
 GO

----------------------------------
-- (TABELA ItensAcrescentados )---
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'custo_av')
) =0
 ALTER TABLE ItensAcrescentados add custo_av money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'custo_ap')
) =0
 ALTER TABLE ItensAcrescentados add custo_ap money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'lucro_av')
) =0
 ALTER TABLE ItensAcrescentados add lucro_av money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados') AND (syscolumns.name = 'lucro_ap')
) =0
 ALTER TABLE ItensAcrescentados add lucro_ap money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados ') AND (syscolumns.name = 'CUSTO')
) =0
 ALTER TABLE ItensAcrescentados add CUSTO money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'ItensAcrescentados ') AND (syscolumns.name = 'LIQUIDO')
) =0
 ALTER TABLE ItensAcrescentados add LIQUIDO money NULL 
 GO







----------------------------------
-- (TABELA SERVICOSREALIZADOS )---
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'custo_av')
) =0
 ALTER TABLE SERVICOSREALIZADOS add custo_av money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'custo_ap')
) =0
 ALTER TABLE SERVICOSREALIZADOS add custo_ap money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'lucro_av')
) =0
 ALTER TABLE SERVICOSREALIZADOS add lucro_av money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'lucro_ap')
) =0
 ALTER TABLE SERVICOSREALIZADOS add lucro_ap money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'CUSTO')
) =0
 ALTER TABLE SERVICOSREALIZADOS add CUSTO money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'LIQUIDO')
) =0
 ALTER TABLE SERVICOSREALIZADOS add LIQUIDO money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'PRECOORIGINAL')
) =0
 ALTER TABLE SERVICOSREALIZADOS add PRECOORIGINAL money NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'permitidodesconto')
) =0
 ALTER TABLE SERVICOSREALIZADOS add permitidodesconto CHAR(1) NULL 
 GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'DESCV')
) =0
 ALTER TABLE SERVICOSREALIZADOS add DESCV money NULL 
 GO

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'SERVICOSREALIZADOS') AND (syscolumns.name = 'DESCP')
) =0
 ALTER TABLE SERVICOSREALIZADOS add DESCP money NULL 
 GO

----------------------------------
-- ( TABELA TABELADESERVICOS ) ---
----------------------------------


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'tabeladeservicos') AND (syscolumns.name = 'custo')
) =0
 ALTER TABLE tabeladeservicos add custo money NULL 
 GO


----------------------------------
--  ( INCLUSAO PERFIL DE ACESSO ) -
----------------------------------

declare @codusuario int, @loja varchar(1)
declare lista_usuario cursor for 
SELECT DISTINCT codusuario, LEFT(nivel, 1) AS Loja
FROM         AcessoUsuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja


while @@fetch_status=0
begin
		
	insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
				   (@codusuario,'Agenda Financeira de Compromisso',@loja +'.6.14','N','AgendaFinanceira')
	

	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario
go
 
insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Agenda Financeira de Compromisso','6.14','AgendaFinanceira')
go


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[DescontoGrupoProduto]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[DescontoGrupoProduto]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[DescontoGrupoServicos]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[DescontoGrupoServicos]
GO

CREATE TABLE [dbo].[DescontoGrupoProduto] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodigoGrupo] [int] NULL ,
	[CodigoUsuario] [int] NULL ,
	[desconto] [float] NULL 
) ON [PRIMARY]
GO

CREATE TABLE [dbo].[DescontoGrupoServicos] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodigoGrupo] [int] NULL ,
	[Loja] [int] NULL ,
	[CodigoUsuario] [int] NULL ,
	[desconto] [float] NULL 
) ON [PRIMARY]
GO


ALTER TABLE [dbo].[gruposervico] WITH NOCHECK ADD 
	CONSTRAINT [PK_gruposervico] PRIMARY KEY  CLUSTERED 
	(
		[codigo],
		[LOJA]
	)  ON [PRIMARY] 
GO


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_DescontoGrupoProduto_grupo]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[DescontoGrupoProduto] DROP CONSTRAINT FK_DescontoGrupoProduto_grupo
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_subgrupo_grupo]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[subgrupo] DROP CONSTRAINT FK_subgrupo_grupo
GO

ALTER TABLE [dbo].[DescontoGrupoProduto] ADD 
	CONSTRAINT [FK_DescontoGrupoProduto_grupo] FOREIGN KEY 
	(
		[CodigoGrupo]
	) REFERENCES [dbo].[grupo] (
		[chaveunica]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
GO

ALTER TABLE [dbo].[DescontoGrupoServicos] ADD 
	CONSTRAINT [FK_DescontoGrupoServicos_gruposervico] FOREIGN KEY 
	(
		[CodigoGrupo],
		[Loja]
	) REFERENCES [dbo].[gruposervico] (
		[codigo],
		[LOJA]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
GO


SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE VIEW dbo.WV_LUCRATIVIDADE_CUSTO_VENDA_OS
AS
SELECT     ATENDIMENTO.LOJA,ATENDIMENTO.CONCLUSAO DATA, SERVICOSREALIZADOS.CODITEM, GRUPOSERVICO.NOME GRUPO, SERVICOSREALIZADOS.LIQUIDO, 
                      SERVICOSREALIZADOS.CUSTO, SERVICOSREALIZADOS.CUSTO / CASE WHEN SERVICOSREALIZADOS.QT IS NULL 
                      THEN 1 ELSE SERVICOSREALIZADOS.QT END CUSTO_UNITARIO, SERVICOSREALIZADOS.CUSTO_AP, SERVICOSREALIZADOS.CUSTO_AV, 
                      SERVICOSREALIZADOS.LUCRO_AP, SERVICOSREALIZADOS.LUCRO_AV, 'OS SERVICOS' TIPO
FROM         SERVICOSREALIZADOS INNER JOIN
                      ATENDIMENTO ON ATENDIMENTO.CODIGO = SERVICOSREALIZADOS.CODIGO INNER JOIN
                      TABELADESERVICOS ON TABELADESERVICOS.CODIGO = SERVICOSREALIZADOS.CODITEM LEFT OUTER JOIN
                      GRUPOSERVICO ON TABELADESERVICOS.CODGRUPO = GRUPOSERVICO.CODIGO
WHERE     ATENDIMENTO.SITUACAO = 'Concluido'
UNION
SELECT    ATENDIMENTO.LOJA, ATENDIMENTO.CONCLUSAO DATA, ITENSACRESCENTADOS.CODITEM, GRUPO.DESCRICAO GRUPO, ITENSACRESCENTADOS.LIQUIDO, 
                      ITENSACRESCENTADOS.CUSTO, CUSTO / CASE WHEN ITENSACRESCENTADOS.QUANTIDADE IS NULL 
                      THEN 1 ELSE ITENSACRESCENTADOS.QUANTIDADE END CUSTO_UNITARIO, ITENSACRESCENTADOS.CUSTO_AP, ITENSACRESCENTADOS.CUSTO_AV,
                       ITENSACRESCENTADOS.LUCRO_AP, ITENSACRESCENTADOS.LUCRO_AV, 'OS PECAS' TIPO
FROM         ITENSACRESCENTADOS INNER JOIN
                      ATENDIMENTO ON ATENDIMENTO.CODIGO = ITENSACRESCENTADOS.CODIGO INNER JOIN
                      ITENSGRADEPRODUTO ON ITENSACRESCENTADOS.CODITEM = ITENSGRADEPRODUTO.CHAVEUNICA INNER JOIN
                      CADPRODUTO ON ITENSGRADEPRODUTO.CODIGO = CADPRODUTO.CHAVEUNICA LEFT OUTER JOIN
                      GRUPO ON CADPRODUTO.GRUPO = GRUPO.CODIGO AND CADPRODUTO.LOJA = GRUPO.LOJA
WHERE     ATENDIMENTO.SITUACAO = 'Concluido'
UNION
SELECT     DADOSORC.LOJA,DADOSORC.DATA, ITENSORC.CODPROD, GRUPO.DESCRICAO GRUPO, ITENSORC.LIQUIDO, ITENSORC.CUSTO, 
                      CUSTO / CASE WHEN ITENSORC.QUANTIDADE IS NULL THEN 1 ELSE ITENSORC.QUANTIDADE END CUSTO_UNITARIO, ITENSORC.CUSTO_AP, 
                      ITENSORC.CUSTO_AV, ITENSORC.LUCRO_AP, ITENSORC.LUCRO_AV, 'VENDA BALCAO' TIPO
FROM         ITENSORC INNER JOIN
                      DADOSORC ON DADOSORC.CODIGO = ITENSORC.CODIGO INNER JOIN
                      ITENSGRADEPRODUTO ON ITENSORC.CODPROD = ITENSGRADEPRODUTO.CHAVEUNICA INNER JOIN
                      CADPRODUTO ON ITENSGRADEPRODUTO.CODIGO = CADPRODUTO.CHAVEUNICA LEFT OUTER JOIN
                      GRUPO ON CADPRODUTO.GRUPO = GRUPO.CODIGO AND CADPRODUTO.LOJA = GRUPO.LOJA
WHERE     DADOSORC.RECEBIDO = 'S'



GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

