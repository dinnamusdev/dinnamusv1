

if (select count(*) from sysobjects where name='TOTAL_VENDEDOR' and xtype ='U') > 0    
drop table TOTAL_VENDEDOR 
go


if (select count(*) from sysobjects where name='OS_TOTAL_ITENS' and xtype ='U') > 0    
drop table OS_TOTAL_ITENS 
go

if (select count(*) from sysobjects where name='OS_TOTAL_SERVICO' and xtype ='U') > 0    
drop table OS_TOTAL_SERVICO
go

if (select count(*) from sysobjects where name='OS_VALOR_RECEBIDO_OK' and xtype ='U') > 0    
drop table OS_VALOR_RECEBIDO_OK
go


if (select count(*) from sysobjects where name='ResponsaveisProduto' and xtype ='U') > 0    
drop table ResponsaveisProduto 
go

if (select count(*) from sysobjects where name='ResponsaveisServico' and xtype ='U') > 0    
drop table ResponsaveisServico
go

if (select count(*) from sysobjects where name='ParcServico' and xtype ='U') > 0
drop table ParcServico
go

if (select count(*) from sysobjects where name='PagtoServico' and xtype ='U') > 0 
drop table PagtoServico
go
 
if (select count(*) from sysobjects where name='ServicosRealizados' and xtype ='U') > 0 
drop table ServicosRealizados
go

if (select count(*) from sysobjects where name='ItensServicos' and xtype ='U') > 0  
drop table ItensServicos
go 

if (select count(*) from sysobjects where name='ItensAcrescentados' and xtype ='U') > 0   
drop table ItensAcrescentados
go
 

if (select count(*) from sysobjects where name='ItensParaServico' and xtype ='U') > 0    
drop table ItensParaServico 
go

if (select count(*) from sysobjects where name='atendimento' and xtype ='U') > 0    
drop table atendimento 
go

if (select count(*) from sysobjects where name='responsaveis' and xtype ='U') > 0    
drop table responsaveis
go

if (select count(*) from sysobjects where name='tabeladeservicos' and xtype ='U') > 0    
drop table tabeladeservicos
go



if (select count(*) from sysobjects where name='gruposervico' and xtype ='U') > 0    
drop table gruposervico
go

CREATE TABLE [gruposervico] (
	[codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[LOJA] [int] NULL ,
	[COMISSAO] [money] NULL 
) ON [PRIMARY]
GO
 
CREATE TABLE [tabeladeservicos] (
	[codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[codgrupo] [int] NULL ,
	[preco] [money] NULL ,
	[loja] [int] NULL 
) ON [PRIMARY]
GO




CREATE TABLE [atendimento] (
	[codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[codatendente] [int] NULL ,
	[nomeatendente] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[dataentrada] [smalldatetime] NULL ,
	[horaentrada] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[codcliente] [int] NULL ,
	[nomecliente] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[previsaoentrega] [smalldatetime] NULL ,
	[horaprevista] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[conclusao] [smalldatetime] NULL ,
	[retirada] [smalldatetime] NULL ,
	[horaretirada] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[obs] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[situacao] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[desconto] [money] NULL ,
	[totalbruto] [money] NULL ,
	[percdesc] [money] NULL ,
	[loja] [int] NULL ,
	[localizacao] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_atendendimento] PRIMARY KEY  CLUSTERED 
	(
		[codigo]
	) WITH  FILLFACTOR = 90  ON [PRIMARY] 
) ON [PRIMARY]
 


CREATE TABLE [ItensAcrescentados] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NOT NULL ,
	[codprod] [int] NULL ,
	[descricao] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[codmov] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[nomemov] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[tipomov] [nvarchar] (1) COLLATE Latin1_General_CI_AS NULL ,
	[data] [smalldatetime] NULL ,
	[quantidade] [money] NULL ,
	[preco] [money] NULL ,
	[total] [money] NULL ,
	[codcor] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[codtam] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ref] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[descp] [money] NULL ,
	[descv] [money] NULL ,
	[tipodesc] [nvarchar] (1) COLLATE Latin1_General_CI_AS NULL ,
	[precooriginal] [money] NULL ,
	[nomecor] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[icms] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[unidade] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[loja] [int] NULL ,
	[vendedor] [int] NULL ,
	[nomevendedor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[docgerado] [int] NULL ,
	[st] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[aliquota] [money] NULL ,
	[codaliquota] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[descrateio] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[IMPRESSO] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[LIQUIDO] [money] NULL ,
	[CUSTO] [money] NULL ,
	[nome_impresso] [nvarchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[tabela] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[permitidodesconto] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[SITUACAO] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[CODITEM] [int] NULL ,
	[ITEM] [int] NULL ,
	[FEITO] [bit] NULL ,
	CONSTRAINT [IX_ItensAcrescentados] UNIQUE  NONCLUSTERED 
	(
		[idunico]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_ItensAcrescentados_atendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
GO



 


CREATE TABLE [ServicosRealizados] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[item] [int] NULL ,
	[coditem] [int] NULL ,
	[nomeitem] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[qt] [int] NULL ,
	[Tamanho] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Cor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[preco] [money] NULL ,
	[total] [money] NULL ,
	CONSTRAINT [PK_ServicosRealizados] PRIMARY KEY  CLUSTERED 
	(
		[idunico]
	) WITH  FILLFACTOR = 90  ON [PRIMARY] ,
	CONSTRAINT [FK_ServicosRealizados_atendendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
 


CREATE TABLE [ItensServicos] (
	[codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[descricao] [varchar] (255) COLLATE Latin1_General_CI_AS NULL ,
	[cor] [char] (20) COLLATE Latin1_General_CI_AS NULL ,
	[tamanho] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[fabricante] [varchar] (50) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
 


CREATE TABLE [PagtoServico] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[codforma] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[forma] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[data] [smalldatetime] NULL ,
	[time] [smalldatetime] NULL ,
	[valor] [money] NULL ,
	[dias] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[datafat] [smalldatetime] NULL ,
	[CONTROLE] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[grupoforma] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[destino] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[cartao] [int] NULL ,
	[avista] [varchar] (1) COLLATE Latin1_General_CI_AS NULL ,
	[loja] [int] NULL ,
	[feito] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[CODCAIXA] [int] NULL ,
	[OBJETOCAIXA] [int] NULL ,
	[CONTROLECX] [varchar] (15) COLLATE Latin1_General_CI_AS NULL ,
	[SITUACAO] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[tef] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[idforma] [int] NULL ,
	[letra] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[geradorparcelas] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[parcelas] [int] NULL ,
	CONSTRAINT [FK_PagtoServico_atendendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
 


CREATE TABLE [ParcServico] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[data] [smalldatetime] NULL ,
	[valor] [money] NULL ,
	[juros] [money] NULL ,
	[parcela] [nvarchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[codcheq] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CONTROLE] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[tipo] [nvarchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[tipodoc] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[destino] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[cartao] [int] NULL ,
	[avista] [varchar] (1) COLLATE Latin1_General_CI_AS NULL ,
	[loja] [int] NULL ,
	CONSTRAINT [FK_ParcServico_atendendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
 




CREATE TABLE [responsaveis] (
	[codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CPF] [varchar] (15) COLLATE Latin1_General_CI_AS NULL ,
	[RG] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[ENDERECO] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[FONE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
GO


CREATE TABLE [ResponsaveisProduto] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[codresponsavel] [int] NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[situacao] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[VALOR] [money] NULL ,
	[codigoitemservico] [int] NULL ,
	[datacomissao] [smalldatetime] NULL ,
	CONSTRAINT [FK_ResponsaveisProduto_ItensAcrescentados] FOREIGN KEY 
	(
		[codigoitemservico]
	) REFERENCES [ItensAcrescentados] (
		[idunico]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
GO


 

CREATE TABLE [ItensParaServico] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[item] [int] NULL ,
	[coditem] [int] NULL ,
	[nomeitem] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[qt] [int] NULL ,
	[Tamanho] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Cor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[fabricante] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[entregue] [char] (3) COLLATE Latin1_General_CI_AS NULL ,
	[dataentrega] [datetime] NULL ,
	CONSTRAINT [PK_ItensParaServico] PRIMARY KEY  CLUSTERED 
	(
		[idunico]
	) WITH  FILLFACTOR = 90  ON [PRIMARY] ,
	CONSTRAINT [FK_ItensParaServico_atendendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
GO



CREATE TABLE [ResponsaveisServico] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[codigo] [int] NULL ,
	[codresponsavel] [int] NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[situacao] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[VALOR] [money] NULL ,
	[codigoitemservico] [int] NULL ,
	[DATACOMISSAO] [smalldatetime] NULL ,
	CONSTRAINT [FK_ResponsaveisServico_atendimento] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [atendimento] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]
GO

CREATE TABLE [TabelaComissaoRespGrupoProduto] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[CodigoResp] [int] NULL ,
	[CodigoGrupo] [int] NULL ,
	[Comissao] [money] NULL 
) ON [PRIMARY]
GO


CREATE TABLE [TabelaComissaoServResp] (
	[idunico] [int] IDENTITY (1, 1) NOT NULL ,
	[CodigoResp] [int] NULL ,
	[CodigoGrupo] [int] NULL ,
	[Comissao] [money] NULL 
) ON [PRIMARY]
GO



drop view dbo.TOTAL_VENDEDOR
go

CREATE VIEW dbo.TOTAL_VENDEDOR
AS
SELECT     TOP 100 PERCENT CAST(dbo.dadosorc.codvendedor AS int) AS CodigoVendedor, dbo.dadosorc.vendedor AS Vendedor, SUM(dbo.pagtoorc.valor) 
                      AS ValorVendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.dadosorc.ControleCX
FROM         dbo.dadosorc INNER JOIN
                      dbo.pagtoorc ON dbo.dadosorc.codigo = dbo.pagtoorc.codigo
WHERE     (dbo.dadosorc.recebido = 'S') AND (dbo.dadosorc.feito <> 'U')
GROUP BY dbo.dadosorc.codvendedor, dbo.dadosorc.vendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.dadosorc.ControleCX
UNION
SELECT     CAST(dadosorc.codvendedor AS int) AS CodigoVendedor, dadosorc.vendedor AS Vendedor, SUM(pagtounif.valor) AS ValorVendedor, dbo.dadosorc.data, 
                      dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.dadosorc.ControleCX
FROM         notasunificadas INNER JOIN
                      pagtounif ON notasunificadas.docgerado = pagtounif.codigo AND notasunificadas.nota = pagtounif.NOTA INNER JOIN
                      dadosorc ON notasunificadas.nota = dadosorc.codigo
WHERE     (dbo.dadosorc.recebido = 'S') AND (dbo.dadosorc.feito = 'U')
GROUP BY dadosorc.codvendedor, dadosorc.vendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dadosorc.objetocaixa, dbo.dadosorc.ControleCX

	UNION
	SELECT     TOP 100 PERCENT CAST(dbo.atendimento.codatendente AS int) AS CodigoVendedor, dbo.atendimento.nomeatendente+'-(OS)' AS Vendedor, SUM(dbo.PagtoServico.valor) 
	                      AS ValorVendedor, dbo.PagtoServico.data, dbo.Atendimento.loja, dbo.PagtoServico.codcaixa, dbo.PagtoServico.objetocaixa, dbo.PagtoServico.ControleCX
	FROM         dbo.Atendimento INNER JOIN
	                      dbo.PagtoServico ON dbo.Atendimento.codigo = dbo.PagtoServico.codigo
	 
	GROUP BY dbo.Atendimento.codatendente, dbo.Atendimento.nomeatendente+'-(OS)', dbo.PagtoServico.data, dbo.Atendimento.loja, dbo.PagtoServico.codcaixa, dbo.PagtoServico.objetocaixa, 
	                      dbo.PagtoServico.ControleCX

go 


SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE VIEW dbo.OS_TOTAL_ITENS
AS
SELECT     codigo, SUM(total) AS valor_itens
FROM         dbo.ItensAcrescentados
GROUP BY codigo

GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO


CREATE VIEW dbo.OS_TOTAL_SERVICO
AS
SELECT     codigo, SUM(total) AS valor_SERVICOS
FROM         dbo.ServicosRealizados
GROUP BY codigo


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE VIEW dbo.OS_VALOR_RECEBIDO_OK
AS
SELECT     codigo, SUM(valor) AS VALOR_RECEBIDO
FROM         dbo.PagtoServico
WHERE     (SITUACAO = 'Caixa OK')
GROUP BY codigo

GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO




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
				   (@codusuario,'Ordem de Serviço - Caixa',@loja +'.5.24','N','OS-Caixa')
	

	insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
				   (@codusuario,'Ordem de Serviço - Atendente', @loja +'.5.25','N','OS-Atendente')


	insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
				   (@codusuario,'Ordem de Serviço - Encerra OS no Quitação', @loja +'.5.26','N','OS-EncerraQuitacao')


	insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
				   (@codusuario,'Ordem de Serviço - Resp. Obrigatorio', @loja +'.5.27','N','OS-RespObrigatorio')


	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario
go
 
insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Ordem de Serviço - Caixa','5.24','OS-Caixa')
go
insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Ordem de Serviço - Atendente','5.25','OS-Atendente')
go
insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Ordem de Serviço - Encerra OS no Quitação', '5.26','OS-EncerraQuitacao')
go
insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Ordem de Serviço - Resp. Obrigatorio', '5.27','OS-RespObrigatorio')

go
alter table grupo add comissao money null
go

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

Create view ConsultaComissao_OS
as

select responsaveisServico.codresponsavel,responsaveisServico.valor comissao,
ServicosRealizados.coditem CodigoServico,0 CodigoProduto, ServicosRealizados.nomeitem, 
 ServicosRealizados.preco, responsaveisServico.datacomissao
,'Serviço' TipoDeComissao, Atendimento.loja, ServicosRealizados.qt, atendimento.codigo codigoNota
from responsaveisServico inner join ServicosRealizados 
on ServicosRealizados.idunico= responsaveisServico.codigoitemservico
inner join atendimento on atendimento.codigo=ServicosRealizados.codigo
where responsaveisServico.valor > 0

union

select responsaveisProduto.codresponsavel,responsaveisProduto.valor comissao,
	0 CodigoServico,ItensAcrescentados.coditem CodigoProduto,ItensAcrescentados.descricao  ,
 ItensAcrescentados.preco, responsaveisProduto.datacomissao,'Produto' TipoDeComissao, Atendimento.loja,
ItensAcrescentados.quantidade qt, atendimento.codigo codigoNota
from responsaveisProduto inner join ItensAcrescentados 
on ItensAcrescentados.idunico= responsaveisProduto.codigoitemservico
inner join atendimento on atendimento.codigo=ItensAcrescentados.codigo
where responsaveisProduto.valor > 0


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE view wv_comissao_produtos
as
	select ItensAcrescentados.idunico, responsaveisProduto.codresponsavel,responsaveisProduto.nome, 
		ItensAcrescentados.coditem,
	       ItensAcrescentados.preco ,TabelaComissaoRespGrupoProduto.comissao,  responsaveisProduto.situacao,
		ItensAcrescentados.codigo, ItensAcrescentados.quantidade
	from ItensAcrescentados 
	inner join responsaveisProduto on responsaveisProduto.codigoitemservico=ItensAcrescentados.idunico
	inner join Itensgradeproduto on Itensgradeproduto.chaveunica=ItensAcrescentados.coditem
	inner join cadproduto on cadproduto.chaveunica=itensgradeproduto.codigo
	inner join grupo on grupo.codigo=cadproduto.grupo and grupo.loja=cadproduto.loja
	inner join TabelaComissaoRespGrupoProduto on TabelaComissaoRespGrupoProduto.codigogrupo= grupo.chaveunica
	where  TabelaComissaoRespGrupoProduto.codigoresp=responsaveisProduto.codresponsavel



GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE view wv_comissao_servico
as
	select ServicosRealizados.idunico, responsaveisServico.codresponsavel,responsaveisServico.nome, ServicosRealizados.coditem,
	       ServicosRealizados.preco ,TabelaComissaoServResp.comissao,  responsaveisServico.situacao, ServicosRealizados.codigo,ServicosRealizados.qt  Quantidade
	from ServicosRealizados 
	inner join responsaveisServico on responsaveisServico.codigoitemservico=ServicosRealizados.idunico
	inner join Tabeladeservicos on Tabeladeservicos.codigo=ServicosRealizados.coditem
	inner join TabelaComissaoServResp on TabelaComissaoServResp.codigogrupo= Tabeladeservicos.codgrupo
	where  TabelaComissaoServResp.codigoresp=responsaveisServico.codresponsavel
	
 





GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO


 
 


