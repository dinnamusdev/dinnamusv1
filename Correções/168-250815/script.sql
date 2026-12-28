--SCRIPT PARTE DO PACOTE 168-250815
declare @name_default varchar(200)
DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[FK_off_trocaitens_off_troca]'') and OBJECTPROPERTY(id, N''IsForeignKey'') = 1)
ALTER TABLE [dbo].[off_trocaitens] DROP CONSTRAINT FK_off_trocaitens_off_troca


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_finalidadecomprovantes_Versionamento]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_finalidadecomprovantes_Versionamento]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_finalidadecomprovantes_RegistrarExcluido]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_finalidadecomprovantes_RegistrarExcluido]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_impressoras_Versionamento]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_impressoras_Versionamento]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_impressoras_RegistrarExcluido]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_impressoras_RegistrarExcluido]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_modeloimpressoranaofiscal_Versionamento]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_modeloimpressoranaofiscal_Versionamento]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_modeloimpressoranaofiscal_RegistrarExcluido]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_modeloimpressoranaofiscal_RegistrarExcluido]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_publicidade_Versionamento]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_publicidade_Versionamento]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[Gatilho_off_publicidade_RegistrarExcluido]'') and OBJECTPROPERTY(id, N''IsTrigger'') = 1)
drop trigger [dbo].[Gatilho_off_publicidade_RegistrarExcluido]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[OFF_NOTIFICACAO]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[OFF_NOTIFICACAO]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[OFF_NOTIFICACAO_DET]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[OFF_NOTIFICACAO_DET]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_ConfiguracaoEstacao]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_ConfiguracaoEstacao]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_ExcessaoCampos]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_ExcessaoCampos]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_HistoricoSincronismo]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_HistoricoSincronismo]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_HistoricoSincronismoEnvio]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_HistoricoSincronismoEnvio]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_dadosultimavenda]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_dadosultimavenda]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_dadosultimavenda_prevenda]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_dadosultimavenda_prevenda]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_finalidadecomprovantes]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_finalidadecomprovantes]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_impressoras]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_impressoras]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_modeloimpressoranaofiscal]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_modeloimpressoranaofiscal]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_nivelamento]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_nivelamento]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_publicidade]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_publicidade]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_tabelasincronismo]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_tabelasincronismo]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_tabelasincronismo_indice]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_tabelasincronismo_indice]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_tabelasincronismo_indice_campos]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_tabelasincronismo_indice_campos]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_troca]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_troca]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[off_trocaitens]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[off_trocaitens]


CREATE TABLE [dbo].[OFF_NOTIFICACAO] (
	[ID] [int] NOT NULL ,
	[CODIGOPDV] [int] NULL ,
	[DATA] [smalldatetime] NULL ,
	[VISUALIZADA] [smalldatetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[OFF_NOTIFICACAO_DET] (
	[ID] [int] NOT NULL ,
	[IDNOTIFICACAO] [int] NULL ,
	[ITEM] [int] NULL ,
	[CODIGOPRODUTO] [int] NULL ,
	[NOMEPRODUTO] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[INFO] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[CAMPO] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[OK] [bit] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_ConfiguracaoEstacao] (
	[CodigoPDV] [int] NOT NULL ,
	[Loja] [int] NULL ,
	[Host] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[LojaAtual] [int] NOT NULL ,
	[CaixaVinculadoAoPDV] [int] NULL ,
	[OperadorVinculadoAoPDV] [int] NULL ,
	[ModoDeConexao] [int] NULL ,
	[TipoInstalacao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[DiretorioPadraoEnvio] [varchar] (2000) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[diaaberto] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[lda] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_ExcessaoCampos] (
	[id] [int] NOT NULL ,
	[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[NomeCampo] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[TipoCampoOFF] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_HistoricoSincronismo] (
	[id] [int] NOT NULL ,
	[CodigoPDV] [int] NULL ,
	[Data] [datetime] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_HistoricoSincronismoEnvio] (
	[id] [int] NOT NULL ,
	[CodigoPDV] [int] NULL ,
	[DataEnvio] [datetime] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_dadosultimavenda] (
	[CodigoUltimaVenda] [bigint] NOT NULL ,
	[CodigoUltimoItemImpresso] [int] NULL ,
	[TipoComprovante] [varchar] (30) COLLATE Latin1_General_CI_AS NULL ,
	[coo] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[desconto] [float] NULL ,
	[descontoatacado] [float] NULL ,
	[prevenda_concomitante] [bit] NULL ,
	[prevenda] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[codigotroca] [bigint] NULL ,
	[creditotroca] [float] NULL ,
	[momentoimpressao] [varchar] (30) COLLATE Latin1_General_CI_AS NULL ,
	[idcliente] [varchar] (30) COLLATE Latin1_General_CI_AS NULL ,
	[descontoperc] [float] NULL ,
	[acrescimo_avulso_perc] [float] NULL ,
	[acrescimo_avulso_vlr] [float] NULL ,
	[acrescimo_pagto_vlr] [float] NULL ,
	[vendedor] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[descontoprevenda] [float] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_dadosultimavenda_prevenda] (
	[id] [bigint] NOT NULL ,
	[CodigoUltimaVenda] [bigint] NOT NULL ,
	[CODIGOVENDAONLINE] [bigint] NULL ,
	[CODIGOCOTACAO] [bigint] NULL ,
	[CODIGOORCAMENTO] [bigint] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_finalidadecomprovantes] (
	[CodigoTipoComprovante] [int] NOT NULL ,
	[FinalidadeComprovante] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_impressoras] (
	[CodigoImpressora] [int] NOT NULL ,
	[NomeImpressora] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Porta] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoTipoComprovante] [int] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_modeloimpressoranaofiscal] (
	[id] [int] NOT NULL ,
	[ModeloImp] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoAcionarGaveta] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoAcionarGuilhotina] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_nivelamento] (
	[id] [int] NOT NULL ,
	[TipoCampoSQL] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[TipoCampoJavaDB] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[UsarTamanho] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_publicidade] (
	[id] [int] NOT NULL ,
	[Imagem] [image] NULL ,
	[Descricao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ordem] [int] NULL ,
	[ativo] [bit] NULL ,
	[TempoVisivel] [int] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]


CREATE TABLE [dbo].[off_tabelasincronismo] (
	[id] [int] NOT NULL ,
	[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChaveEstrangeira] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[TabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[CampoTabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimariaIdentidade] [bit] NULL ,
	[SincRec] [bit] NULL ,
	[SincEnv] [bit] NULL ,
	[UsarCampoSinc] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_tabelasincronismo_indice] (
	[id] [int] NOT NULL ,
	[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[NomeIndice] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Unico] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_tabelasincronismo_indice_campos] (
	[id] [int] NOT NULL ,
	[NomeIndice] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[NomeCampo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_troca] (
	[Id] [bigint] NOT NULL ,
	[data] [smalldatetime] NULL ,
	[IDCliente] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[NomeCliente] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Obs] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Atendente] [int] NULL ,
	[Usuario] [int] NULL ,
	[Status] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoVendaCreditada] [bigint] NULL ,
	[seq] [int] NULL ,
	[sinc] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[estoque] [bit] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[off_trocaitens] (
	[idunico] [bigint] NOT NULL ,
	[codigo] [bigint] NOT NULL ,
	[codprod] [int] NULL ,
	[descricao] [nvarchar] (100) COLLATE Latin1_General_CI_AS NULL ,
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
	[permitidoDesconto] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[CUSTO] [int] NULL ,
	[TABELA] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[nome_impresso] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[LIQUIDO] [money] NULL ,
	[IMPRESSO] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[st] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[descrateio] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[codaliquota] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[aliquota] [money] NULL ,
	[IDLOTE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[DescontoLiberado] [money] NULL ,
	[CodigoUsuarioAutorizouTroca] [int] NULL ,
	[SEQ] [int] NULL ,
	[PercIPI] [money] NULL ,
	[ValorIPI] [money] NULL ,
	[SituacaoTributariaDesc] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ValorIcms] [money] NULL ,
	[BaseCalcValorIcms] [money] NULL ,
	[ValorIcmsSubst] [money] NULL ,
	[BaseCalcValorIcmsSubst] [money] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[ncm] [varchar] (8) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[OFF_NOTIFICACAO] WITH NOCHECK ADD 
	CONSTRAINT [PK_OFF_NOTIFICACAO] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[OFF_NOTIFICACAO_DET] WITH NOCHECK ADD 
	CONSTRAINT [PK_OFF_NOTICACAO_DET] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_dadosultimavenda] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_dadosultimavenda] PRIMARY KEY  CLUSTERED 
	(
		[CodigoUltimaVenda]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_finalidadecomprovantes] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_finalidadecomprovantes] PRIMARY KEY  CLUSTERED 
	(
		[CodigoTipoComprovante]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_impressoras] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_impressoras] PRIMARY KEY  CLUSTERED 
	(
		[CodigoImpressora]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_modeloimpressoranaofiscal] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_modeloimpressoranaofiscal] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_publicidade] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_publicidade] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_troca] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_troca] PRIMARY KEY  CLUSTERED 
	(
		[Id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[off_trocaitens] WITH NOCHECK ADD 
	CONSTRAINT [PK_off_trocaitens] PRIMARY KEY  CLUSTERED 
	(
		[idunico]
	)  ON [PRIMARY] 

ALTER TABLE [dbo].[off_trocaitens] ADD 
	CONSTRAINT [FK_off_trocaitens_off_troca] FOREIGN KEY 
	(
		[codigo]
	) REFERENCES [dbo].[off_troca] (
		[Id]
	) ON DELETE CASCADE 
')

EXEC('
CREATE TRIGGER Gatilho_off_finalidadecomprovantes_Versionamento ON [dbo].[off_finalidadecomprovantes] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[off_finalidadecomprovantes]
			
		    SET [dbo].[off_finalidadecomprovantes].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.CodigoTipoComprovante = [dbo].[off_finalidadecomprovantes].[CodigoTipoComprovante]
		  END
')
EXEC('
CREATE TRIGGER Gatilho_off_finalidadecomprovantes_RegistrarExcluido  ON [dbo].[off_finalidadecomprovantes] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''off_finalidadecomprovantes'',''CodigoTipoComprovante'',CodigoTipoComprovante,getdate() from deleted

')
EXEC('
CREATE TRIGGER Gatilho_off_impressoras_Versionamento ON [dbo].[off_impressoras] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[off_impressoras]
			
		    SET [dbo].[off_impressoras].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.CodigoImpressora = [dbo].[off_impressoras].[CodigoImpressora]
		  END
')

EXEC('
CREATE TRIGGER Gatilho_off_impressoras_RegistrarExcluido  ON [dbo].[off_impressoras] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''off_impressoras'',''CodigoImpressora'',CodigoImpressora,getdate() from deleted
')

EXEC('
CREATE TRIGGER Gatilho_off_modeloimpressoranaofiscal_Versionamento ON [dbo].[off_modeloimpressoranaofiscal] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[off_modeloimpressoranaofiscal]
			
		    SET [dbo].[off_modeloimpressoranaofiscal].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id = [dbo].[off_modeloimpressoranaofiscal].[id]
		  END

')

EXEC('
CREATE TRIGGER Gatilho_off_modeloimpressoranaofiscal_RegistrarExcluido  ON [dbo].[off_modeloimpressoranaofiscal] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''off_modeloimpressoranaofiscal'',''id'',id,getdate() from deleted

')

EXEC('
CREATE TRIGGER Gatilho_off_publicidade_Versionamento ON [dbo].[off_publicidade] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[off_publicidade]
			
		    SET [dbo].[off_publicidade].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id = [dbo].[off_publicidade].[id]
		  END
')

EXEC('
CREATE TRIGGER Gatilho_off_publicidade_RegistrarExcluido  ON [dbo].[off_publicidade] 
		FOR DELETE 
		AS
		
		insert into RegistrosExcluidos(Tabela,Chaveprimaria,Valor,DataExclusao)
		select ''off_publicidade'',''id'',id,getdate() from deleted
')



DELETE FROM off_ExcessaoCampos 
exec(  '
BULK INSERT '+ @banco +'..[off_ExcessaoCampos]
   FROM ''' + @caminho + '' + 'off_ExcessaoCampos' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 )

DELETE FROM off_finalidadecomprovantes 
exec(  '
BULK INSERT '+ @banco +'..[off_finalidadecomprovantes]
   FROM ''' + @caminho + '' + 'off_finalidadecomprovantes' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 )

DELETE FROM off_modeloimpressoranaofiscal 
exec(  '
BULK INSERT '+ @banco +'..[off_modeloimpressoranaofiscal]
   FROM ''' + @caminho + '' + 'off_modeloimpressoranaofiscal' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 )

DELETE FROM off_nivelamento 
exec(  '
BULK INSERT '+ @banco +'..[off_nivelamento]
   FROM ''' + @caminho + '' + 'off_nivelamento' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
) 
DELETE FROM off_tabelasincronismo 
exec(  '
BULK INSERT '+ @banco +'..[off_tabelasincronismo]
   FROM ''' + @caminho + '' + 'off_tabelasincronismo' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 
)
DELETE FROM off_tabelasincronismo_indice 
exec(  '
BULK INSERT '+ @banco +'..[off_tabelasincronismo_indice]
   FROM ''' + @caminho + '' + 'off_tabelasincronismo_indice' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 
)

DELETE FROM off_tabelasincronismo_indice_campos 
exec(  '
BULK INSERT '+ @banco +'..[off_tabelasincronismo_indice_campos]
   FROM ''' + @caminho + '' + 'off_tabelasincronismo_indice_campos' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )'
 
)

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='FRACIONADO' and 
	lower(table_name)='ITENSORC')=0 
begin
	alter table ITENSORC add FRACIONADO bit null
end



--- EXCLUIR CAMPOS MSRPL


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='msrepl_tran_version' and 
	lower(table_name)='clientes')=1 
begin
	 
	select @name_default=name from sysobjects where id in (
	SELECT sc.cdefault FROM SYSCOLUMNS  SC
			INNER JOIN SYSOBJECTS SO
				ON SO.ID=SC.ID
		
		WHERE SO.NAME='clientes' AND SC.NAME='msrepl_tran_version'
	)
	exec('ALTER TABLE clientes DROP CONSTRAINT ' + @name_default)

	alter table clientes drop column msrepl_tran_version
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='msrepl_tran_version' and 
	lower(table_name)='CADPRODUTO')=1 
begin
	 
	select @name_default=name from sysobjects where id in (
	SELECT sc.cdefault FROM SYSCOLUMNS  SC
			INNER JOIN SYSOBJECTS SO
				ON SO.ID=SC.ID
		
		WHERE SO.NAME='CADPRODUTO' AND SC.NAME='msrepl_tran_version'
	)
	exec('ALTER TABLE CADPRODUTO DROP CONSTRAINT ' + @name_default)

	alter table CADPRODUTO drop column msrepl_tran_version
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='msrepl_tran_version' and 
	lower(table_name)='itensgradeproduto')=1 
begin

	select @name_default=name from sysobjects where id in (
	SELECT sc.cdefault FROM SYSCOLUMNS  SC
			INNER JOIN SYSOBJECTS SO
				ON SO.ID=SC.ID
		
		WHERE SO.NAME='itensgradeproduto' AND SC.NAME='msrepl_tran_version'
	)
	exec('ALTER TABLE itensgradeproduto DROP CONSTRAINT ' + @name_default)

	alter table itensgradeproduto drop column msrepl_tran_version
end
