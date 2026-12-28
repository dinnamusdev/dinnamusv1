-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-159-200515'
set @cUsuarioExecutor='Fernando'

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_Enviar_Arquivos_Transmitir_Enviar_Arquivos]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir] DROP CONSTRAINT FK_Enviar_Arquivos_Transmitir_Enviar_Arquivos


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[FK_Enviar_Arquivos_Transmitir_Log_Enviar_Arquivos_Transmitir]') and OBJECTPROPERTY(id, N'IsForeignKey') = 1)
ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log] DROP CONSTRAINT FK_Enviar_Arquivos_Transmitir_Log_Enviar_Arquivos_Transmitir


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Enviar_Arquivo_CFG]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Enviar_Arquivo_CFG]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Enviar_Arquivo_CFG_EmailLojas]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Enviar_Arquivo_CFG_EmailLojas]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Enviar_Arquivos]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Enviar_Arquivos]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Enviar_Arquivos_Transmitir]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Enviar_Arquivos_Transmitir]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_Receber_Arquivos]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_Receber_Arquivos]


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Transmissor_SolicitacaoEnvioMovimento]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Transmissor_SolicitacaoEnvioMovimento]


CREATE TABLE [dbo].[Transmissor_Enviar_Arquivo_CFG] (
	[Loja] [int] NOT NULL ,
	[Smtp_Servidor] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Smtp_Porta] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Smtp_Usuario] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Smtp_Senha] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Smtp_Autenticar] [bit] NULL ,
	[Smtp_SSL] [bit] NULL ,
	[Smtp_OK] [bit] NULL ,
	[Pop_Servidor] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Pop_Porta] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Pop_Usuario] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Pop_Senha] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Pop_SSL] [bit] NULL ,
	[Pop_OK] [bit] NULL ,
	[chave_de_autenticacao] [varchar] (10) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_Enviar_Arquivo_CFG_EmailLojas] (
	[LojaAtual] [int] NOT NULL ,
	[Loja] [int] NOT NULL ,
	[EmailPrincipal] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[EmailSecundario] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_Enviar_Arquivos] (
	[id] [int] NOT NULL ,
	[Data] [smalldatetime] NULL ,
	[NomeModulo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[IDRegistro] [bigint] NULL ,
	[Arquivo] [image] NULL ,
	[NomeArquivo] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Ordem] [int] NULL ,
	[Loja] [int] NULL 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir] (
	[id] [int] NOT NULL ,
	[IdArquivo] [int] NULL ,
	[DataHoraEnviar] [smalldatetime] NULL ,
	[LojaDestino] [int] NULL ,
	[Email] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log] (
	[id] [int] NOT NULL ,
	[id_Arquivo_transmitido] [int] NULL ,
	[Enviado] [bit] NULL ,
	[DataHoraTransmissao] [smalldatetime] NULL ,
	[DataHoraRecepcao] [smalldatetime] NULL ,
	[DataHoraConfirmacao] [smalldatetime] NULL ,
	[Mensagem] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_Receber_Arquivos] (
	[ID] [int] NOT NULL ,
	[NomeModulo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[IDRegistro] [int] NULL ,
	[DataHoraChegada] [datetime] NULL ,
	[DataHoraEnvio] [datetime] NULL ,
	[NomeArquivo] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[Arquivo] [image] NULL ,
	[LojaOrigem] [int] NULL ,
	[LojaDestino] [int] NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]


CREATE TABLE [dbo].[Transmissor_SolicitacaoEnvioMovimento] (
	[id] [int] NOT NULL ,
	[Loja] [int] NULL ,
	[DataHoraSolicitacao] [smalldatetime] NULL ,
	[OperadorSolicitou] [int] NULL ,
	[LojasDestino] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[DataHoraEnvio] [smalldatetime] NULL ,
	[OBS] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivo_CFG] ADD 
	CONSTRAINT [PK_Enviar_Arquivo_CFG] PRIMARY KEY  CLUSTERED 
	(
		[Loja]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos] ADD 
	CONSTRAINT [PK_dadostransf_arquivo] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir] ADD 
	CONSTRAINT [PK_Multi_Lojas_Transmitidos] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log] ADD 
	CONSTRAINT [PK_MultiLoja_Arquivos_Transmitir_Log] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_Receber_Arquivos] ADD 
	CONSTRAINT [PK_Receber_Arquivo] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_SolicitacaoEnvioMovimento] ADD 
	CONSTRAINT [PK_Transmissor_SolicitacaoEnvioMovimento] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir] ADD 
	CONSTRAINT [FK_Enviar_Arquivos_Transmitir_Enviar_Arquivos] FOREIGN KEY 
	(
		[IdArquivo]
	) REFERENCES [dbo].[Transmissor_Enviar_Arquivos] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 


ALTER TABLE [dbo].[Transmissor_Enviar_Arquivos_Transmitir_Log] ADD 
	CONSTRAINT [FK_Enviar_Arquivos_Transmitir_Log_Enviar_Arquivos_Transmitir] FOREIGN KEY 
	(
		[id_Arquivo_transmitido]
	) REFERENCES [dbo].[Transmissor_Enviar_Arquivos_Transmitir] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 


