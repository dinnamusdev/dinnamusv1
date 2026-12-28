-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-122-07122013'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	exec('
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)=''lojas'' and lower(column_name)=''Transmissor'')=0 
	begin
	  alter table lojas add Transmissor bit null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)=''lojas'' and lower(column_name)=''transferencia_pasta_padrao'')=0 
	begin
	  alter table lojas add transferencia_pasta_padrao varchar(200) null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)=''dadostransf'' and lower(column_name)=''tabelapreco'')=0 
	begin
	  alter table dadostransf add tabelapreco varchar(50) null	 
	end


CREATE TABLE [Transmissor_Enviar_Arquivo_CFG] (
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
	CONSTRAINT [PK_Enviar_Arquivo_CFG] PRIMARY KEY  CLUSTERED 
	(
		[Loja]
	)  ON [PRIMARY] 
) ON [PRIMARY]



CREATE TABLE [Transmissor_Enviar_Arquivo_CFG_EmailLojas] (
	[LojaAtual] [int] NOT NULL ,
	[Loja] [int] NOT NULL ,
	[EmailPrincipal] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[EmailSecundario] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]



CREATE TABLE [Transmissor_Enviar_Arquivos] (
	[id] [int] NOT NULL ,
	[Data] [smalldatetime] NULL ,
	[NomeModulo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[IDRegistro] [bigint] NULL ,
	[Arquivo] [image] NULL ,
	[NomeArquivo] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Ordem] [int] NULL ,
	[Loja] [int] NULL ,
	CONSTRAINT [PK_dadostransf_arquivo] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]



CREATE TABLE [Transmissor_Enviar_Arquivos_Transmitir] (
	[id] [int] NOT NULL ,
	[IdArquivo] [int] NULL ,
	[DataHoraEnviar] [smalldatetime] NULL ,
	[LojaDestino] [int] NULL ,
	[Email] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_Multi_Lojas_Transmitidos] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_Enviar_Arquivos_Transmitir_Enviar_Arquivos] FOREIGN KEY 
	(
		[IdArquivo]
	) REFERENCES [Transmissor_Enviar_Arquivos] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]



CREATE TABLE [Transmissor_Enviar_Arquivos_Transmitir_Log] (
	[id] [int] NOT NULL ,
	[id_Arquivo_transmitido] [int] NULL ,
	[Enviado] [bit] NULL ,
	[DataHoraTransmissao] [smalldatetime] NULL ,
	[DataHoraRecepcao] [smalldatetime] NULL ,
	[DataHoraConfirmacao] [smalldatetime] NULL ,
	[Mensagem] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_MultiLoja_Arquivos_Transmitir_Log] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_Enviar_Arquivos_Transmitir_Log_Enviar_Arquivos_Transmitir] FOREIGN KEY 
	(
		[id_Arquivo_transmitido]
	) REFERENCES [Transmissor_Enviar_Arquivos_Transmitir] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]



CREATE TABLE [Transmissor_Receber_Arquivos] (
	[ID] [int] NOT NULL ,
	[NomeModulo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[IDRegistro] [int] NULL ,
	[DataHoraChegada] [datetime] NULL ,
	[DataHoraEnvio] [datetime] NULL ,
	[NomeArquivo] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[Arquivo] [image] NULL ,
	[LojaOrigem] [int] NULL ,
	[LojaDestino] [int] NULL ,
	[Status] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_Receber_Arquivo] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]



CREATE TABLE [Transmissor_ServidoresPOP] (
	[id] [int] NOT NULL ,
	[DescricaoServidor] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Servidor] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Porta] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[SSL] [bit] NULL ,
	CONSTRAINT [PK_Transmissor_ServidoresPOP] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]



CREATE TABLE [Transmissor_ServidoresSMTP] (
	[id] [int] NOT NULL ,
	[DescricaoServidor] [varchar] (100) COLLATE Latin1_General_CI_AS NOT NULL ,
	[Servidor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Porta] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[SSL] [bit] NULL ,
	[Autenticar] [bit] NULL ,
	CONSTRAINT [PK_Transmissor_ServidoresSMTP] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]



CREATE TABLE [Transmissor_SolicitacaoEnvioMovimento] (
	[id] [int] NOT NULL ,
	[Loja] [int] NULL ,
	[DataHoraSolicitacao] [smalldatetime] NULL ,
	[OperadorSolicitou] [int] NULL ,
	[LojasDestino] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Status] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[DataHoraEnvio] [smalldatetime] NULL ,
	[OBS] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_Transmissor_SolicitacaoEnvioMovimento] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]	
')
EXEC('INSERT INTO Transmissor_ServidoresPOP
                      (id, DescricaoServidor, Servidor, Porta, SSL)
	VALUES     (1,''Yahoo'',''pop.mail.yahoo.com'',995,1)
	
	INSERT INTO Transmissor_ServidoresPOP
                      (id, DescricaoServidor, Servidor, Porta, SSL)
	VALUES     (2,''IG'',''pop.ig.com.br'',995,1)

	INSERT INTO Transmissor_ServidoresPOP
                      (id, DescricaoServidor, Servidor, Porta, SSL)
	VALUES     (3,''HotMail'',''pop3.live.com'',995,1)


	INSERT INTO Transmissor_ServidoresSMTP
                      (id, DescricaoServidor, Servidor, Porta, SSL, Autenticar)
	VALUES     (1,''Yahoo'',''smtp.mail.yahoo.com.br'',25,1,0)

	INSERT INTO Transmissor_ServidoresSMTP
                      (id, DescricaoServidor, Servidor, Porta, SSL, Autenticar)
	VALUES     (2,''IG'',''smtp.ig.com.br'',25,1,1)


	INSERT INTO Transmissor_ServidoresSMTP
                      (id, DescricaoServidor, Servidor, Porta, SSL, Autenticar)
	VALUES     (3,''smtp.live.com'',''Hotmail'',25,1,1)

	update lojas set transferencia_pasta_padrao =''.\TRX-FILES''
')
	

	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-122-07122012'

--select * from syscolumns

