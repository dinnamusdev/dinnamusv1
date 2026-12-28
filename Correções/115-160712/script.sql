-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-115-160712'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='codigorevenda')=0 
	begin
	  alter table dadosorc add codigorevenda int null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='codigoprocessamento')=0 
	begin
	  alter table dadosorc add codigoprocessamento int null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosmoviestoque' and lower(column_name)='codigorevendedor')=0 
	begin
	  alter table dadosmoviestoque add codigorevendedor int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosmoviestoque' and lower(column_name)='codigo_processamento_revenda')=0 
	begin
	alter table dadosmoviestoque add codigo_processamento_revenda int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensmovestoque' and lower(column_name)='codigorevenda')=0 
	begin
	  alter table itensmovestoque add codigorevenda int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='situacao_def_consig')=0 
	begin
	  alter table itensorc add situacao_def_consig varchar(50) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='codigo_recebimento_revenda')=0 
	begin
	  alter table itensorc add codigo_recebimento_revenda int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='codigo_recebimento_revenda')=0 
	begin
	  alter table itensorc add codigo_processamento_revenda int null  
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='codigorevenda')=0 
	begin
	  alter table itensorc add codigorevenda int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='codigoprocessamento')=0 
	begin
  	  alter table itensorc add codigoprocessamento int null
	end
	  
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='vendedor' and lower(column_name)='saldorevenda')=0 
	begin
	  alter table vendedor add saldorevenda float null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.TABLES where lower(table_name)='Revenda_Processamento')=0 
	BEGIN
		CREATE TABLE [Revenda_Processamento] (
			[CodigoProcessamento] [int] NOT NULL ,
			[DataProcessamento] [datetime] NULL ,
			[CodigoRevendedor] [int] NULL ,
			[QtDevolvidos] [float] NULL ,
			[QtVendidos] [float] NULL ,
			[CodigoRecebimento] [int] NULL ,
			[CodigoVendedor] [int] NULL ,
			[Comissao] [float] NULL ,
			[prestouconta] [money] NULL ,
			CONSTRAINT [PK_Revenda_Processamento] PRIMARY KEY  CLUSTERED 
			(
				[CodigoProcessamento]
			)  ON [PRIMARY] 
		) ON [PRIMARY]

	END
	
	if(select count(*) from INFORMATION_SCHEMA.TABLES where lower(table_name)='Revenda_Processamento_itens')=0 
	begin	
	CREATE TABLE [Revenda_Processamento_Itens] (
		[id] [int] NOT NULL ,
		[CodigoProcessamento] [int] NULL ,
		[Seq] [int] NULL ,
		[Codprod] [int] NULL ,
		[Referencia] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[Descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Codigo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[Quantidade] [money] NULL ,
		[Preco] [money] NULL ,
		[Desconto] [money] NULL ,
		[Total] [money] NULL ,
		[Status] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
		[CodigoRevenda] [int] NULL ,
		[ChaveUnicaItemRevendedor] [int] NULL ,
		CONSTRAINT [PK_Revenda_Processamento_Itens] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_Revenda_Processamento_Itens_Revenda_Processamento] FOREIGN KEY 
		(
			[CodigoProcessamento]
		) REFERENCES [Revenda_Processamento] (
			[CodigoProcessamento]
		) ON DELETE CASCADE  ON UPDATE CASCADE 
	) ON [PRIMARY]

	end

	if(select count(*) from INFORMATION_SCHEMA.TABLES where lower(table_name)='revendedor')=0 
	begin	

	CREATE TABLE [revendedor] (
		[CHAVEUNICA] [int] NOT NULL ,
		[codigo] [nvarchar] (50) COLLATE Latin1_General_CI_AS NOT NULL ,
		[nome] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[comissao] [money] NULL ,
		[bloqueia] [bit] NULL ,
		[motivo] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[LOJA] [int] NULL ,
		[Senha] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[SolicitarSenhaVendedor] [bit] NULL ,
		[Endereco] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
		[Cidade] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Bairro] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Estado] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
		[CEP] [varchar] (12) COLLATE Latin1_General_CI_AS NULL ,
		[Telefone] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
		[RG] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[CPF] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[CTPS] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[DATA_ADMISSAO] [datetime] NULL ,
		[DATA_NASCIMENTO] [datetime] NULL ,
		[SEXO] [varchar] (1) COLLATE Latin1_General_CI_AS NULL ,
		[PSEUDONIMO] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[ultimamodificacao] [datetime] NULL ,
		[saldorevenda] [float] NULL ,
		[prestouconta] [float] NULL ,
		CONSTRAINT [PK_revendedor] PRIMARY KEY  CLUSTERED 
		(
			[CHAVEUNICA]
		)  ON [PRIMARY] 
	) ON [PRIMARY]

	end






	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--'delete from blv_dti where idScriptAtualizacao='1.1-DTI-115-160712'





 
-- select  * from itensmovestoque