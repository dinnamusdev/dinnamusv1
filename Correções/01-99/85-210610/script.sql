	-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-210610.1'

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
 
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='linha')=0 
	  alter table cadproduto add linha int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='colecao')=0 
	  alter table cadproduto add colecao int null
	

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='linha') =0
	BEGIN
	EXEC ('
	CREATE TABLE [linha] (
		[Codigo] [int] NOT NULL ,
		[Descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Loja] [int] NULL ,
		CONSTRAINT [PK_linha] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]')
	END

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='colecao') =0
	BEGIN
	EXEC ('
	CREATE TABLE [colecao] (
		[Codigo] [int] NOT NULL ,
		[Descricao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[loja] [int] NULL ,
		CONSTRAINT [PK_colecao] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]')
	END


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto_colecao') =0
	BEGIN
	
	EXEC('CREATE TABLE [cadproduto_colecao] (
		[id] [int] NOT NULL ,
		[Colecao] [int] NULL ,
		[CP_Chaveunica] [int] NULL ,
		CONSTRAINT [PK_cadproduto_colecao] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_cadproduto_colecao_cadproduto] FOREIGN KEY 
		(
			[CP_Chaveunica]
		) REFERENCES [cadproduto] (
			[chaveunica]
		) ON DELETE CASCADE  ON UPDATE CASCADE 
	) ON [PRIMARY]')

	END

	commit	

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end


