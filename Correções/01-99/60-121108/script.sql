-- Obs Executar o script2 para concluir a atualização

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-121108.1'
set @cUsuarioExecutor='Fernando'


delete from blv_dti where idScriptAtualizacao='1.1-DTI-121108.1'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	alter table Apagar add CentroDeCusto int null

	CREATE TABLE [apagar_CentroDeCusto] (
		[Codigo] [int] IDENTITY (1, 1) NOT NULL ,
		[Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Loja] [int] NULL ,
		CONSTRAINT [PK_Apagar_CentroDeCusto] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]


	ALTER TABLE [dbo].[apagar] ADD 
		CONSTRAINT [FK_apagar_apagar_CentroDeCusto] FOREIGN KEY 
		(
			[CentroDeCusto]
		) REFERENCES [dbo].[apagar_CentroDeCusto] (
			[Codigo]
		)
	

	CREATE TABLE [apagar_CentroDeCusto_permissao] (
		[Codigo] [int] IDENTITY (1, 1) NOT NULL ,
		[CodigoCentroDeCusto] [int] NULL ,
		[CodigoUsuario] [int] NULL ,
		CONSTRAINT [PK_apagar_centrodecusto_permissao] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]


	CREATE TABLE [apagar_situacao] (
		[Id] [int] IDENTITY (1, 1) NOT NULL ,
		[CodigoDuplicata] [bigint] NULL ,
		[Data] [smalldatetime] NULL ,
		[SituacaoDuplicata] [int] NULL ,
		[Obs] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_apagar_situacao] PRIMARY KEY  CLUSTERED 
		(
			[Id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]

	
	CREATE TABLE [Apagar_tb_situacao] (
		[Codigo] [int] IDENTITY (1, 1) NOT NULL ,
		[Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_Apagar_tb_situacao] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]



	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	while @@fetch_status=0
	begin
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='apagar_CentroDeCusto')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Centro de Custos Apagar',@loja +'.3.46','N','apagar_CentroDeCusto')


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='apagar_ControlePermissao')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Centro de Custos Apagar - Permissão de Acesso',@loja +'.3.47','N','apagar_ControlePermissao')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='apagar_CentroDeCusto')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Centro de Custos Apagar','3.46','apagar_CentroDeCusto')


	if (select count(*) from modulosdisponiveis where  opcaomenu='apagar_ControlePermissao')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Centro de Custos Apagar - Permissão de Acesso','3.47','apagar_ControlePermissao')


	 


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-120308.1'

