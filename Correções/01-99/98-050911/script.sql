-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-98-050911.11'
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

	if not exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[BI_Template]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
	 begin
	
	CREATE TABLE [BI_Template] (
	[ID] [int] NOT NULL ,
	[NomeTemplate] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[QueryPrincipal] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposGroupBy] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposExcluidos] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposSumarizados] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[SumarizarAutomaticamente] [bit] NULL ,
	[QueryTotalizadoraOpcional] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	[Filtros] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL 
	) ON [PRIMARY]
 	end
	
	
	delete from [dbo].[BI_Template]
	
	print 'importando registros da tabela BI_Template' 
	
	declare @banco varchar(100)
	declare @caminho varchar(1000)
	set @caminho ='f:\DinnamuS\Correções\01-99\98-050911\'
	set @banco = 'PRINCIPAL'
	
	exec(  '
	BULK INSERT '+ @banco +'..[BI_Template]
	   FROM ''' + @caminho + 'Dado_BI_Template_2.txt''
	   WITH
	     (
	        FIELDTERMINATOR = '';'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')

	
	declare @pk int
	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	while @@fetch_status=0
	begin
		exec novocodigotabela 'acessousuario', @pk OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='BIDinnamuS')=0
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'BI DinnamuS',@loja +'.3.72','N','BIDinnamuS')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='BIDinnamuS')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('BI DinnamuS','3.72','BIDinnamuS')

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-98-050911'






