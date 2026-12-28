-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-101-281211'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='tiposdepagamentos' and lower(column_name)='acrescimo')=0 
	  alter table tiposdepagamentos  add acrescimo money null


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
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='CHKAcres')=0
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Modificar Acrescimo no Checkout',@loja +'.3.73','N','CHKAcres')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='CHKAcres')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Modificar Acrescimo no Checkout','3.73','CHKAcres')



	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-98-050911'






