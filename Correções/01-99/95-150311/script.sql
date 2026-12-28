	-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-95-150311.1'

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
  

	declare @pk int
	declare @codusuario int, @loja varchar(1)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario, LEFT(nivel, 1) AS Loja
	FROM         AcessoUsuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	
	while @@fetch_status=0
	begin
			
		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		   (@pk,@codusuario,'CANCELAR ENCOMENDA ITEM',@loja +'.3.66','N','AbrirGaveta')

		 

		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Check-Out Abrir-Gaveta','3.66','AbrirGaveta')


	commit		

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end


