

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-290907.1'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	BEGIN TRANSACTION
	
	--------------------------------------------------------------------
	--  ( INCLUSAO PERFIL DE ACESSO E MODIFICAÇÃO DE PERFIL EXISTENTE) 
	--------------------------------------------------------------------
	
	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	
	while @@fetch_status=0
	begin
		PRINT 'usuario ' + cast(@codusuario as varchar)
		print 'loja'  + cast(@loja as varchar)

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='TrocaNormal')=0
  		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Realizar troca de produto sem defeito',@loja +'.3.31','N','TrocaNormal')


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='TrocaDefeito')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Realizar troca de produto defeituoso',@loja +'.3.32','N','TrocaDefeito')

		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	

	if (select count(*) from modulosdisponiveis where  opcaomenu='TrocaNormal')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Realizar troca de produto sem defeito','3.31','TrocaNormal')

	if (select count(*) from modulosdisponiveis where  opcaomenu='TrocaDefeito')=0 
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Realizar troca de produto defeituoso','3.32','TrocaDefeito')


	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)


	alter table itensdevolvidos add CodigoUsuarioAutorizouTroca int null

	COMMIT TRAN

	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end









