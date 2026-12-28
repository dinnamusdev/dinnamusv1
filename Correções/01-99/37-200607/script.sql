BEGIN TRANSACTION

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-200607'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	
	--------------------------------------------------------------------
	--  ( INCLUSAO PERFIL DE ACESSO E MODIFICAÇÃO DE PERFIL EXISTENTE) 
	--------------------------------------------------------------------
---	alter table lojas add ReservaDeCotacaoAutomatica bit null

---	alter table lojas add arredondamento_desc int null
---	update lojas set arredondamento_desc =2 

	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	DECLARE @PKACESSO INT

	while @@fetch_status=0
	begin
		PRINT 'usuario ' + cast(@codusuario as varchar)
		print 'loja'  + cast(@loja as varchar)

		exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Reduzirdesconto')=0
  		    insert into acessousuario (CHAVEUNICA,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@PKACESSO , @codusuario,'Reduzir o desconto do item',@loja +'.3.26','N','Reduzirdesconto')

		exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='ExcluirCotacao')=0
		    insert into acessousuario (CHAVEUNICA,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@PKACESSO ,@codusuario,'Excluir cotação',@loja +'.3.27','N','ExcluirCotacao')

		exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='ManterCotacaoReverva')=0
		    insert into acessousuario (CHAVEUNICA,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@PKACESSO , @codusuario,'Manter cotação na reserva',@loja +'.3.28','N','ManterCotacaoReverva')

		exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='PermitirBuscaPorNome')=0
		    insert into acessousuario (CHAVEUNICA,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@PKACESSO , @codusuario,'Permitir busca por Nome - Mod. Venda',@loja +'.3.29','N','PermitirBuscaPorNome')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	update modulosdisponiveis set descricao='Aumentar o desconto do item' where opcaomenu='LiberarDesconto'
	update acessousuario set descricao='Aumentar o desconto do item' where nomeopcao='LiberarDesconto'

	if (select count(*) from modulosdisponiveis where  opcaomenu='Reduzirdesconto')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Reduzir o desconto do item','3.26','Reduzirdesconto')

	if (select count(*) from modulosdisponiveis where  opcaomenu='ExcluirCotacao')=0 
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Excluir cotação','3.27','ExcluirCotacao')

	if (select count(*) from modulosdisponiveis where opcaomenu='ManterCotacaoReverva')=0 
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Manter cotação na reserva','3.28','ManterCotacaoReverva')

	if (select count(*) from modulosdisponiveis where opcaomenu='PermitirBuscaPorNome')=0 
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Permitir busca por Nome - Mod. Venda','3.29','PermitirBuscaPorNome')



	alter table lojas add HorasEmReserva int  null

	alter table dadosorc add CodigoGerenteManteveReserva int  null

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


COMMIT TRAN






