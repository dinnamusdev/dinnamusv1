BEGIN TRANSACTION

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-180706'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	--alter table dadosinvent add filial int null
	
	--alter table dadosmoviestoque add codigoinventario bigint null
	
	----------------------------------
	--  ( INCLUSAO PERFIL DE ACESSO ) -
	----------------------------------
	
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
		   (@pk,@codusuario,'Excluir Inventario com itens digitados',@loja +'.2.20','N','ExcluirInvDigitado')


		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@pk,@codusuario,'Inventario - Atualizar estoque ',@loja +'.2.21','N','InventarioAtualizarEstoque')


		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@pk,@codusuario,'Liberar desconto na baixa de duplicatas ',@loja +'.3.30','N','LiberarDescontoCrediario')




		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Excluir Inventario com itens digitados','2.20','ExcluirInvDigitado')
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Inventario - Atualizar estoque ','2.21','InventarioAtualizarEstoque')
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Liberar desconto na baixa de duplicatas','3.30','LiberarDescontoCrediario')


	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


COMMIT TRAN
GO


--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'