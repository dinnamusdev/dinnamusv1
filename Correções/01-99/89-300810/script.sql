	-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-88-300810'

set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION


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
		   (@pk,@codusuario,'Alteração do Saldo inicial de abertura',@loja +'.3.63','N','AltSaldoAbCX')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Bloquear edição nota op. caixa','3.62','BloqEdicaoNota')



	commit	

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end



--DELETE FROM BLV_DTI WHERE ID=62


--DELETE ACESSOUSUARIO WHERE CODUSUARIO=12

--SELECT * FROM USUARIO WHERE CODUSUARIO=12

select * from modulosdisponiveis order by dbo.formataclassificacaoconta(nivel)