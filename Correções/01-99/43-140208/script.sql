

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-140208.1'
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
	


	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
		while @@fetch_status=0
	begin
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='MudarPrIndiVenda')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Trocar tabela de preço/item-Vendido',@loja +'.3.35','N','MudarPrIndiVenda')


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='MudarPrNotaVenda')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Trocar tabela de preço/nota-Vendida',@loja +'.3.36','N','MudarPrNotaVenda')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='MudarPrIndiVenda')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Trocar tabela de preço/item-Vendido','3.35','MudarPrIndiVenda')

	if (select count(*) from modulosdisponiveis where  opcaomenu='MudarPrNotaVenda')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Trocar tabela de preço/nota-Vendida','3.36','MudarPrNotaVenda')


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end










--delete from blv_dti where idScriptAtualizacao='1.1-DTI-140208.1'