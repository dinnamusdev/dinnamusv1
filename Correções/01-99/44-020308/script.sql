

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-020308.1'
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
	

	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='lojas' and sc.name='SolicitarSenhaVendedor_Telas_Vendas')=0

		alter table lojas add SolicitarSenhaVendedor_Telas_Vendas bit null

	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='vendedor' and sc.name='SolicitarSenhaVendedor')=0

		alter table vendedor add SolicitarSenhaVendedor bit null


	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	while @@fetch_status=0
	begin
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='AutVendaVendedor')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Autorizar venda para qualquer vendedor',@loja +'.3.37','N','AutVendaVendedor')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='AutVendaVendedor')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Autorizar venda para qualquer vendedor','3.37','AutVendaVendedor')


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- Executa isso 
--delete from blv_dti where idScriptAtualizacao='1.1-DTI-020308.1'