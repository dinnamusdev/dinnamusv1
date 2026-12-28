-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-011009.1'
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
	



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='faturada')=0 
	  alter table dadosorc add faturada bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='marcarfaturada')=0 
	  alter table dadosorc add marcarfaturada bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='melhordiavenc')=0 
	  alter table clientes add melhordiavenc int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='codigodocfaturado')=0 
	  alter table dadosorc add codigodocfaturado int null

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
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='DescontoFat')=0
		begin
		    exec novocodigotabela 'acessousuario', @pk OUTPUT	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Faturamento - Liberar Desconto',@loja +'.3.51','N','DescontoFat')
		end

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='FazerFaturamento')=0
		begin
		    exec novocodigotabela 'acessousuario', @pk OUTPUT	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Faturamento - Processar faturamento de Notas',@loja +'.3.52','N','FazerFaturamento')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='ExtornarFaturamento')=0
		begin
		    exec novocodigotabela 'acessousuario', @pk OUTPUT		
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Faturamento - Extornar faturamento de Notas',@loja +'.3.53','N','ExtornarFaturamento')
		end



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='DescontoFat')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Faturamento - Liberar Desconto','3.50','DescontoFat')

	if (select count(*) from modulosdisponiveis where  opcaomenu='FazerFaturamento')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Faturamento - Processar faturamento de Notas','3.51','FazerFaturamento')

	if (select count(*) from modulosdisponiveis where  opcaomenu='ExtornarFaturamento')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Faturamento - Extornar faturamento de Notas','3.52','ExtornarFaturamento')


	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end





