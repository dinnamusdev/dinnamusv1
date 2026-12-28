	-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-121110.1'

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
 
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='ativarencomenda')=0 
	  alter table lojas add ativarencomenda bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='situacaoencomenda')=0 	
	  alter table itensorc add situacaoencomenda VARCHAR(20) null	  

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='dadosencomenda')=0 
 	  alter table itensorc add dadosencomenda varchar(1000) null	

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='previsaoentrega')=0   
	  alter table itensorc add previsaoentrega smalldatetime null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='dataconclusaoservico')=0   
	  alter table itensorc add dataconclusaoservico smalldatetime null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='dataentrega')=0   
	  alter table itensorc add dataentrega smalldatetime null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='obsconclusao')=0   
	  alter table itensorc add obsconclusao varchar(1000) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='obsentrega')=0   
	  alter table itensorc add obsentrega varchar(1000) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='em_execucao_encomenda')=0   
	  alter table itensorc add em_execucao_encomenda bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='data_inicio_execucao')=0   
	  alter table itensorc add data_inicio_execucao smalldatetime null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='encomenda_encerrada')=0   
	  alter table itensorc add encomenda_encerrada bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='encomenda_dataencerrada')=0   
	  alter table itensorc add encomenda_dataencerrada smalldatetime null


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
		   (@pk,@codusuario,'CANCELAR ENCOMENDA ITEM',@loja +'.3.64','N','CANCENCOITEM')

		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		   (@pk,@codusuario,'CONCLUIR ENCOMENDA ITEM',@loja +'.3.65','N','CONCENCOITEM')

		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		   (@pk,@codusuario,'ENTREGAR ENCOMENDA ITEM',@loja +'.3.66','N','ENTRENCOITEM')

		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		   (@pk,@codusuario,'ENCERRAR ENCOMENDA ',@loja +'.3.67','N','ENCERRAENCOM')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CANCELAR ENCOMENDA ITEM','3.64','CANCENCOITEM')
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CONCLUIR ENCOMENDA ITEM','3.65','CONCENCOITEM')
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('ENTREGAR ENCOMENDA ITEM','3.66','ENTRENCOITEM')
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('ENCERRAR ENCOMENDA ','3.67','ENCERRAENCOM')


	commit		

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end


	  alter table itensorc DROP COLUMN  situacaoencomenda 