-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-146-310105'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='naosinc' and 
		lower(table_name)='dadosorc')=0 
	begin
		alter table dadosorc add naosinc bit null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='naosinc' and 
		lower(table_name)='itensorc')=0 
	begin
		alter table itensorc add naosinc bit null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='naosinc' and 
		lower(table_name)='pagtoorc')=0 
	begin
		alter table pagtoorc add naosinc bit null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='naosinc' and 
		lower(table_name)='parcorc')=0 
	begin
		alter table parcorc add naosinc bit null
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='mesclagem_nota' and 
		lower(table_name)='dadosorc')=0 
	begin
		alter table dadosorc add mesclagem_nota bigint null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='mesclagem_seq' and 
		lower(table_name)='dadosorc')=0 
	begin
		alter table dadosorc add mesclagem_seq varchar(20) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='codvendedor' and 
		lower(table_name)='itensorc')=0 
	begin
		alter table itensorc add codvendedor int null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='sequenciaoriginal' and 
		lower(table_name)='itensorc')=0 
	begin
		alter table itensorc add sequenciaoriginal varchar(20) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='codigooriginal' and 
		lower(table_name)='itensorc')=0 
	begin
		alter table itensorc add codigooriginal bigint null
	end



	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 