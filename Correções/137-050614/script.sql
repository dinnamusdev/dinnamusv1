-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-137-050614'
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
		where lower(column_name)='prevenda' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add prevenda varchar(50) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='prevenda_concomitante' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add prevenda_concomitante bit null
	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-136-190514'

