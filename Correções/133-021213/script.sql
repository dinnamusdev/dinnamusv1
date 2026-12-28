-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-133-021213'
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(column_name)='tef_pasta_req' and lower(table_name)='lojas')=0 
	begin
	  	alter table lojas add tef_pasta_req varchar(100)
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(column_name)='tef_pasta_resp' and lower(table_name)='lojas')=0 
	begin
	  	alter table lojas add tef_pasta_resp varchar(100)
	end


	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 