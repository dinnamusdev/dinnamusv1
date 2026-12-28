-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-105-220212'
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

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='usarbuscafinalidade')=0 
	begin
	  alter table lojas  add usarbuscafinalidade bit null
	  --update lojas set forcapulodadescricao='descp'
	end



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='finalidade')=0 
	begin
	  alter table cadproduto  add finalidade varchar(500) null
	  --update lojas set forcapulodadescricao='descp'
	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-98-050911'






