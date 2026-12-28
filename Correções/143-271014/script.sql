-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-143-271014'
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
		where lower(column_name)='descontoperc' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add descontoperc float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='acrescimo_avulso_perc' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add acrescimo_avulso_perc float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='acrescimo_avulso_vlr' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add acrescimo_avulso_vlr float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='acrescimo_pagto_vlr' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add acrescimo_pagto_vlr float null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='vendedor' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add vendedor varchar(20) null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='descontoprevenda' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add descontoprevenda float null
	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 