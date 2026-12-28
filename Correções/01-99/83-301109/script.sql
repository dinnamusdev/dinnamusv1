-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-301109.1'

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

	-- 0 - Normal ( Saida Origem /Entrada Destino de Estoque + Cadastro + Preços )
	-- 1 - Saida ( Entrada Destino + Cadastro + Preços )
	-- 2 - Somente Cadastro e preços
 
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadostransf' and lower(column_name)='tipotransf')=0 
	  alter table dadostransf add tipotransf int null
	
	
	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

