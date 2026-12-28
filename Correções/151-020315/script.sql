-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-151-020315'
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

	if(select count(*) from off_ExcessaoCampos where NomeTabela='dadosorc' and nomecampo='hora')=0
	begin

	INSERT INTO off_ExcessaoCampos
                      (id, NomeTabela, NomeCampo, TipoCampoOFF)
		       VALUES     (93,'dadosorc','hora','timestamp')
			
	end

	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='ecf_ativo' and 
		lower(table_name)='caixas')=0 
	begin
		alter table caixas add ecf_ativo bit null
	end


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 