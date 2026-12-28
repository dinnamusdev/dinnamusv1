-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-142-300914'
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

	if(select count(*) from INFORMATION_SCHEMA.TABLES 
		where lower(table_name)='off_tabelasincronismo' )>0 
	begin
		if(select count(*) from off_tabelasincronismo where NomeTabela='chequesorcamento')=0
		begin
			INSERT INTO off_tabelasincronismo
			(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
			VALUES     (62, 'chequesorcamento', 'chaveid', null, null, null, null, null, 1,null) 
		end
		
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='idcliente' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add idcliente varchar(30) null
	end


	/*
	*********   ATENÇÃO  **********
	================================
	AJUSTE MANUAL DAS TABELAS ABAIXO
	================================
	CHEQUES 
    		   (TAMANHO)
		ORC(10) -> ORC(50)
	CHEQUESORCAMENTO 	
		   (TAMANHO)
		ORC(10) -> ORC(50)
	
	*/

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 