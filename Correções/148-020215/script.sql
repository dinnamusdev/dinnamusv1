-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-148-020215'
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
		where lower(table_name)='off_dadosultimavenda_prevenda' )=0 
	begin
		exec('
			CREATE TABLE [off_dadosultimavenda_prevenda] (
				[ID] [int] NOT NULL ,
				[CodigoUltimaVenda] [int] NOT NULL ,
				[CODIGOVENDAONLINE] [bigint] NULL ,
				[CODIGOCOTACAO] [bigint] NULL ,
				[CODIGOORCAMENTO] [int] NULL 	
			) ON [PRIMARY]
		')
		
	end

	if(select count(*) from off_tabelasincronismo where NomeTabela='off_dadosultimavenda_prevenda')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (63, 'off_dadosultimavenda_prevenda', 'ID', 'CodigoUltimaVenda', 'off_dadosultimavenda', 'CodigoUltimaVenda', null, null, null,null) 
	end

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 