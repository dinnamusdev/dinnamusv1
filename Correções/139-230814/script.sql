-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-139-230841'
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where column_name ='ultimamodificacao' and lower(table_name)='licenca_aplicacao')=0 
	begin
		alter table licenca_aplicacao ADD [ultimamodificacao] [datetime] NULL 

	
		exec('CREATE TRIGGER Gatilho_LICENCA_APLICACAO_Versionamento ON [dbo].[LICENCA_APLICACAO] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[LICENCA_APLICACAO]
			
		    SET [dbo].[LICENCA_APLICACAO].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.IDCONTRATO = [dbo].[LICENCA_APLICACAO].[IDCONTRATO]
		  END')

	end

	if(select count(*) from off_tabelasincronismo where NomeTabela='licenca_aplicacao')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (59, 'licenca_aplicacao', 'idcontrato', null, null, null, null, 1, null,null) 
	end


	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
 