-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-123-081213'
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='NFE_IDE' and lower(column_name)='UFEmbarq')=0 
	begin
	  alter table NFE_IDE add UFEmbarq varchar(2) null	 
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='NFE_IDE' and lower(column_name)='xLocEmbarq')=0 
	begin
	  alter table NFE_IDE add xLocEmbarq varchar(60) null	 
	end
	
	-- atualizando schema
	INSERT INTO NFE_schemas_xml_estrutura
                      (Id, IdTag, IdLayout, NomeCampoSistema, NomeTag, IdTagPai)
		VALUES     ('402','ZA01',1,NULL,'exporta','A01')
	
	INSERT INTO NFE_schemas_xml_estrutura
                      (Id, IdTag, IdLayout, NomeCampoSistema, NomeTag, IdTagPai)
		VALUES     ('403','ZA02',1,'UFEmbarq','UFEmbarq','ZA01')
	
	INSERT INTO NFE_schemas_xml_estrutura
                      (Id, IdTag, IdLayout, NomeCampoSistema, NomeTag, IdTagPai)
		VALUES     ('403','ZA03',1,'xLocEmbarq','xLocEmbarq','ZA01')

	INSERT INTO NFE_schemas_xml_Query
                      (id, idLayOut, Query, Tag)
	VALUES     (30,1,'SELECT UFEmbarq,xLocEmbarq FROM NFE_IDE where CodigoNFe=:CodigoNFe','exporta')

	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-122-07122012'

--select * from syscolumns

