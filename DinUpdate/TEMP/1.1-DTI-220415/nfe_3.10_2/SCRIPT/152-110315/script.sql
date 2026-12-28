-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-152-110315'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	--BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	DECLARE @BANCO VARCHAR(20)
	DECLARE @CAMINHO VARCHAR(200)

	SET @BANCO = '%BANCO%'
	SET @CAMINHO ='%CAMINHO-TXT%'
	
	delete NFE_schemas_xml where idlayout=10
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')

	
	DELETE FROM NFE_schemas_xml_estrutura
	WHERE     idlayout=10
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')


	DELETE FROM NFE_schemas_xml_estrutura_parametros
	WHERE     idlayout=10
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura_parametros]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura_parametros' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')

	DELETE FROM NFE_schemas_xml_Query
	WHERE     idlayout=10
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')



	--COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	    insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--DELETE FROM BLV_DTI WHERE  idScriptAtualizacao='1.1-DTI-144-281114'