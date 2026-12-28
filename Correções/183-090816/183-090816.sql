-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-152-110315'


	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	DECLARE @BANCO VARCHAR(50)
	DECLARE @CAMINHO VARCHAR(200)

	SET @BANCO = '%BANCO%'
	SET @CAMINHO ='%CAMINHO-TXT%'
	--SET @BANCO = 'PRINCIPAL'
	--SET @CAMINHO ='E:\DinnamuS\Correções\183-090816\'
		
	
	DELETE FROM NFE_schemas_xml_Query
	WHERE     idlayout=10 and id=35
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')


