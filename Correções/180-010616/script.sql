-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-152-110315'


	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	DECLARE @BANCO VARCHAR(50)
	DECLARE @CAMINHO VARCHAR(200)

	SET @BANCO = '%BANCO%'
	SET @CAMINHO ='%CAMINHO-TXT%'
	
	DELETE FROM NFE_schemas_xml_Query
	WHERE     idlayout=10 and id=33
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')

	
update NFE_schemas_xml_estrutura set nomecamposistema='indFinal',valorpadrao=null where idlayout=10 and nometag='indfinal' 

if (select count(*) from NFE_schemas_xml_estrutura where NomeTag='CSOSN' and IdTagPai='N10d' and idlayout=10 )>0
begin
 delete from NFE_schemas_xml_estrutura where NomeTag='CSOSN' and IdTagPai='N10d' and idlayout=10 
end


if (select count(*) from NFE_schemas_xml_estrutura where NomeTag='CSOSN' and IdTagPai='N10d' and idlayout=10 )=0
begin
insert into 
	NFE_schemas_xml_estrutura (id,idlayout,idtag,NomeCampoSistema,NomeTag,IdTagPai) values 
	('245.301',10,'N11.111','CSOSN','CSOSN','N10d')
end


--select * from NFE_schemas_xml_estrutura where NomeTag='CSOSN' and IdTagPai='N10d' and idlayout=10 