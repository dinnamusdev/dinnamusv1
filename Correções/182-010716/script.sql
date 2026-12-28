-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-152-110315'


	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	DECLARE @BANCO VARCHAR(50)
	DECLARE @CAMINHO VARCHAR(200)

	SET @BANCO = '%BANCO%'
	SET @CAMINHO ='%CAMINHO-TXT%'

	--SET @BANCO = 'PRINCIPAL'
	--SET @CAMINHO ='E:\DinnamuS\Correções\182-010716\'
	
	DELETE FROM NFE_schemas_xml_Query
	WHERE     idlayout=10 and id=69
	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')

	DELETE FROM NFE_schemas_xml_estrutura
	WHERE     idlayout=10 and 
		 (CAST(Id AS float) >= 319.01) AND (CAST(Id AS float) <= 319.17) OR
                 (CAST(Id AS float) IN (329.03, 329.05, 329.07))

	exec(  '
	BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
	   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura' + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = ''$$'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vICMSUFDest' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vICMSUFDest float null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vICMSUFRemet' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vICMSUFRemet float null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vFCPUFDest' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin
	alter table NFE_IDE_TOTAIS add vFCPUFDest float null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vBCUFDest' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add vBCUFDest  float null	 
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pICMSUFDest' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add pICMSUFDest float null	 	
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pICMSInter' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add pICMSInter	float null	 
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pICMSInterPart' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add pICMSInterPart	float null	 
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vICMSUFDest' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add vICMSUFDest float null	 	
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vICMSUFRemet' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add vICMSUFRemet float null	 	
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vFCPUFDest' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add vFCPUFDest float null	
end 	

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pFCPUFDest' and 
	lower(table_name)='NFE_prod')=0 
begin
	alter table NFE_prod add pFCPUFDest float null	
end 	

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='fcp' and 
	lower(table_name)='aliquotas_uf')=0 
begin
	alter table aliquotas_uf add fcp money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='icms_do_estado' and 
	lower(table_name)='aliquotas_uf')=0 
begin
	alter table aliquotas_uf add icms_do_estado money null
end


update NFE_schemas_xml_estrutura set id='329.01'
where idlayout=10 and id='329.1'