-- SCRIPT DO PACOTE 1.1-DTI-157-190415

DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

exec('
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=''preco_decimais'' and 
	lower(table_name)=''cadproduto'')=0 
begin
	alter table cadproduto add preco_decimais int null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=''cProdANP'' and 
	lower(table_name)=''cadproduto'')=0 
begin
	alter table cadproduto add cProdANP varchar(9) null
end  	

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
where lower(column_name)=''codif'' and lower(table_name)=''cadproduto'')=0 
begin
	alter table cadproduto add codif varchar(21) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
where lower(column_name)=''cide'' and lower(table_name)=''cadproduto'')=0 
begin
	alter table cadproduto add cide float null
end
	
')

exec('update cadproduto set preco_decimais=2')	



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
where lower(column_name)='cProdANP' and lower(table_name)='NFE_PROD')=0 
begin
	alter table NFE_PROD add cProdANP VARCHAR(9) null
end
	
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
where lower(column_name)='UFCons' and lower(table_name)='NFE_PROD')=0 
begin
	alter table NFE_PROD add UFCons VARCHAR(2) null
end


DELETE FROM NFE_schemas_xml_estrutura
WHERE     idlayout=10 and nometag in ('comb','cProdANP','UFCons')
exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



DELETE FROM NFE_schemas_xml_Query
WHERE     idlayout=10 and id=60
exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
   FROM ''' + @caminho + '' + 'nfe_schemas_nfe_query' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



update NFE_schemas_xml_estrutura
set mascara =null
WHERE     (IdLayout = 10) and nometag in ('vUnCom','vUnTrib')

