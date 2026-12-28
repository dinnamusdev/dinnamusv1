-- SCRIPT DO PACOTE 1.1-DTI-157-190415

DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

DELETE FROM NFE_schemas_xml_estrutura
WHERE     idlayout=11 and
 nometag in ('comb','cProdANP','UFCons')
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
WHERE     idlayout=11 and id=110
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
WHERE     (IdLayout = 11) and nometag in ('vUnCom','vUnTrib')



delete from NFE_schemas_xml_estrutura where idlayout=11 and id=216.01


if(select count(*) from NFE_schemas_xml_estrutura where idlayout=11 and id=216.01)=0
begin
	insert into NFE_schemas_xml_estrutura 
	(id,idtag,idlayout,nomecamposistema,nometag,idtagpai,mascara)
	values
	(216.01,'N26.1',11,'pSt','pST','N08','0.00')
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pST' and 
	lower(table_name)='NFE_PROD_ICMS_60')=0 
begin	
	alter table NFE_PROD_ICMS_60 add pSt float  null
end


--NFE_PROD_ICMS_60

DELETE FROM NFE_schemas_xml_estrutura
WHERE     (IdLayout = 11) AND (Id IN ('114', '115', '116.1'))
exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura_patch2' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



DELETE FROM NFE_schemas_xml_Query
WHERE     idlayout=11 and id=74
exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
   FROM ''' + @caminho + '' + 'nfe_schemas_xml_query_patch2' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')
