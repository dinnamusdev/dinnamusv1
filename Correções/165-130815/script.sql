-- SCRIPT DO PACOTE 1.1-DTI-165-130815

DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'


DELETE FROM NFE_schemas_xml_estrutura
WHERE     (IdLayout = 10) AND (Id IN ('114', '115', '116.1'))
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
WHERE     idlayout=10 and id=36
exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
   FROM ''' + @caminho + '' + 'nfe_schemas_xml_query' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')




