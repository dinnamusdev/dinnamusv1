-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
DECLARE @BANCO VARCHAR(20)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'
IF (SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE  TABLE_NAME='NFE_PROD_ICMS_SN_900')=1
begin
   exec('drop table NFE_PROD_ICMS_SN_900')
end	

IF (SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE  TABLE_NAME='NFE_PROD_ICMS_SN_900')=0
begin

	exec('CREATE TABLE [NFE_PROD_ICMS_SN_900] (
	[CodigoNFE_PROD_ICMS_SN_900] [int] NOT NULL ,
	[CodigoNFEProduto] [int] NULL ,
	[Origem] [int] NULL ,
	[ModalidadeCalcBC] [int] NULL ,
	[BCICMS] [float] NULL ,
	[AliquotaICMS] [float] NULL ,
	[ValorICMS] [float] NULL ,
	[modBCST] [varchar] (10) null,
	[pMVAST] [float] null,
	[pRedBCST] [float] null,
	[pRedBC] [float] null,
	[vBCST][float] null,
	[pICMSST] [float] null,
	[vICMSST] [float] null,
	[pCredSN] [float] null,
	[vCredICMSSN] [float] null,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_NFE_PROD_ICMS_SN_900] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFE_PROD_ICMS_SN_900]
	)  ON [PRIMARY] 
	) ON [PRIMARY]')
end	


delete NFE_schemas_xml_Query where id=32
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
WHERE   (CAST(Id AS FLOAT) >= 245.31) AND 
	(CAST(Id AS FLOAT) <= 245.46) OR
	(CAST(Id AS FLOAT) = 254.31)


exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



--DELETE FROM BLV_DTI WHERE  idScriptAtualizacao='1.1-DTI-144-281114'