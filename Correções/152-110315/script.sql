-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-152-110315'


	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	DECLARE @BANCO VARCHAR(50)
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


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='vTotTrib' and 
		lower(table_name)='nfe_ide_totais')=0 
	begin
		alter table nfe_ide_totais add vTotTrib float null
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='vTotTrib' and 
		lower(table_name)='nfe_prod')=0 
	begin
		alter table nfe_prod add vTotTrib float null
	end



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='UFEmbarq' and 
		lower(table_name)='nfe_ide')=0 
	begin
		alter table nfe_ide add UFEmbarq varchar(2) null
	end



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='xLocEmbarq' and 
		lower(table_name)='nfe_ide')=0 
	begin
		alter table nfe_ide add xLocEmbarq varchar(60) null
	end
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='tiponfe' and 
		lower(table_name)='nfe_ide')=0 
	begin
		alter table nfe_ide add tiponfe varchar(1) null
	end
 


	if(select count(*) from INFORMATION_SCHEMA.TABLES
		where lower(TABLE_name)='NFE_DOC_FISCAL_REF')=0 
	begin
	EXEC('CREATE TABLE [NFE_DOC_FISCAL_REF] (
	[CodigoNFEDOCRef] [int] NOT NULL ,
	[CodigoNFE] [int] NULL ,
	[refNFe] [varchar] (54) COLLATE Latin1_General_CI_AS NULL ,
	[cUF_1a] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[AAMM_1a] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[CNPJ_1a] [varchar] (24) COLLATE Latin1_General_CI_AS NULL ,
	[mod_1a] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[serie_1a] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nNF_1a] [varchar] (9) COLLATE Latin1_General_CI_AS NULL ,
	[cUF_NFP] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[AAMM_NFP] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[CNPJ_NFP] [varchar] (24) COLLATE Latin1_General_CI_AS NULL ,
	[CPF_NFP] [varchar] (22) COLLATE Latin1_General_CI_AS NULL ,
	[IE_NFP] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[mod_NFP] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[serie_NFP] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nNF_NFP] [varchar] (9) COLLATE Latin1_General_CI_AS NULL ,
	[refCTe] [varchar] (54) COLLATE Latin1_General_CI_AS NULL ,
	[mod_ECF] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[nECF_ECF] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nCOO_ECF] [varchar] (6) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_NFE_DOC_FISCAL_REF] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFEDOCRef]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_NFE_DOC_FISCAL_REF_Nfe_IDE] FOREIGN KEY 
	(
		[CodigoNFE]
	) REFERENCES [Nfe_IDE] (
		[CodigoNFE]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]	')
	end

