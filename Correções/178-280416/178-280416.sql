---178-280416

--drop table off_nfce_contigencia
DECLARE @BANCO VARCHAR(20)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='NFE_COFINS_CST')=0 
begin
exec('CREATE TABLE [NFE_COFINS_CST] (
	[ID] [int] NOT NULL ,
	[DESCRICAO] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_NFE_COFINS_CST] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='NFE_PIS_CST')=0 
begin
exec('CREATE TABLE [NFE_PIS_CST] (
	[ID] [int] NOT NULL ,
	[DESCRICAO] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_NFE_PIS_CST] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end




if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pis_aliquota' and 
	lower(table_name)='lojas')=0 
begin
	alter table lojas add pis_aliquota money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cofins_aliquota' and 
	lower(table_name)='lojas')=0 
begin
	alter table lojas add cofins_aliquota money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pis_cst' and 
	lower(table_name)='cadproduto')=0 
begin
	alter table cadproduto add pis_cst int null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cofins_cst' and 
	lower(table_name)='cadproduto')=0 
begin
	alter table cadproduto add cofins_cst int null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='valorpis' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add valorpis money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='valorcofins' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add valorcofins money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pis_cst' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add pis_cst int null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cofins_cst' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add cofins_cst int null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pis_aliquota' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add pis_aliquota money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cofins_aliquota' and 
	lower(table_name)='nfe_prod')=0 
begin
	alter table nfe_prod add cofins_aliquota money null
end

if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='NFE_PROD_PIS')=0 
begin
exec('
CREATE TABLE [NFE_PROD_PIS] (
	[ID] [int] NOT NULL ,
	[CodigoNFEProduto] [int] NULL ,
	[CST] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[vBC] [money] NULL ,
	[pPIS] [money] NULL ,
	[vPIS] [money] NULL ,
	[qBCProd] [money] NULL ,
	CONSTRAINT [PK_NFE_PROD_PIS] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_NFE_PROD_PIS_NFE_PROD] FOREIGN KEY 
	(
		[CodigoNFEProduto]
	) REFERENCES [NFE_PROD] (
		[CodigoNFEProduto]
	) ON DELETE CASCADE 
) ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='NFE_PROD_COFINS')=0 
begin
exec('
CREATE TABLE [NFE_PROD_COFINS] (
	[ID] [int] NOT NULL ,
	[CodigoNFEProduto] [int] NULL ,
	[CST] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[vBC] [money] NULL ,
	[pCOFINS] [money] NULL ,
	[vCOFINS] [money] NULL ,
	[qBCProd] [money] NULL ,
	CONSTRAINT [PK_NFE_PROD_COFINS] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_NFE_PROD_COFINS_NFE_PROD] FOREIGN KEY 
	(
		[CodigoNFEProduto]
	) REFERENCES [NFE_PROD] (
		[CodigoNFEProduto]
	) ON DELETE CASCADE 
) ON [PRIMARY]
')
end


DELETE
FROM         NFE_schemas_xml_estrutura
WHERE     (IdLayout = 10) AND (IdTag IN ('Q01', 'Q04', 'Q02', 'S01', 'S04', 'S06'))



DELETE
FROM         NFE_schemas_xml_estrutura
WHERE     (IdLayout = 10) AND (CAST(Id AS float) >= 267) AND (CAST(Id AS float) <= 318)

exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



DELETE FROM NFE_COFINS_CST

exec(  '
BULK INSERT '+ @banco +'..[NFE_COFINS_CST]
   FROM ''' + @caminho + '' + 'NFE_COFINS_CST' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')


DELETE FROM NFE_PIS_CST

exec(  '
BULK INSERT '+ @banco +'..[NFE_PIS_CST]
   FROM ''' + @caminho + '' + 'NFE_PIS_CST' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



DELETE
FROM         NFE_schemas_xml_Query
WHERE     (IdLayout = 10) AND id in(61,62,63,64,65,66,67,68)

exec(  '
BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')
