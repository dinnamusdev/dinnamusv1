
if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='OFF_SCRIPTS')=0 
begin
exec('CREATE TABLE [OFF_SCRIPTS] (
	[ID] [int] NOT NULL ,
	[SCRIPT] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_OFF_SCRIPTS_BANCO] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end



if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='OFF_SCRIPTS_PDV')=0 
begin
exec('CREATE TABLE [OFF_SCRIPTS_PDV] (
	[ID_PK] [int] NOT NULL,
	[ID] [int] NOT NULL ,
	[PDV] [int] null,
	CONSTRAINT [PK_OFF_SCRIPTS_PDV] PRIMARY KEY  CLUSTERED 
	(
		[ID_PK]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end

DECLARE @SCRIPT VARCHAR(1000)
SET @SCRIPT =
'ALTER TABLE DINNAMUS.ITENSORC ADD COLUMN QUANTIDADE_BK DECIMAL(9,3);
UPDATE DINNAMUS.ITENSORC SET QUANTIDADE_BK = QUANTIDADE;
ALTER TABLE  DINNAMUS.ITENSORC DROP COLUMN QUANTIDADE;
RENAME COLUMN DINNAMUS.ITENSORC.QUANTIDADE_BK TO QUANTIDADE;

ALTER TABLE DINNAMUS.ITENSMOVESTOQUE ADD COLUMN QUANTIDADE_BK DECIMAL(9,3);
UPDATE DINNAMUS.ITENSMOVESTOQUE SET QUANTIDADE_BK = QUANTIDADE;
ALTER TABLE  DINNAMUS.ITENSMOVESTOQUE DROP COLUMN QUANTIDADE;
RENAME COLUMN DINNAMUS.ITENSMOVESTOQUE.QUANTIDADE_BK TO QUANTIDADE;
'

if( select count(*) from OFF_SCRIPTS where id=1)=0
begin
insert into OFF_SCRIPTS(id,script) values (1,@SCRIPT)
end


SET @SCRIPT ='ALTER TABLE OFF_NFCE_INUTILIZAR DROP CONSTRAINT off_nfce_inutilizar_pdv_fk;'
if( select count(*) from OFF_SCRIPTS where id=2)=0
begin
insert into OFF_SCRIPTS(id,script) values (2,@SCRIPT)
end

SET @SCRIPT ='
ALTER TABLE  DINNAMUS.off_nfce_pdv_notas DROP COLUMN EMISSAO;
ALTER TABLE DINNAMUS.off_nfce_pdv_notas ADD COLUMN EMISSAO TIMESTAMP;

ALTER TABLE  DINNAMUS.off_nfce_pdv_notas DROP COLUMN DATAHORAAUTORIZACAO;
ALTER TABLE DINNAMUS.off_nfce_pdv_notas ADD COLUMN DATAHORAAUTORIZACAO TIMESTAMP ;

ALTER TABLE  DINNAMUS.off_nfce_pdv_notas_canc DROP COLUMN DATAHORA ;
ALTER TABLE DINNAMUS.off_nfce_pdv_notas_canc ADD COLUMN DATAHORA TIMESTAMP ;
'

if( select count(*) from OFF_SCRIPTS where id=3)=0
begin
insert into OFF_SCRIPTS(id,script) values (3,@SCRIPT)
end

--DELETE OFF_SCRIPTS WHERE ID='3'


update off_tabelasincronismo set chaveestrangeira=null,campotabelaprimaria=null,tabelaprimaria=null
where nometabela='off_nfce_inutilizar'


update off_tabelasincronismo set chaveestrangeira=null,campotabelaprimaria=null,tabelaprimaria=null
where nometabela='off_nfce_contigencia'

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_contigencia')=0 
begin	
	alter table off_nfce_contigencia add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_inutilizar')=0 
begin	
	alter table off_nfce_inutilizar add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_pdv')=0 
begin	
	alter table off_nfce_pdv add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_pdv_notas_canc')=0 
begin	
	alter table off_nfce_pdv_notas_canc add ultimamodificacao datetime  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='off_nfce_pdv_notas_cpl')=0 
begin	
	alter table off_nfce_pdv_notas_cpl add ultimamodificacao datetime  null
end


if(SELECT count(*) FROM off_ExcessaoCampos where id=96)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (96,'off_nfce_config','ultimamodificacao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=97)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (97,'off_nfce_contigencia','ultimamodificacao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=98)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (98,'off_nfce_inutilizar','ultimamodificacao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=99)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (99,'off_nfce_pdv','ultimamodificacao','timestamp')
end


if(SELECT count(*) FROM off_ExcessaoCampos where id=100)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (100,'off_nfce_pdv_notas','ultimamodificacao','timestamp')
end


if(SELECT count(*) FROM off_ExcessaoCampos where id=101)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (101,'off_nfce_pdv_notas_canc','ultimamodificacao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=102)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (102,'off_nfce_pdv_notas_cpl','ultimamodificacao','timestamp')
end


if(SELECT count(*) FROM off_ExcessaoCampos where nometabela='itensmovestoque' and nomecampo='quantidade')=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (103,'itensmovestoque','quantidade','decimal(9,3)')
end


if(SELECT count(*) FROM off_ExcessaoCampos where nometabela='itensorc' and nomecampo='quantidade')=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (104,'itensorc','quantidade','decimal(9,3)')
end


if(SELECT count(*) FROM off_ExcessaoCampos where id=105)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (105,'off_nfce_pdv_notas','emissao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=106)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (106,'off_nfce_pdv_notas','datahoraautorizacao','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=107)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (107,'off_nfce_pdv_notas_canc','datahora','timestamp')
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cest' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add cest varchar(20)  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cest' and 
	lower(table_name)='nfe_prod')=0 
begin	
	alter table nfe_prod add cest VARCHAR(20)  null
end



update NFE_schemas_xml_query
set query ='select  * from nfe_prod where CodigoNFE=:CodigoNFE'
where id=36 and IDlayout=10

if(select count(*) from NFE_schemas_xml_estrutura where idlayout=10 and Id='71.01' )=0
begin
	INSERT INTO [NFE_schemas_xml_estrutura]([Id], [IdTag], [IdLayout], [NomeCampoSistema], [NomeTag], [DescricaoTag], [IdTagPai])
	VALUES('71.01',	'I05.01',10,'CEST','CEST','CEST','I01'	)
end

if(select count(*) from NFE_schemas_xml_estrutura where idlayout=10 and Id='245.47' )=0
begin
	INSERT INTO [NFE_schemas_xml_estrutura]([Id], [IdTag], [IdLayout], [NomeCampoSistema], [NomeTag], [DescricaoTag], [IdTagPai])
	VALUES('245.47','N10g',10,NULL	,'ICMSSN500',NULL,'N01')
end


if(select count(*) from NFE_schemas_xml_estrutura where idlayout=10 and Id='245.48' )=0
begin
	INSERT INTO [NFE_schemas_xml_estrutura]([Id], [IdTag], [IdLayout], [NomeCampoSistema], [NomeTag], [DescricaoTag], [IdTagPai])
	VALUES('245.48','N11.13',10,'Orig','orig',NULL,'N10g')
end

if(select count(*) from NFE_schemas_xml_estrutura where idlayout=10 and Id='245.49' )=0
begin
	INSERT INTO [NFE_schemas_xml_estrutura]([Id], [IdTag], [IdLayout], [NomeCampoSistema], [NomeTag], [DescricaoTag], [IdTagPai])
	VALUES('245.49','N12b',10,'CSOSN','CSOSN',NULL,'N10g')
end

delete from NFE_schemas_xml_Query where idlayout=10 and Id=70 

if(select count(*) from NFE_schemas_xml_Query where idlayout=10 and Id=70 )=0
begin
	INSERT INTO [NFE_schemas_xml_Query]([id], [idLayOut], [Query], [Tag], [TagPai], [CampoTag])
	values(70,10,'select *  from NFE_PROD_ICMS_SN_102  where CodigoNFEProduto=:CodigoNFEProduto and csosn=''500''','ICMSSN500','det',	'CodigoNFEProduto')
end


update NFE_schemas_xml_query
set query ='select *  from NFE_PROD_ICMS_SN_102  where CodigoNFEProduto=:CodigoNFEProduto and csosn<>''500'''
where id=53 and IDlayout=10


alter table off_nfce_contigencia alter column entrada datetime

alter table off_nfce_contigencia alter column saida datetime

alter table off_nfce_pdv_notas alter column emissao datetime

alter table off_nfce_pdv_notas alter column datahoraautorizacao datetime

alter table off_nfce_pdv_notas_canc alter column datahora datetime

if(SELECT count(*) FROM off_ExcessaoCampos where id=108)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (108,'off_nfce_contigencia','Entrada','timestamp')
end

if(SELECT count(*) FROM off_ExcessaoCampos where id=109)=0 
begin	
  insert into off_ExcessaoCampos( id, NomeTabela, NomeCampo, TipoCampoOFF) values
   (109,'off_nfce_contigencia','Saida','timestamp')
end



--select 'select *  from NFE_PROD_ICMS_SN_102  where CodigoNFEProduto=:CodigoNFEProduto and csosn=''500'''