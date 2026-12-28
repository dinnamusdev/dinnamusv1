if(
select count(*) from INFORMATION_SCHEMA.VIEWS 
	where table_name ='relatorioclientes')<>0
begin
	drop view relatorioclientes
end

exec('
CREATE view relatorioclientes as	

select * ,
	(select max(nu.docgerado) 
		from notasunificadas nu 
		where nu.nota=vendasporcliente.codigoultimavenda) unificacao,
	(select do3.codvendedor from dadosorc do3 where do3.codigo=vendasporcliente.codigoultimavenda ) codvendededorultimavenda
 from (
select cl.codigo , 
	max(do.data) dataultimavenda,
	(select max(do2.codigo) 
		from dadosorc do2
		 where do2.codcliente=cl.codigo and 
			do2.data=max(do.data)and 
			do2.recebido=''S''
	)codigoultimavenda
	
	
	from clientes cl,dadosorc do 
	where cl.codigo*=do.codcliente and do.recebido=''S''
		 --and cl.codigo=100371
	group by cl.codigo  
) as vendasporcliente')
	

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacado' and 
	lower(table_name)='dadosorc')=0 
begin	
	alter table dadosorc add descatacado money  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='precoatacadoitem' and 
	lower(table_name)='itensorc')=0 
begin	
	alter table itensorc add precoatacadoitem money  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacadoitem' and 
	lower(table_name)='itensorc')=0 
begin	
	alter table itensorc add descatacadoitem money  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacado' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add descatacado bit  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ocultar' and 
	lower(table_name)='tabeladepreco')=0 
begin	
	alter table tabeladepreco add ocultar bit  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='qtparatabelabaseatacado' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add qtparatabelabaseatacado int  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='tabelabaseatacado' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add tabelabaseatacado int  null
end


--alter table tabeladepreco drop column visivel bit  null


--select * from nfe_schemas_xml

if(
select count(*) from nfe_schemas_xml 
	where idlayout = 11)<>0
begin
	delete from nfe_schemas_xml where idlayout =11
end

insert into nfe_schemas_xml
(idlayout,nomelayout,versaoxml,encoding,ativo,queryprincipal,chaveprimaria,versaodolayout)
values
(11,'leiauteNFe_v4.00','1.0','UTF-8',1,'select * from NFE_IDe where CodigoNFE=:CodigoNFE','codigo','4.00')


if(SELECT count(*)
FROM [NFE_schemas_xml_estrutura] where idlayout=11)>0
begin
    delete from NFE_schemas_xml_estrutura where idlayout=11
end

 
DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'
--SET @BANCO = 'PRINCIPAL'
--SET @CAMINHO ='E:\DinnamuS\Correções\197-090618\'
	

print 'importando tabela NFE_schemas_xml_estrutura'

---- GERAR O ARQUIVO DE NFE_schemas_xml_estrutura.txt
DELETE FROM NFE_schemas_xml_estrutura
WHERE     idlayout=11  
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
	where lower(column_name)='vTroco' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vTroco money  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vFCP' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vFCP money  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vFCPST' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vFCPST money  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vFCPSTRet' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vFCPSTRet money  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIPIDevol' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vIPIDevol money  null
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='NFe_Pag' )=0 
begin
 

exec('CREATE TABLE [dbo].[NFe_Pag] (
	[CodigoNFePag] [int] NOT NULL ,
	[CodigoNFe] [int] NULL ,
	[indPag] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[tPag] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[vPag] [money] NULL 
) ON [PRIMARY]')
 

exec('ALTER TABLE [dbo].[NFe_Pag] WITH NOCHECK ADD 
	CONSTRAINT [PK_NFe_Pag] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFePag]
	)  ON [PRIMARY]') 
 

exec('CREATE  INDEX [IX_NFe_Pag] ON [dbo].[NFe_Pag]([CodigoNFe]) ON [PRIMARY]')
 

exec('ALTER TABLE [dbo].[NFe_Pag] ADD 
	CONSTRAINT [FK_NFe_Pag_Nfe_IDE] FOREIGN KEY 
	(
		[CodigoNFe]
	) REFERENCES [dbo].[Nfe_IDE] (
		[CodigoNFE]
	) ON DELETE CASCADE  ON UPDATE CASCADE') 
 

  
end


if(SELECT count(*)
FROM [NFE_schemas_xml_Query] where idlayout=11)>0
begin
    delete from NFE_schemas_xml_Query 
	where idlayout=11
end


print 'importando tabela NFE_schemas_xml_Query'

---- GERAR O ARQUIVO DE NFE_schemas_xml_Query.txt
DELETE FROM NFE_schemas_xml_Query
WHERE     idlayout=11  
exec('BULK INSERT '+ @banco +'..[NFE_schemas_xml_Query]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_Query' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')



print 'importando tabela NFE_schemas_xml_estrutura_parametros'
if(SELECT count(*)
FROM [NFE_schemas_xml_estrutura_parametros]
	 where idlayout=11)>0
begin
    delete from NFE_schemas_xml_estrutura_parametros 
	where idlayout=11
end


exec('BULK INSERT '+ @banco +'..[NFE_schemas_xml_estrutura_parametros]
   FROM ''' + @caminho + '' + 'NFE_schemas_xml_estrutura_parametros' + '.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')

update NFE_schemas_xml_estrutura 
set nomecamposistema='indFinal',valorpadrao=null
WHERE     idlayout=11  and nometag='indFinal'

