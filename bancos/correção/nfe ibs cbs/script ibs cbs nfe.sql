/*
NFE_IDE_TOTAIS

[vBCIBSCBS] [money] NULL ,
[vIBSUF] [money] NULL ,
[vIBSMun] [money] NULL ,
[vIBS] [money] NULL ,
[vCBS] [money] NULL ,

*/


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vBCIBSCBS' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vBCIBSCBS money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIBSUF' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vIBSUF money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIBSMun' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vIBSMun money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vCBS' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vCBS money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIBS' and 
	lower(table_name)='NFE_IDE_TOTAIS')=0 
begin	
	alter table NFE_IDE_TOTAIS add vIBS money null
end





if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ibs_cbs_cst' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add ibs_cbs_cst varchar(50) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='cClassTrib' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add cClassTrib varchar(50) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pIBSUF' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add pIBSUF money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIBSUF' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add vIBSUF money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pIBSMun' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add pIBSMun money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vIBSMun' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add vIBSMun money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pCBS' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add pCBS money null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vCSB' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add vCSB money null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vBCIBSCBS' and 
	lower(table_name)='NFE_PROD')=0 
begin	
	alter table NFE_PROD add vBCIBSCBS money null
end

/*

NFE_PROD
[ibs_cbs_cst] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[cClassTrib] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[pIBSUF] [money] NULL ,
	[vIBSUF] [money] NULL ,
	[pIBSMun] [money] NULL ,
	[vIBSMun] [money] NULL ,
	[pCBS] [money] NULL ,
	[vCSB] [money] NULL ,
	vBCIBSCBS

*/


update NFE_schemas_xml_Query set query= 

'select 
CodigoNFEProduto, item,CodigoProduto, ncm,cest,EAN, Nome, EXTtIPI, CFOP, UnComercial, QtdComercial, ValorUnitComercial, Total, UnTributaval, QtdTributaval,ValorUnitTributario,desconto,  ibs_cbs_cst, cClassTrib, pIBSUF, vIBSUF, pIBSMun, pCBS, vIBSMun, vCSB, vBCIBSCBS
from nfe_prod where CodigoNFE=:CodigoNFE'

where id=74 and idlayout=11