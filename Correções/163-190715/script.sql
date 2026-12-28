-- script parte do pacote 163-190715


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_cnpj' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_cnpj varchar(20) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_razao' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_razao varchar(100) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_serie_mfd' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_serie_mfd varchar(30) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_marca' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_marca varchar(50) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_modelo' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_modelo varchar(50) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_tipo' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_tipo varchar(50) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_valido' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_valido bit null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_pasta_dll' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add ecf_pasta_dll varchar(200) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descontoprevenda' and 
	lower(table_name)='off_dadosultimavenda')=0 
begin
	alter table off_dadosultimavenda add descontoprevenda float null
end