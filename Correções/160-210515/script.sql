-- SCRIPT PARTE DA ATUALIZAÇÃO 1.1-DTI-160-210515

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='enviar' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add enviar bit null
end
	
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='receber' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add receber bit null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pasta_tef_req' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add pasta_tef_req varchar(100) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='pasta_tef_resp' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add pasta_tef_resp varchar(100) null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='sitef' and 
	lower(table_name)='caixas')=0 
begin
	alter table caixas add sitef bit null
end
