if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='conectividade' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add conectividade bit  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='conectividadeativada' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add conectividadeativada bit  null
end
