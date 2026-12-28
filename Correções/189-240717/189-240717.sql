

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='naoincidente' and 
	lower(table_name)='nfe_cfop')=0 
begin	
	alter table nfe_cfop add naoincidente bit  null
end


