

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='viascompvdacrediario' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add viascompvdacrediario int  null
end

