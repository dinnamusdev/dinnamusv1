

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='xml_recebimento' and 
	lower(table_name)='dadosorc')=0 
begin	
	alter table dadosorc add xml_recebimento varchar(2500)  null
end


