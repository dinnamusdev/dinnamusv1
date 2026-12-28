-- SCRIPT DO PACOTE 1.1-DTI-166-170815

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='marcar' and 
	lower(table_name)='nfe_ide')=0 
begin
	alter table nfe_ide add marcar bit null
end