

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_qrcode_homologacao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_qrcode_homologacao varchar(500)  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_qrcode_producao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_qrcode_producao varchar(500)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_consulta_producao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_consulta_producao varchar(500)  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_consulta_homologacao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_consulta_homologacao varchar(500)  null
end

