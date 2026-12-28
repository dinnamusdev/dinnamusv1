-- SCRIPT PARTE DA ATUALIZAÇÃO '1.1-DTI-154-240315'

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ecf_ativo' and 
	lower(table_name)='off_configuracaoestacao')=0 
begin
	alter table off_configuracaoestacao add ecf_ativo bit null
end
	
