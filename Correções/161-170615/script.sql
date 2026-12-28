-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-160-170615'
set @cUsuarioExecutor='Fernando'



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='qtconf' and 
	lower(table_name)='itensorc')=0 
begin
	alter table itensorc add qtconf float null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='entregar_pos_conferir' and 
	lower(table_name)='LOJAS')=0 
begin
	alter table LOJAS add entregar_pos_conferir bit null
end

