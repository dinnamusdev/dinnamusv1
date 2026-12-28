-- Obs Executar o script2 para concluir a atualização

--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-158-060515'
set @cUsuarioExecutor='Fernando'


EXEC('if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)=''viascomptef'' and 
	lower(table_name)=''caixas'')=0 
begin
	alter table caixas add viascomptef int null
end')
	