
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigobarra' and 
	lower(table_name)='cadproduto_unidadesvenda')=0 
begin	
	alter table cadproduto_unidadesvenda add codigobarra varchar(50)  null
end


declare @codigoUltimoProduto bigint

select @codigoUltimoProduto = max(codigo) from cadproduto

set @codigoUltimoProduto = isnull(@codigoUltimoProduto,0)+1

if (select count(*) from SequencialTabelas   where NomeTabela='cadproduto')=0
    insert into SequencialTabelas(nometabela,valor) values ('cadproduto',@codigoUltimoProduto)
else
   update SequencialTabelas set valor=@codigoUltimoProduto where nometabela='cadproduto'



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='obs' and 
	lower(table_name)='requisicaomercadoria')=0 
begin	
	alter table requisicaomercadoria add obs varchar(200)  null
end

alter table off_historicosincronismo alter column id bigint null

alter table off_historicosincronismoEnvio alter column id bigint null

