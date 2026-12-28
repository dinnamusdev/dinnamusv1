if(
select count(*) from INFORMATION_SCHEMA.VIEWS 
	where table_name ='relatorioclientes')<>0
begin
	drop view relatorioclientes
end

exec('
CREATE view relatorioclientes as	

select * ,
	(select max(nu.docgerado) 
		from notasunificadas nu 
		where nu.nota=vendasporcliente.codigoultimavenda) unificacao,
	(select do3.codvendedor from dadosorc do3 where do3.codigo=vendasporcliente.codigoultimavenda ) codvendededorultimavenda
 from (
select cl.codigo , 
	max(do.data) dataultimavenda,
	(select max(do2.codigo) 
		from dadosorc do2
		 where do2.codcliente=cl.codigo and 
			do2.data=max(do.data)and 
			do2.recebido=''S''
	)codigoultimavenda
	
	
	from clientes cl,dadosorc do 
	where cl.codigo*=do.codcliente and do.recebido=''S''
		 --and cl.codigo=100371
	group by cl.codigo  
) as vendasporcliente')
	

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacado' and 
	lower(table_name)='dadosorc')=0 
begin	
	alter table dadosorc add descatacado money  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='precoatacadoitem' and 
	lower(table_name)='itensorc')=0 
begin	
	alter table itensorc add precoatacadoitem money  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacadoitem' and 
	lower(table_name)='itensorc')=0 
begin	
	alter table itensorc add descatacadoitem money  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descatacado' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add descatacado bit  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ocultar' and 
	lower(table_name)='tabeladepreco')=0 
begin	
	alter table tabeladepreco add ocultar bit  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='qtparatabelabaseatacado' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add tabelabaseatacado int  null
end


--alter table tabeladepreco drop column visivel bit  null