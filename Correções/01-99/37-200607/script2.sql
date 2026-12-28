Create view vw_reserva_item as

select do.codigo,do.data,v.nome,sum(io.quantidade) Quantidade , io.codprod,io.idunico

from itensorc io    
	 inner join dadosorc do 
		on do.codigo=io.codigo    
	 inner join vendedor v 
		on v.codigo=do.codvendedor    
	 inner join lojas l 
		on l.codigo=do.loja    
	 where do.recebido='N' and    
datediff(hh,    
 cast( cast(datepart(mm,do.data) as varchar(2)) +'/' +    
 cast(datepart(dd,do.data) as varchar(2)) +'/' +    
 cast(datepart(yy,do.data) as varchar(4)) +' ' +    
 cast(datepart(hh,do.hora) as varchar(2)) +':' +    
 cast(datepart(mi,do.hora) as varchar(2)) as datetime) , getdate()) <=l.HorasEmReserva or    
 isnull(do.CodigoGerenteManteveReserva,0)>0      

  group by do.codigo,do.data,v.nome,io.codprod,io.idunico   

