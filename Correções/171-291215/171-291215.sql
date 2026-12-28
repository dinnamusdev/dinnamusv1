-- DINNAMUS UPDATE 171-291215
declare @dif float
declare @total_liq_distribuido_itens float
declare @total_liq_corrigido_itens float
declare @total_bruto_itens float
declare @codigo  bigint
declare @valor  float
declare @totalbruto  float
declare @rateio float
declare lista cursor for
SELECT d.CODIGO,d.VALOR,d.totalbruto
/*,(select sum(i.liquido) from itensorc i where i.codigo=d.codigo)*/
FROM DADOSORC d
WHERE 
d.RECEBIDO='S'  and 
d.VALOR<> (select sum(i.liquido) from itensorc i where i.codigo=d.codigo) and 
pdv>0


open lista 
while 1=1
begin

fetch next from lista
into @codigo,@valor,@totalbruto

if @@fetch_status<>0
break
print '----------'
print cast(@codigo as varchar)
print cast(@valor as varchar)
print cast(@totalbruto as varchar)
if @totalbruto=0 
begin
  set @totalbruto=1
end
set @rateio =@valor/@totalbruto
print 'Rateio ' + cast(@rateio as varchar)
select @total_bruto_itens =sum(i.total) from itensorc i where i.codigo=@codigo
print 'Total Bruto Itens         ' +cast(@total_bruto_itens as varchar)

update itensorc set liquido = round(total *@rateio,2) where codigo=@codigo

select @total_liq_distribuido_itens =sum(i.liquido) from itensorc i where i.codigo=@codigo
print 'Total distrib Itens      ' +cast(@total_liq_distribuido_itens as varchar)
set @dif =@valor - @total_liq_distribuido_itens

print 'Diferença ' + cast(@dif as varchar)

update itensorc set liquido = round(liquido + @dif,2) where codigo =@codigo
and idunico in
(select top 1 idunico from itensorc where codigo=@codigo)

select @total_liq_distribuido_itens =sum(i.liquido) from itensorc i where i.codigo=@codigo

print 'Total distrib Itens apos Dif  ' +cast(@total_liq_distribuido_itens as varchar)




end
close lista
deallocate lista

/*
select * from dadosorc where codigo=10480291

select * from itensorc where codigo=10480291

select * from dadosmoviestoque where codigovenda=10480291*/