create Procedure CalcularComissaoPorFaixa
@dDataInicial smalldatetime,@dDataFinal smalldatetime

as

select v.chaveunica,v.codigo,v.nome , sum(p.valor) ValorVendido, 
	(
	select Percentual  from Vendedor_FaixaComissao vfc 	
		where 	sum(p.valor) >=isnull(vfc.ValorInicial,0) and 
			sum(p.valor) <=isnull(vfc.ValorFinal,0) and
			vfc.CodigoVendedor=v.chaveunica	 
	)  PercentualComissao,
	round(sum(p.valor) *
	(
	select Percentual  from Vendedor_FaixaComissao vfc 	
		where 	sum(p.valor) >=isnull(vfc.ValorInicial,0) and 
			sum(p.valor) <=isnull(vfc.ValorFinal,0) and
			vfc.CodigoVendedor=v.chaveunica	 
	)/100,2)  ValorComissao
	from dadosorc d
		inner join pagtoorc p
			on p.codigo=d.codigo
		inner join vendedor v
			on v.codigo = d.codvendedor
	where d.recebido='S' and d.data>=@dDataInicial and d.data<=@dDataFinal	
	group by v.chaveunica, v.codigo,v.nome 