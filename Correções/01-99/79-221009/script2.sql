DROP PROC CalcularPontuacao
GO 
Create Procedure CalcularPontuacao

@CodigoVenda bigint,
@ValorPontuacao money output

as


declare @TotalVenda money

select @TotalVenda=round(sum(p.valor) *  isnull(l.percentualbonus,0)/100,2)
			from pagtoorc p with(nolock)
				inner join dadosorc d with(nolock)
					on d.codigo=p.codigo				
				inner join lojas l with(nolock)
					on l.codigo=d.loja
				 where p.codigo=@CodigoVenda
	group by d.codigo,l.percentualbonus






