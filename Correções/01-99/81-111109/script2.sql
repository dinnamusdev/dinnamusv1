CREATE procedure ProdutosNaoContados (@cListaDeInventarios varchar(1000))

as


select cp.codigo,cp.nome,cp.grupo,g.descricao ,ig.chaveunica,ig.codbarraint,ig.cor,ig.tamanho,ig.referencia,ig.estoqueinicial,f.nomefilial,ef.codigofilial,ef.estoque
	from cadproduto cp
		inner join itensgradeproduto ig
			on ig.codigo=cp.chaveunica
		inner join estoquefilial ef
			on ef.codigoproduto=ig.chaveunica
		inner join filial f
			on f.codigofilial=ef.codigofilial
		left outer join grupo g
			on g.codigo=cp.grupo and g.loja=cp.loja

	
	where not ig.chaveunica in (
select ii.codigo
	from dadosinvent di
		inner join itensinvent ii
			on di.codigo=ii.codigoinventario
	where cast(di.codigo as varchar) in (@cListaDeInventarios)
)





GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

