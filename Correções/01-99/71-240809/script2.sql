ALTER      VIEW dbo.Calculo_preco_venda
		AS
		SELECT DISTINCT    dbo.dadosPed.nrnota AS NumeroNota, dbo.cadproduto.Codigo, dbo.itensgradeproduto.chaveunica, dbo.ItensPed.descricao, 
		                     (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) AS [Preco de Compra], 
				     (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.icms / 100) AS ICM, 
				     (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.ipi / 100) AS IPI, 
		                      dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END /(select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo)) / dbo.ItensPed.quantidade AS Frete, 
		                      (dbo.ItensPed.total * (dbo.dadosPed.vlseguro / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo)))/dbo.itensped.quantidade AS Seguro,
				      (dbo.ItensPed.total * (dbo.dadosPed.vlout / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo)  ))/dbo.itensped.quantidade AS [Outras Despesas], 
				      (
  					 (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.icms / 100) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.ipi / 100) 
		                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END ELSE 0 END / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo)) 
		                      / dbo.ItensPed.quantidade + (dbo.ItensPed.total * (dbo.dadosPed.vlseguro / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade 
		                      + ((dbo.ItensPed.total * (dbo.dadosPed.vlout / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) )))/dbo.itensped.quantidade) * (dbo.cadproduto.margemdelucro / 100
				      )  - dbo.ItensPed.total * (dbo.dadosPed.desconto / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) )  AS Lucro, 
		                      (
					dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.icms / 100) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.ipi / 100) 
		                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ) 
		                      / dbo.ItensPed.quantidade + (dbo.ItensPed.total * (dbo.dadosPed.vlseguro / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/ dbo.itensped.quantidade
		                      + (dbo.ItensPed.total * (dbo.dadosPed.vlout / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) )/dbo.itensped.quantidade
				      ) - (dbo.ItensPed.total * (dbo.dadosPed.desconto / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade AS [Preco de Custo], 
		                      (
					dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade
				      ) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.icms / 100) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.ipi / 100) 
		                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ) 
		                      / dbo.ItensPed.quantidade + ((dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.icms / 100) + (dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade) * (dbo.ItensPed.ipi / 100) 
		                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ) 
		                      / dbo.ItensPed.quantidade + (dbo.ItensPed.total * (dbo.dadosPed.vlseguro / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade 
		                      + ((dbo.ItensPed.total * (dbo.dadosPed.vlout / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) )))/dbo.itensped.quantidade) * (dbo.cadproduto.margemdelucro  / 100)  + ((dbo.ItensPed.total * (dbo.dadosPed.vlseguro / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade) + ((dbo.ItensPed.total * (dbo.dadosPed.vlout / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade)  - ((dbo.ItensPed.total * (dbo.dadosPed.desconto / (select sum(it2.total) from itensped it2  where it2.codigo=dadosped.codigo) ))/dbo.itensped.quantidade)
		                      AS [Preço de Venda Sugerido], 
				      dbo.PrecoFinal.preco AS [Preço Final], 
				      dbo.ItensPed.idunico AS CodigoItemNota,
			             (
					dbo.ItensPed.preco - isnull(dbo.itensped.descv,0)/dbo.itensped.quantidade)   * (1+(dbo.cadproduto.margemdelucro / 100)
				     ) AS LucroSobreCompra,
	     			    dbo.cadproduto.margemdelucro Percentual_Margem_Lucro,
				    dbo.precofinal.perclucro PercLucroInformado,
				    (dbo.ItensPed.total * (dbo.dadosPed.percdesc / 100))/dbo.itensped.quantidade DescontoNota,
				dbo.precofinal.Atualizar
				

		FROM         dbo.cadproduto INNER JOIN
		                      dbo.itensgradeproduto ON dbo.cadproduto.chaveunica = dbo.itensgradeproduto.codigo INNER JOIN
		                      dbo.dadosPed INNER JOIN
		                      dbo.ItensPed ON dbo.dadosPed.codigo = dbo.ItensPed.codigo ON dbo.itensgradeproduto.chaveunica = dbo.ItensPed.codprod LEFT OUTER JOIN
		                      dbo.PrecoFinal ON dbo.ItensPed.codigo = dbo.PrecoFinal.nota AND dbo.ItensPed.codprod = dbo.PrecoFinal.CodigoProduto
	