SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

ALTER   VIEW dbo.Calculo_preco_venda
AS
SELECT DISTINCT 
                      dbo.dadosPed.nrnota AS NumeroNota, dbo.cadproduto.Codigo, dbo.itensgradeproduto.chaveunica, dbo.ItensPed.descricao, 
                      dbo.ItensPed.preco AS [Preco de Compra], dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) AS ICM, dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) AS IPI, 
                      dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / dbo.dadosPed.vlrtotalnr) / dbo.ItensPed.quantidade AS Frete, 
                      dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) AS Seguro, dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Outras Despesas], (dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END ELSE 0 END / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (dbo.cadproduto.margemdelucro / 100) AS Lucro, 

                      dbo.ItensPed.preco + 
			dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) +
	  	        dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) + 
			dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / dbo.dadosPed.vlrtotalnr)  / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) AS [Preco de Custo], 

                      dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + (dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (CASE WHEN isnull(TipoFrete,0)=1 THEN dbo.dadosPed.vlfrete ELSE 0 END / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (
				dbo.cadproduto.margemdelucro  
			/ 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Preço de Venda Sugerido], dbo.PrecoFinal.preco AS [Preço Final], dbo.ItensPed.idunico AS CodigoItemNota,

						dbo.ItensPed.preco   * (1+(dbo.cadproduto.margemdelucro / 100)) AS LucroSobreCompra,
		 dbo.cadproduto.margemdelucro Percentual_Margem_Lucro,
		dbo.precofinal.perclucro PercLucroInformado
FROM         dbo.cadproduto INNER JOIN
                      dbo.itensgradeproduto ON dbo.cadproduto.chaveunica = dbo.itensgradeproduto.codigo INNER JOIN
                      dbo.dadosPed INNER JOIN
                      dbo.ItensPed ON dbo.dadosPed.codigo = dbo.ItensPed.codigo ON dbo.itensgradeproduto.chaveunica = dbo.ItensPed.codprod LEFT OUTER JOIN
                      dbo.PrecoFinal ON dbo.ItensPed.codigo = dbo.PrecoFinal.nota AND dbo.ItensPed.codprod = dbo.PrecoFinal.CodigoProduto






GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

