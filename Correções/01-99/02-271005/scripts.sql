------------------------------/
--- ATUALIZACAO DA TABELA DADOSPED
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'DADOSPED') AND (syscolumns.name = 'valorIPI')
) =0
ALTER TABLE DADOSPED ADD valorIPI MONEY NULL
go  


-----------------------------------------------------------------------
-- CORREÇÃO DO CALCULO DO PREÇO SUGERIDO COM BASE NO PRECO DA NOTA
------------------------------------------------------------------------



if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Calculo_preco_venda]') and OBJECTPROPERTY(id, N'IsView') = 1)
drop view [dbo].[Calculo_preco_venda]
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE VIEW dbo.Calculo_preco_venda
AS
SELECT DISTINCT 
                      dbo.dadosPed.nrnota AS NumeroNota, dbo.cadproduto.Codigo, dbo.itensgradeproduto.chaveunica, dbo.ItensPed.descricao, 
                      dbo.ItensPed.preco AS [Preco de Compra], dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) AS ICM, dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) AS IPI, 
                      dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) / dbo.ItensPed.quantidade AS Frete, 
                      dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) AS Seguro, dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Outras Despesas], (dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (dbo.cadproduto.margemdelucro / 100) AS Lucro, 
                      dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) AS [Preco de Custo], 
                      dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + (dbo.ItensPed.preco + dbo.ItensPed.preco * (dbo.ItensPed.icms / 100) + dbo.ItensPed.preco * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (dbo.cadproduto.margemdelucro / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Preço de Venda Sugerido], dbo.PrecoFinal.preco AS [Preço Final], dbo.ItensPed.idunico AS CodigoItemNota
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


-----------------------------------------------------------------------
-- CORREÇÃO DO CALCULO DO PREÇO SUGERIDO COM BASE NO PRECO DO PEDIDO
------------------------------------------------------------------------

 
if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Calculo_preco_venda_pelo_pedido]') and OBJECTPROPERTY(id, N'IsView') = 1)
drop view [dbo].[Calculo_preco_venda_pelo_pedido]
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE VIEW dbo.Calculo_preco_venda_pelo_pedido
AS
SELECT DISTINCT 
                      dbo.dadosPed.nrnota AS NumeroNota, dbo.cadproduto.Codigo, dbo.itensgradeproduto.chaveunica, dbo.ItensPed.descricao, 
                      dbo.itensped.precoped AS [Preco de Compra], dbo.itensped.precoped * (dbo.ItensPed.icms / 100) AS ICM, dbo.itensped.precoped * (dbo.ItensPed.ipi / 100) AS IPI, 
                      dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) / dbo.ItensPed.quantidade AS Frete, 
                      dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) AS Seguro, dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Outras Despesas], (dbo.itensped.precoped + dbo.itensped.precoped * (dbo.ItensPed.icms / 100) + dbo.itensped.precoped * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (dbo.cadproduto.margemdelucro / 100) AS Lucro, 
                      dbo.itensped.precoped + dbo.itensped.precoped * (dbo.ItensPed.icms / 100) + dbo.itensped.precoped * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) AS [Preco de Custo], 
                      dbo.itensped.precoped + dbo.itensped.precoped * (dbo.ItensPed.icms / 100) + dbo.itensped.precoped * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + (dbo.itensped.precoped + dbo.itensped.precoped * (dbo.ItensPed.icms / 100) + dbo.itensped.precoped * (dbo.ItensPed.ipi / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlfrete / dbo.dadosPed.vlrtotalnr) 
                      / dbo.ItensPed.quantidade + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr)) * (dbo.cadproduto.margemdelucro / 100) 
                      + dbo.ItensPed.total * (dbo.dadosPed.vlseguro / dbo.dadosPed.vlrtotalnr) + dbo.ItensPed.total * (dbo.dadosPed.vlout / dbo.dadosPed.vlrtotalnr) 
                      AS [Preço de Venda Sugerido], dbo.PrecoFinal.preco AS [Preço Final], dbo.ItensPed.idunico AS CodigoItemNota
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

