--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'PagtoPed') AND (syscolumns.name = 'VencimentoInicial')
) =0
   
 ALTER TABLE PagtoPed ADD VencimentoInicial datetime NULL 
GO

--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'PagtoPed') AND (syscolumns.name = 'IntervaloEntreParcela')
) =0
   
 ALTER TABLE PagtoPed ADD IntervaloEntreParcela int NULL 
GO


--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'PagtoPed') AND (syscolumns.name = 'NumeroDeParcelas')
) =0
   
 ALTER TABLE PagtoPed ADD NumeroDeParcelas int NULL 
GO


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'DadosMoviEstoque') AND (syscolumns.name = 'NumeroCompra')
) =0
   
 ALTER TABLE DadosMoviEstoque ADD NumeroCompra bigint NULL 
GO

----------**************************  ACELERADORES DE BUSCA
if  (select count(*) from sysindexes where name='IX_DadosMoviEstoque_CodTrans_CodMov')=0
CREATE  INDEX [IX_DadosMoviEstoque_CodTrans_CodMov] ON [dbo].[DadosMoviEstoque]([codigotransferencia], [codmov]) ON [PRIMARY]
GO

if  (select count(*) from sysindexes where name='IX_DadosMoviEstoque_CodigoVenda_CodMov')=0
 CREATE  INDEX [IX_DadosMoviEstoque_CodigoVenda_CodMov] ON [dbo].[DadosMoviEstoque]([codigovenda], [codmov]) ON [PRIMARY]
GO

if  (select count(*) from sysindexes where name='IX_DadosMoviEstoque_NumeroCompra_CodMov')=0
 CREATE  INDEX [IX_DadosMoviEstoque_NumeroCompra_CodMov] ON [dbo].[DadosMoviEstoque]([NumeroCompra], [codmov]) ON [PRIMARY]
GO


 