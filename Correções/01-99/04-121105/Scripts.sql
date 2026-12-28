--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'CADPRODUTO') AND (syscolumns.name = 'LOCALIZACAO')
) =0
   
 ALTER TABLE CADPRODUTO ADD LOCALIZACAO VARCHAR(20) NULL 
GO


