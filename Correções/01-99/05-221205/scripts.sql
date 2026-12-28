--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadosorc') AND (syscolumns.name = 'obs')
) =0
   
 ALTER TABLE dadosorc ADD obs varchar(200) NULL 
GO

 
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'CADPRODUTO') AND (syscolumns.name = 'LOCALIZACAO')
) =0
   
 ALTER TABLE CADPRODUTO ADD lOCALIZACAO varchar(200) NULL 
GO

 
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'viascotacao')
) =0
   
 ALTER TABLE lojas ADD viascotacao smallint NULL 
GO

 
