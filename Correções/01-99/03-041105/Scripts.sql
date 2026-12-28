--*****************************

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'CAIXAS') AND (syscolumns.name = 'gaveta')
) =0
   
 ALTER TABLE CAIXAS ADD gaveta [bit] NULL 
GO

 
