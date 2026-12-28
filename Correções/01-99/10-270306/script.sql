use principal
go

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'TabelaPrecoPadraoClienteCheckOut')
) =0
 ALTER TABLE lojas ADD TabelaPrecoPadraoClienteCheckOut smallint  NULL 
 GO


