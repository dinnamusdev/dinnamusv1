SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO



ALTER  proc MovimentarEstoque
@codprod as bigint,
@filial as int,
@quantidade as money,
@tipomov varchar(1)

as

SET TRANSACTION ISOLATION LEVEL SERIALIZABLE 
BEGIN TRAN
	
declare @estoque as money

select @estoque=isnull(estoque,0) from estoquefilial (updlock) where codigofilial=@filial and codigoproduto=@codprod

set @estoque= @estoque + (@quantidade *  (case when @tipomov='S' then -1 else 1 end))

update estoquefilial set estoque=@estoque where  codigofilial=@filial and codigoproduto=@codprod

COMMIT

GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

