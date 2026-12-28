 
 
--------------------------------------------------------------------
--  ( ATUALIZACAO DO CAMPO VENCIMENTO NA BAIXA DO CREDIARIO )
--------------------------------------------------------------------
BEGIN TRANSACTION

declare @CODIGO_DOC int, @vencimento datetime
declare LISTA_DOCUMENTOS_PAGOS cursor for 
SELECT DISTINCT CODIGO FROM BAIXAREC ORDER BY CODIGO

open LISTA_DOCUMENTOS_PAGOS 

fetch next from LISTA_DOCUMENTOS_PAGOS 
into @CODIGO_DOC


while @@fetch_status=0
begin
	PRINT 'ATUALIZANDO O VENCIMENTO DA BAIXA DOC ' + CAST(@CODIGO_DOC AS VARCHAR) + '.... AGUARDE'		
	set @vencimento = (select vencimento from areceber where codigo= @CODIGO_DOC)

	UPDATE BAIXAREC SET VENCIMENTO=@VENCIMENTO WHERE CODIGO=@CODIGO_DOC

	PRINT 'DOC ATUALIZADO COM SUCESSO'
	PRINT ''
	

	fetch next from LISTA_DOCUMENTOS_PAGOS 
	into @CODIGO_DOC

end

close LISTA_DOCUMENTOS_PAGOS
deallocate LISTA_DOCUMENTOS_PAGOS

IF @@ERROR <> 0 
   COMMIT TRANSACTION
ELSE
   ROLLBACK TRANSACTION

go
 

