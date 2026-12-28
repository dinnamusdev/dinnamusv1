
BEGIN TRANSACTION

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-180706.2'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
 

DECLARE @CODIGO INT, @CONTROLECX VARCHAR(20) , @CODCAIXA INT , @OBJETOCAIXA INT
DECLARE LISTA CURSOR FOR 
SELECT CODIGO,CONTROLECX,CODCAIXA,OBJETOCAIXA FROM DADOSORC WHERE RECEBIDO='S'

OPEN LISTA

FETCH NEXT FROM LISTA
INTO @CODIGO,@CONTROLECX,@CODCAIXA,@OBJETOCAIXA

WHILE @@FETCH_STATUS=0
BEGIN
PRINT 'Atualizando venda ' + cast(@codigo as varchar(10))
UPDATE PAGTOoRC SET CONTROLECX=@CONTROLECX,OBJETOCAIXA=@OBJETOCAIXA,CODCAIXA=@CODCAIXA 
WHERE CODIGO=@CODIGO	
PRINT 'Venda ' + cast(@codigo as varchar(10)) + ' Atualizada com sucesso !!!!'

FETCH NEXT FROM LISTA
INTO @CODIGO,@CONTROLECX,@CODCAIXA,@OBJETOCAIXA

		
END
CLOSE LISTA
DEALLOCATE LISTA
 
 


COMMIT TRAN


--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'