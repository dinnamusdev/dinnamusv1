

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-161007'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	BEGIN TRANSACTION
	
	--------------------------------------------------------------------
	--  ( INCLUSAO CAMPO NOVO) 
	--------------------------------------------------------------------
	alter table Lojas add NumeroMaximoDeItensNaVenda int null

	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)



	COMMIT TRAN

	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end




