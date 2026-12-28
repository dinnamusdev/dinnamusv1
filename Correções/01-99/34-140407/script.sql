
use principal
go



declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-140407'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
 
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	ALTER TABLE DADOSTRANSF ADD LocalEstoqueDestino  smallint null

	ALTER TABLE ITENSMOVTRANS ADD idLote  varchar(20) null
	

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   --insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'


end





--delete from blv_dti where idScriptAtualizacao ='1.1-DTI-180706'


