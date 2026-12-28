

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-200606'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'Lojas') AND (syscolumns.name = 'PrecoRegistrarCompra')
	) =0
	 ALTER TABLE Lojas ADD PrecoRegistrarCompra int  null 
	

	
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


