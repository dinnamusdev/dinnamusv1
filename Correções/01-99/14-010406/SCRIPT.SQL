

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-010406'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'TabelaDePreco') AND (syscolumns.name = 'TabelaBase')
	) =0
	 ALTER TABLE TabelaDePreco ADD TabelaBase int  null 
	

	
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


