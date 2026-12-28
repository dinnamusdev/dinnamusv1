-- Obs Executar o script2 para concluir a atualização

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-240508.1'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	-- 0 : Senha / 1 : Biometria / 2 : Senha + Biometria
	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='Lojas' and sc.name='TipoIdentificacaoVendedor')=0

		alter table Lojas add TipoIdentificacaoVendedor int null


	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='Lojas' and sc.name='TipoIdentificacaoUsuario')=0

		alter table Lojas add TipoIdentificacaoUsuario int null
		 

	COMMIT TRAN

end
GO
--delete from blv_dti where idScriptAtualizacao='1.1-DTI-240508.1'

