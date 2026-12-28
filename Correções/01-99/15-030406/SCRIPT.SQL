
use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-030406'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---
	----------------------------------
	--  ( INCLUSAO PERFIL DE ACESSO ) -
	----------------------------------
	
	declare @codusuario int, @loja varchar(1)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario, LEFT(nivel, 1) AS Loja
	FROM         AcessoUsuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	
	while @@fetch_status=0
	begin
			
		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Relatorio de Liquidez do Crediario',@loja +'.6.16','N','LiquidezCrediario')
		
	
		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Relatorio de Liquidez do Crediario','6.16','LiquidezCrediario')



   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---

	
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


