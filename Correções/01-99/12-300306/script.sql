
use principal
go
If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-300306' )  >0 
   begin	
      print 'Script 1.1-DTI-300306 ja executado neste banco'
      return     
   end
else
   begin
	 IF ( SELECT     COUNT(*) AS Expr1 FROM         sysobjects INNER JOIN syscolumns ON sysobjects.id = syscolumns.id
	     WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'PermitirVendaCrediarioEmAtraso')
	) =0
	 ALTER TABLE lojas ADD PermitirVendaCrediarioEmAtraso bit  null
	
 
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
					   (@codusuario,'Autorizar Venda com Crediario em Atraso',@loja +'.6.15','N','VendaCredAtraso')
		
	
		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Autorizar Venda com Crediario em Atraso','6.15','VendaCredAtraso')
	
	
	
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
	If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-300306' )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-300306',getdate(),'FERNANDO')

end


