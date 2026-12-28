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
					   (@codusuario,'Autorizar rec. Crediario abaixo do valor sem Juros',@loja +'.3.12','N','RecCredAbaiVlrSemJuros')
		
		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Liberar Entrada de Estoque - Mov. Estoque',@loja +'.3.13','N','LiberarEntEstoqueMovimentacao')


		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Liberar Saida de Estoque - Mov. Estoque',@loja +'.3.14','N','LiberarSaiEstoqueMovimentacao')
	

		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Relatorio de Detalhes da Venda',@loja +'.3.15','N','DetalhesdasVendas')


		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Relatorio de Venda por Cliente',@loja +'.3.16','N','RelVendaCliente')


		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Autorizado a Baixar documentos do crediario',@loja +'.3.17','N','BaixaDocRecOrc')


		insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
					   (@codusuario,'Autorizar Venda com Crediario em Atraso',@loja +'.3.18','N','VendaCredAtraso')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Autorizar rec. Crediario abaixo do valor sem Juros','3.12','RecCredAbaiVlrSemJuros')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Liberar Entrada de Estoque - Mov. Estoque','3.13','LiberarEntEstoqueMovimentacao')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Liberar Saida de Estoque - Mov. Estoque','3.14','LiberarSaiEstoqueMovimentacao')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Relatorio de Detalhes da Venda','3.15','DetalhesdasVendas')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Relatorio de Venda por Cliente','3.16','RelVendaCliente')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Autorizado a Baixar documentos do crediario','3.17','BaixaDocRecOrc')

	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Autorizar Venda com Crediario em Atraso','3.18','VendaCredAtraso')

   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---



