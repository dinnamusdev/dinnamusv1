BEGIN TRANSACTION

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-170807'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	
	--------------------------------------------------------------------
	--  ( INCLUSAO PERFIL DE ACESSO E MODIFICAÇÃO DE PERFIL EXISTENTE) 
	--------------------------------------------------------------------

	alter table lojas add ArquivoComprovanteCotacao varchar(100)  null
	alter table lojas add ArquivoComprovanteOrcamento varchar(100)  null
	alter table lojas add ArquivoComprovanteVenda varchar(100)  null
	alter table lojas add UltimoCampoGridCotOrcVenda varchar(50)  null


	alter table fornecedores add email varchar(100)
	alter table fornecedores add homepage varchar(100)
	alter table fornecedores add obs varchar(500)
	alter table fornecedores add fantasia varchar(100)
	
	alter table baixarec add desconto money null
	
	alter table dadosorc add SetorEntrega_Resp int null
	alter table dadosorc add SetorEntrega_Conf int null
	alter table dadosorc add SetorEntrega_Entregador int null
	alter table dadosorc add SetorEntrega_DataHoraEntrega datetime null
	
	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	
	while @@fetch_status=0
	begin
		PRINT 'usuario ' + cast(@codusuario as varchar)
		print 'loja'  + cast(@loja as varchar)

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Entregador')=0
  		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Entregar mercadoria(Delivary) - Setor Entrega',@loja +'.5.28','N','Entregador')


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Conferente')=0
  		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Conferir mercadoria - Setor Entrega',@loja +'.5.29','N','Conferente')

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='RespSetorEntrega')=0
  		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Responsável Setor Entrega',@loja +'.5.30','N','RespSetorEntrega')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	if (select count(*) from modulosdisponiveis where  opcaomenu='Entregador')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Entregar mercadoria(Delivary) - Setor Entrega','5.28','Entregador')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Conferente')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Conferir mercadoria - Setor Entrega','5.29','Conferente')


	if (select count(*) from modulosdisponiveis where  opcaomenu='RespSetorEntrega')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Responsável Setor Entrega','5.30','RespSetorEntrega')
	

	alter table vendedor add Endereco varchar(200) NULL
	alter table vendedor add Cidade varchar(100) NULL
	alter table vendedor add Bairro varchar(100) NULL
	alter table vendedor add Estado varchar(2) NULL
	alter table vendedor add CEP varchar(12) NULL
	alter table vendedor add Telefone varchar(200) NULL
	alter table vendedor add RG varchar(20) NULL
	alter table vendedor add CPF varchar(20) NULL
	alter table vendedor add CTPS varchar(20) NULL
	alter table vendedor add DATA_ADMISSAO DATETIME NULL
	alter table vendedor add DATA_NASCIMENTO DATETIME NULL
	alter table vendedor add SEXO varchar(1) NULL
	alter table vendedor add PSEUDONIMO varchar(50) NULL



	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'
end


COMMIT TRAN
GO
update lojas set UltimoCampoGridCotOrcVenda ='QUANTIDADE'
GO



