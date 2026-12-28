

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-280408.1'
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


	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='DadosOrc' and sc.name='ImpressoCotacao')=0

		alter table DadosOrc add ImpressoCotacao int null
	

	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='DadosOrc' and sc.name='ImpressoVenda')=0

		alter table DadosOrc add ImpressoVenda int null
	


	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	while @@fetch_status=0
	begin
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='PermitirReimp_Cotacao')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Possibilita usuário reimprimir nota cotação',@loja +'.3.41','N','PermitirReimp_Cotacao')


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='PermitirReimp_Cotacao')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Possibilita usuário reimprimir nota cotação','3.41','PermitirReimp_Cotacao')


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-120308.1'

