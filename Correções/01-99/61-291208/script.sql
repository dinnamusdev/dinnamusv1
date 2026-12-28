-- Obs Executar o script2 para concluir a atualização

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-291208.1'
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
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='PagtoPed' and lower(column_name)='TipoRecebimento')=0 
   	   alter table PagtoPed add TipoRecebimento int null
	-- 0 : Nota
	-- 1 : Frete
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='ParcPed' and lower(column_name)='TipoRecebimento')=0 
  	  alter table ParcPed add TipoRecebimento int null
	-- 0 : Nota
	-- 1 : Frete
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='DadosPed' and lower(column_name)='TipoFrete')=0 
	alter table DadosPed add TipoFrete int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='DadosPed' and lower(column_name)='CredorFrete')=0 
	alter table dadosped add CredorFrete int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='fornecedores' and lower(column_name)='transportadora')=0 
	alter table fornecedores add transportadora bit null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='precofinal' and lower(column_name)='percLucro')=0 
	alter table precofinal add percLucro money null

	declare @pk int
	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	while @@fetch_status=0
	begin
		exec novocodigotabela 'acessousuario', @pk OUTPUT	
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Transportadoras')=0
		begin
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Cadastro de Transportadoras',@loja +'.1.19','N','Transportadoras')
		end


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='Transportadoras')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Cadastro de Transportadoras','1.19','Transportadoras')


	


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-120308.1'

--select *  into Transportadoras from fornecedores

