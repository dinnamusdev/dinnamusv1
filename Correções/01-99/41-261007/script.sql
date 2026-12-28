

use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-261007.1'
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
	

	delete from ConfiguradorLayout_Detail_Grid

	delete from ConfiguradorLayout_Header


	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='lojas' and sc.name='NumeroMaximoItensOrcamento')=0

		ALTER TABLE lojas ADD NumeroMaximoItensOrcamento int null	


	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='lojas' and sc.name='UltimoCampoGridCotOrcVenda')=0

		ALTER TABLE lojas ADD UltimoCampoGridCotOrcVenda varchar(20) null	

	
	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='itensorc' and sc.name='seq')=0

		ALTER TABLE ITENSORC ADD SEQ int null	
	

	
	if (select count(sc.id) from sysobjects so
		inner join syscolumns sc
			on so.id=sc.id
		where so.name='itensdevolvidos' and sc.name='seq')=0

		ALTER TABLE itensdevolvidos ADD SEQ int null	

	if (select count(*) from sysobjects where name='PK_itensorc') =0

		ALTER TABLE [dbo].[itensorc] ADD 
		CONSTRAINT [PK_itensorc] PRIMARY KEY  CLUSTERED 
		(
			[idunico]
		)  ON [PRIMARY] 
	

	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
		while @@fetch_status=0
	begin
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='OrcIncItensAcimaLimite')=0
		    insert into acessousuario (codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@codusuario,'Orçamento-Inclusão de itens acima do limite',@loja +'.3.33','N','OrcIncItensAcimaLimite')

		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	if (select count(*) from modulosdisponiveis where  opcaomenu='OrcIncItensAcimaLimite')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Orçamento-Inclusão de itens acima do limite','3.33','OrcIncItensAcimaLimite')


	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end










