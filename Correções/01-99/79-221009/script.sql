-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-221009.1'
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
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='codigocartaofidelidade')=0 
	  alter table dadosorc add codigocartaofidelidade varchar(20)

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='pontuacaovenda')=0 
	  alter table dadosorc add pontuacaovenda money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='pontuacaoatual')=0 
	  alter table dadosorc add pontuacaoatual money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='pontuacaoresgate')=0 
	  alter table dadosorc add pontuacaoresgate money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='pontuacao')=0 
	  alter table clientes add pontuacao money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='statuscartao')=0 
	  alter table clientes add statuscartao int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='obsstatuscartao')=0 
	  alter table clientes add obsstatuscartao varchar(1000) null

	--- 0 normal
	--- 1 cancelado

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nomecartaofidelidade')=0 
	  alter table lojas add nomecartaofidelidade varchar(100) null



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='percentualbonus')=0 
	  alter table lojas add percentualbonus money null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='percentualdesconto')=0 
	  alter table lojas add percentualdesconto money null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='limitebonus')=0 
	  alter table lojas add limitebonus money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes_cartao_resgate')=0 
	exec('CREATE TABLE [CLIENTES_CARTAO_RESGATE] (
		[id] [int] IDENTITY (1, 1) NOT NULL ,
		[Cliente] [int] NULL ,
		[Data] [smalldatetime] NULL ,
		[Valor] [money] NULL ,
		[Caixa] [int] NULL ,
		[Autorizado] [int] NULL ,
		CONSTRAINT [PK_clientes_cartao_resgate] PRIMARY KEY  CLUSTERED 
		(
			[id]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_clientes_cartao_resgate_CLIENTES] FOREIGN KEY 
		(
			[Cliente]
		) REFERENCES [CLIENTES] (
			[idunico]
		)
	) ON [PRIMARY]')
	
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
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.Consultar')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - CONSULTAR',@loja +'.3.53','N','Fid.Consultar')
		end

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.Resgate')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - RESGATE',@loja +'.3.54','N','Fid.Resgate')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.Cadastro')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - CADASTRO',@loja +'.3.55','N','Fid.Cadastro')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.Alterar')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - ALTERAR',@loja +'.3.56','N','Fid.Alterar')

		end

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.Cancelar')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - CANCELAR',@loja +'.3.57','N','Fid.Cancelar')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.AltPont')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - ALTERAR PONTUAÇÃO',@loja +'.3.58','N','Fid.AltPont')
		end

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.EscCartao')=0
		begin 
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - ESCOLHER CARTAO',@loja +'.3.59','N','Fid.EscCartao')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='Fid.VdaAcimaLmt')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'CARTAO FIDELIDADE - VENDER ACIMA DO LIMITE',@loja +'.3.60','N','Fid.VdaAcimaLmt')
		end


		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.Consultar')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - CONSULTAR','3.53','Fid.Consultar')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.Resgate')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - RESGATE','3.54','Fid.Resgate')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.Cadastro')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - CADASTRO','3.55','Fid.Cadastro')



	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.Alterar')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - ALTERAR','3.56','Fid.Alterar')

	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.Cancelar')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - CANCELAR','3.57','Fid.Cancelar')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.AltPont')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - ALTERAR PONTUAÇÃO','3.58','Fid.AltPont')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.EscCartao')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - ESCOLHER CARTÃO','3.59','Fid.EscCartao')


	if (select count(*) from modulosdisponiveis where  opcaomenu='Fid.VdaAcimaLmt')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CARTAO FIDELIDADE - VENDA ACIMA DO LIMITE','3.60','Fid.VdaAcimaLmt')


	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end



--SELECT * FROM modulosdisponiveis where descricao like 'CARTAO F%'

--delete from blv_dti where idScriptAtualizacao='1.1-DTI-221009.1'