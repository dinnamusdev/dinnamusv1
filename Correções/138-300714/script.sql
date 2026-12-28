-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-138-300714'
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

	
	 declare @pk int	
	declare @codusuario int, @loja varchar(2)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
	FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	declare @pk_final varchar(20)	
	while @@fetch_status=0
	begin

		exec novocodigotabela 'acessousuario', @pk OUTPUT	
		SET @pk_final = cast(@loja as varchar) + '0' + cast(@pk as varchar)
		print @pk_final

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='CancelarTroca')=0
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk_final ,@codusuario,'TROCA - Cancelar troca',@loja +'.3.74','N','CancelarTroca')
		
		

		exec novocodigotabela 'acessousuario', @pk OUTPUT
		SET @pk_final = cast(@loja as varchar) + '0' + cast(@pk as varchar)	
		print @pk_final
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='MovEstTelaTroca')=0
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk_final,@codusuario,'TROCA - Movimentar Estoque na Tela de Troca',@loja +'.3.75','N','MovEstTelaTroca')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario
	
	if (select count(*) from modulosdisponiveis where  opcaomenu='CancelarTroca')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('TROCA - Cancelar Troca','3.74','CancelarTroca')

	if (select count(*) from modulosdisponiveis where  opcaomenu='MovEstTelaTroca')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('TROCA - Movimentar Estoque na Tela de Troca','3.75','MovEstTelaTroca')


	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='codigotroca' and 
		lower(table_name)='dadosmoviestoque')=0 
	begin
		alter table dadosmoviestoque add codigotroca bigint null
	end

	if(select count(*) from INFORMATION_SCHEMA.tables where
			lower(table_name)='off_troca')=0 
	begin
	CREATE TABLE [off_troca] (
		[Id] [bigint] NOT NULL ,
		[data] [smalldatetime] NULL ,
		[IDCliente] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[NomeCliente] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Obs] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[Atendente] [int] NULL ,
		[Usuario] [int] NULL ,
		[Status] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
		[CodigoVendaCreditada] [bigint] NULL ,
		[seq] [int] NULL ,
		[sinc] [bit] NULL ,
		[ultimamodificacao] [datetime] NULL ,
		[estoque] [bit] NULL ,
		CONSTRAINT [PK_off_troca] PRIMARY KEY  CLUSTERED 
		(
			[Id]
		)  ON [PRIMARY] 
	) ON [PRIMARY]
	end

	if(select count(*) from INFORMATION_SCHEMA.tables where
				lower(table_name)='off_trocaitens')=0 
	begin
	CREATE TABLE [off_trocaitens] (
		[idunico] [bigint] NOT NULL ,
		[codigo] [bigint] NOT NULL ,
		[codprod] [int] NULL ,
		[descricao] [nvarchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[codmov] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[nomemov] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[tipomov] [nvarchar] (1) COLLATE Latin1_General_CI_AS NULL ,
		[data] [smalldatetime] NULL ,
		[quantidade] [money] NULL ,
		[preco] [money] NULL ,
		[total] [money] NULL ,
		[codcor] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[codtam] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[ref] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[descp] [money] NULL ,
		[descv] [money] NULL ,
		[tipodesc] [nvarchar] (1) COLLATE Latin1_General_CI_AS NULL ,
		[precooriginal] [money] NULL ,
		[nomecor] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[icms] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[unidade] [nvarchar] (10) COLLATE Latin1_General_CI_AS NULL ,
		[loja] [int] NULL ,
		[vendedor] [int] NULL ,
		[nomevendedor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
		[docgerado] [int] NULL ,
		[permitidoDesconto] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
		[CUSTO] [int] NULL ,
		[TABELA] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[nome_impresso] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[LIQUIDO] [money] NULL ,
		[IMPRESSO] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
		[st] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
		[descrateio] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
		[codaliquota] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
		[aliquota] [money] NULL ,
		[IDLOTE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
		[DescontoLiberado] [money] NULL ,
		[CodigoUsuarioAutorizouTroca] [int] NULL ,
		[SEQ] [int] NULL ,
		[PercIPI] [money] NULL ,
		[ValorIPI] [money] NULL ,
		[SituacaoTributariaDesc] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		[ValorIcms] [money] NULL ,
		[BaseCalcValorIcms] [money] NULL ,
		[ValorIcmsSubst] [money] NULL ,
		[BaseCalcValorIcmsSubst] [money] NULL ,
		[ultimamodificacao] [datetime] NULL ,
		[ncm] [varchar] (8) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_off_trocaitens] PRIMARY KEY  CLUSTERED 
		(
			[idunico]
		)  ON [PRIMARY] ,
		CONSTRAINT [FK_off_trocaitens_off_troca] FOREIGN KEY 
		(
			[codigo]
		) REFERENCES [off_troca] (
			[Id]
		) ON DELETE CASCADE 
	) ON [PRIMARY]
	end
	/**** INICIO DA ALTERAÇÃO DO ORIGINAL****/
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='codigotroca' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add codigotroca bigint null
	end

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
		where lower(column_name)='creditotroca' and 
		lower(table_name)='off_dadosultimavenda')=0 
	begin
		alter table off_dadosultimavenda add creditotroca float null
	end
	/**** FIM DA ALTERAÇÃO DO ORIGINAL****/
	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-138-300714'

