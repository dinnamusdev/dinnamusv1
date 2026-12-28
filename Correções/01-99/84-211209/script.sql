	-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-211209.1'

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

	-- 0 - Normal ( Saida Origem /Entrada Destino de Estoque + Cadastro + Preços )
	-- 1 - Saida ( Entrada Destino + Cadastro + Preços )
	-- 2 - Somente Cadastro e preços
 
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='codigolojamatriz')=0 
	  alter table lojas add codigolojamatriz int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='dadosfilial')=0 
	  alter table lojas add dadosfilial varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='modulosdisponiveis' and lower(column_name)='acessosomentenamatriz')=0 
	  alter table modulosdisponiveis add acessosomentenamatriz bit null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='pastapadraoenviosinc')=0 
	  alter table lojas add pastapadraoenviosinc varchar(200) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='tempopadraoenvioauto')=0 
	  alter table lojas add tempopadraoenvioauto int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='pastapadraorecebersinc')=0 
	  alter table lojas add pastapadraorecebersinc varchar(200) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='tempopadraoreceberauto')=0 
	  alter table lojas add tempopadraoreceberauto int null

	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='tamanhocodigocliente')=0 
	  alter table lojas add tamanhocodigocliente int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='tiposdepagamentos' and lower(column_name)='usarcnfv')=0 
	  alter table tiposdepagamentos add usarcnfv bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='pagtoorc' and lower(column_name)='usarcnfv')=0 
	  alter table pagtoorc add usarcnfv bit null


	exec('update lojas set tamanhocodigocliente=6')

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='parcorc' and lower(column_name)='loja')=0 
	  alter table parcorc add loja int null


	EXEC('
	CREATE TABLE [SequencialTabelas] (
		[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NOT NULL ,
		[Valor] [bigint] NOT NULL ,
		[Data] [datetime] NULL ,
		CONSTRAINT [PK_NomeTabela] PRIMARY KEY  CLUSTERED 
		(
			[NomeTabela]
		)  ON [PRIMARY] 
	) ON [PRIMARY]')

	drop Procedure NovoCodigoTabela

	exec('
	create Procedure NovoCodigoTabela(@cNomeTabela varchar(100),  @nValor bigint output)
	
	as
	
	SET TRANSACTION ISOLATION LEVEL SERIALIZABLE 
	BEGIN TRAN
	
	
	set @nValor=0
		
	if (select count(*) from SequencialTabelas (updlock) where NomeTabela=@cNomeTabela)=0
		begin
		    set @nValor=1	   	
		    insert into SequencialTabelas(NomeTabela,Valor) values (@cNomeTabela,@nValor)		
		end
	else
		begin
		    select @nValor=isnull(Valor,0) from SequencialTabelas (updlock) where NomeTabela=@cNomeTabela
		    set @nValor=@nValor+1
		    update SequencialTabelas set valor=@nValor where NomeTabela=@cNomeTabela
		end
	
	COMMIT')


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
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='ModifDataDplCli')=0
		begin
	            exec novocodigotabela 'acessousuario', @pk OUTPUT
	 	    print @pk	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Modif. Data/Pagto Duplicata Cliente',@loja +'.3.62','N','ModifDataDplCli')
		end	
		

		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	
	if (select count(*) from modulosdisponiveis where  opcaomenu='ModifDataDplCli')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Modif. Data/Pagto Duplicata Cliente','3.62','ModifDataDplCli')



	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_nome')=0 
	  alter table dadosorc add Entrega_nome varchar(200) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_cpf')=0 
	  alter table dadosorc add Entrega_cpf varchar(20) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_rg')=0 
	  alter table dadosorc add Entrega_rg varchar(20) null
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_endereco')=0 
	  alter table dadosorc add Entrega_Endereco varchar(200) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_bairro')=0 
	  alter table dadosorc add Entrega_bairro varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_cep')=0 
	  alter table dadosorc add Entrega_cep varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_fone')=0 
	  alter table dadosorc add Entrega_fone varchar(100) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_cidade')=0 
	  alter table dadosorc add Entrega_cidade varchar(100) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='entrega_uf')=0 
	  alter table dadosorc add Entrega_uf varchar(2) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='codigoclienteresp')=0 
		  alter table clientes add codigoclienteresp int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixas' and lower(column_name)='tot_suprimento')=0 
		  alter table caixas add tot_suprimento varchar(2) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixas' and lower(column_name)='tot_sangria')=0 
		  alter table caixas add tot_sangria varchar(2) null


	alter table clientes add 
	CONSTRAINT [FK_CLIENTES_CLIENTES] FOREIGN KEY 
	(
	[codigoclienteresp]
	) REFERENCES [CLIENTES] (
	[idunico]
	)



	CREATE TABLE [Sincronismo_DadosFilial] (
		[DadosDaFilial] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
	) ON [PRIMARY]
	GO


	---INSERT INTO Sincronismo_DadosFilial (DadosDaFilial) VALUES ('Q09ESUdPTE9KQToxO0NPRElHT0ZJTElBTDox')

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='fiscal_cfop' and lower(column_name)='isentoicms')=0 
		alter table fiscal_cfop add isentoicms bit null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='parcped' and lower(column_name)='situacaodupl')=0 
		alter table parcped add situacaodupl int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='valortotalnotafiscal')=0 
		alter table dadosorc add valortotalnotafiscal int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='valortotalnotafiscal')=0 
		alter table itensorc add valortotalnotafiscal int null

	COMMIT TRAN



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
		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='CancelarDupl')=0
		begin
                    exec novocodigotabela 'acessousuario', @pk OUTPUT	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Cancelar Duplicata do Cliente',@loja +'.3.63','N','CancelarDupl')
		end


		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='DezfazCancDupl')=0
		begin
                    exec novocodigotabela 'acessousuario', @pk OUTPUT	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Desfazer o cancelamento da Duplicata de Cliente',@loja +'.3.64','N','DezfazCancDupl')
		end

		if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='BloqNotaEdicao')=0
		begin
                    exec novocodigotabela 'acessousuario', @pk OUTPUT	
		    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		    (@pk,@codusuario,'Bloquear edição nota pelo caixa',@loja +'.3.65','N','BloqNotaEdicao')
		end



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario

	
	if (select count(*) from modulosdisponiveis where  opcaomenu='DezfazCancDupl')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Desfazer o cancelamento da Duplicata de Cliente','3.64','DezfazCancDupl')


	if (select count(*) from modulosdisponiveis where  opcaomenu='CancelarDupl')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Cancelar Duplicata do Cliente','3.63','CancelarDupl')

	if (select count(*) from modulosdisponiveis where  opcaomenu='BloqNotaEdicao')=0
	   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('Bloquear edição nota pelo caixa','3.65','BloqNotaEdicao')

CREATE TABLE [cadproduto_unidades] (
	[Codigo] [int] IDENTITY (1, 1) NOT NULL ,
	[Unidade] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_cadproduto_unidades] PRIMARY KEY  CLUSTERED 
	(
		[Codigo]
	)  ON [PRIMARY] 
) ON [PRIMARY]



CREATE TABLE [cadproduto_UnidadesVenda] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[CodigoProduto] [int] NULL ,
	[Unidade] [int] NULL ,
	[Quantidade] [float] NULL ,
	CONSTRAINT [PK_cadproduto_UnidadesVenda] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_cadproduto_UnidadesVenda_cadproduto_unidades] FOREIGN KEY 
	(
		[Unidade]
	) REFERENCES [cadproduto_unidades] (
		[Codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE ,
	CONSTRAINT [FK_itensgradeproduto_UnidadesVenda_itensgradeproduto] FOREIGN KEY 
	(
		[CodigoProduto]
	) REFERENCES [itensgradeproduto] (
		[chaveunica]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
) ON [PRIMARY]

CREATE TABLE [Sincronismo_Agenda] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[HoraAgendaSinc] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[Ativo] [bit] NULL ,
	[Tipo] [int] NULL ,
	[Seg] [bit] NULL ,
	[Ter] [bit] NULL ,
	[Qua] [bit] NULL ,
	[Qui] [bit] NULL ,
	[Sex] [bit] NULL ,
	[Sab] [bit] NULL ,
	[Dom] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_AgendaEnvio] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO


CREATE TABLE [Sincronismo_DadosFilial] (
	[DadosDaFilial] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
GO


CREATE TABLE [Sincronismo_ConfigBasicas] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[LocalPadraoEnvio] [varchar] (2000) COLLATE Latin1_General_CI_AS NULL ,
	[LocalPadraoReceber] [char] (10) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[ReceberAutomatico] [bit] NULL ,
	[EnviarAutomatico] [bit] NULL ,
	CONSTRAINT [PK_Sincronismo_ConfigBasicas] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO




CREATE TABLE [Sincronismo_Envio] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[Data] [datetime] NULL ,
	[Hora] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[LojaOrigem] [int] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_Envio] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO


CREATE TABLE [Sincronismo_Receber] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[DataEnvio] [smalldatetime] NULL ,
	[HoraEnvio] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[DataRecebido] [smalldatetime] NULL ,
	[HoraRecebido] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[LojaOrigem] [int] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[idEnvio] [int] NULL ,
	CONSTRAINT [PK_Sincronismo_Receber] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO




CREATE TABLE [Sincronismo_SpidBloqueados] (
	[Processo] [int] NOT NULL ,
	[Obs] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_Processos] PRIMARY KEY  CLUSTERED 
	(
		[Processo]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO


CREATE TABLE [Sincronismo_Tabelas] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[Ordem] [int] NULL ,
	[NomeTabela] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimaria] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[EnviarDaMatriz] [bit] NULL ,
	[EnviarDaFilial] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_Tabelas] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO

CREATE TABLE [Sincronismo_Agenda_LocaisGravacao] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[idAgenda] [int] NULL ,
	[LocalGravacaoArq] [varchar] (8000) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_Agenda_LocaisGravacao] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO

CREATE TABLE [Sincronismo_Historico] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[Tipo] [int] NULL ,
	[DataAgenda] [smalldatetime] NULL ,
	[HoraAgenda] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[MsgOcorrencias] [varchar] (8000) COLLATE Latin1_General_CI_AS NULL ,
	[Situacao] [varchar] (2000) COLLATE Latin1_General_CI_AS NULL ,
	[DataInicio] [smalldatetime] NULL ,
	[HoraInicio] [varchar] (8) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_Sincronismo_Historico] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
GO







	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end


--UPDATE CAIXAS SET FILIAL=1
--alter table lojas drop column tamanhocodigocliente


/*
	PROCEDIMENTOS MANUAIS
	DESATIVAR O CAMPO IDENTIDADE DAS TABELAS ABAIXO
	
	- CLIENTES
	- STATUS	
	- CLIENTE_FOTO
	- OcorrenciasDosClientes
	- CLIENTE_CARTAO_RESGATE
	- PROFISSAOCLIENTE

d
	- DADOSORC
	- ITENSORC
	- PARCORC
	- PAGTOORC
	- ITENSDEVOLVIDOS
	- ARECEBER / BAIXAREC
	- CHEQUES /MoviSituCh
	- VENDASCARTAO /ParcVendaCartao
	- DadosMoviEstoque /ItensMovEstoque
	- dadosinvent/itensinvent/resultadoInv
	-  

- CAIXA
	- ABRIRCAIXA
	- SALDOCAIXA

	- DADOSINVENT	
	- ITENSINVENT
	- RESULTADOINV
	
	- DADOSPED
	- ITENSPED
	- PAGTOPED
	- PARCPED
	- ITENSPED_GENERICO
	- ITENSPED_LOTE
	
	- ALIQUOTAS
	- CondicoesdeVenda
	- USUARIO
	- ACESSOUSUARIO
	- VENDEDOR
	- TIPOSDEPAGAMENTOS
	- TabparcPagto

	- APAGAR
	- APAGAR_SITUACAO
	- BAIXAPAG







	
	
*/

SELECT * FROM STATUS

select max(chaveunica) from itensmovestoque
UPDATE SequencialTabelas SET VALOR=86 WHERE nometabela='itensmovestoque' 

--- AJUSTAR SEQUENCIAL TABELAS
delete from sequencialtabelas
declare @nometabela varchar(100),@chaveprimaria varchar(100),@stringSQL varchar(200)
declare lista cursor for
select nometabela,chaveprimaria 
	from sincronismo_tabelas



open lista
while 1=1
begin
	fetch next from lista
	into @nometabela,@chaveprimaria		

	if @@fetch_status<>0	
	   break

	set @stringSQL = 'insert into SequencialTabelas(NomeTabela,Valor) select '''+ @nometabela +''',isnull(max(' + @chaveprimaria + '),0)+1 from ' + @nometabela
         print @stringSQL 
	exec(@stringSQL)


end
close lista
deallocate lista

if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='usuario' and lower(column_name)='ativarlimitedesc')=0 
	alter table usuario add ativarlimitedesc bit null

if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='usuario' and lower(column_name)='descontomaximo')=0 
	alter table usuario add descontomaximo money null


	








