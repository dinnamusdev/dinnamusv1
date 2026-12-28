-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-070809.1'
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
	
	--- DADOSORC

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='TotalProdutos')=0 
	  alter table dadosorc add TotalProdutos money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='TotalNota')=0 
	  alter table dadosorc add TotalNota money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='ValorIcms')=0 
	  alter table dadosorc add ValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='BaseCalcValorIcms')=0 
	  alter table dadosorc add BaseCalcValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='ValorIcmsSubst')=0 
	  alter table dadosorc add ValorIcmsSubst money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='BaseCalcValorIcmsSubst')=0 
	  alter table dadosorc add BaseCalcValorIcmsSubst money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='frete')=0 
	  alter table dadosorc add frete money null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='seguro')=0 
	  alter table dadosorc add seguro money null
	

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='outrasdesp')=0 
	  alter table dadosorc add outrasdesp money null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='valoripi')=0 
	begin

	  alter table dadosorc add valoripi money null	  	
	end


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='Nota_Nome')=0 
	begin
	  alter table dadosorc add nota_nome varchar(200) null	  	
	  alter table dadosorc add nota_endereco varchar(200) null	  	
	  alter table dadosorc add nota_bairro varchar(100) null	  	
	  alter table dadosorc add nota_cidade varchar(100) null	  	
	  alter table dadosorc add nota_uf varchar(50) null	  	
	  alter table dadosorc add nota_cep varchar(20) null	  	
	  alter table dadosorc add nota_dadosadicionais varchar(2000) null	  	
	  alter table dadosorc add nota_dataentrega smalldatetime null	  	
	  alter table dadosorc add nota_dataemissao smalldatetime null	  	
	  alter table dadosorc add nota_numero int null	  	
	  alter table dadosorc add nota_CFOP varchar(10) null	  	
	end

	--- DADOSORC


	-- CADPRODUTO
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='Fiscal_Convenio')=0 
	  alter table cadproduto add Fiscal_Convenio varchar(2000) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='Fiscal_STFaturamento ')=0 
	  alter table cadproduto add Fiscal_STFaturamento int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='Fiscal_ReducaoBaseCalcICMS')=0 
	  alter table cadproduto add Fiscal_ReducaoBaseCalcICMS money null

	-- CADPRODUTO

	-- ITENSORC

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='PercIPI')=0 
	  alter table itensorc add PercIPI money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='ValorIPI')=0 
	  alter table itensorc add ValorIPI money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='SituacaoTributariaDesc')=0 
	  alter table itensorc add SituacaoTributariaDesc varchar(100) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='ValorIcms')=0 
	  alter table itensorc add ValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='BaseCalcValorIcms')=0 
	  alter table itensorc add BaseCalcValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='ValorIcmsSubst')=0 
	  alter table itensorc add ValorIcmsSubst money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='BaseCalcValorIcmsSubst')=0 
	  alter table itensorc add BaseCalcValorIcmsSubst money null
	

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensorc' and lower(column_name)='ValorTotalNotaFiscal')=0 
	  alter table itensorc add ValorTotalNotaFiscal money null


	-- ITENSORC


	-- ITENSDEVOLVIDOS

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='PercIPI')=0 
	  alter table itensdevolvidos add PercIPI money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='ValorIPI')=0 
	  alter table itensdevolvidos add ValorIPI money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='SituacaoTributariaDesc')=0 
	  alter table itensdevolvidos add SituacaoTributariaDesc varchar(100) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='ValorIcms')=0 
	  alter table itensdevolvidos add ValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='BaseCalcValorIcms')=0 
	  alter table itensdevolvidos add BaseCalcValorIcms money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='ValorIcmsSubst')=0 
	  alter table itensdevolvidos add ValorIcmsSubst money null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='itensdevolvidos' and lower(column_name)='BaseCalcValorIcmsSubst')=0 
	  alter table itensdevolvidos add BaseCalcValorIcmsSubst money null
	
	-- ITENSDEVOLVIDOS

	CREATE TABLE [Fiscal_CFOP] (
		[Codigo] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
		[Descricao] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_CFOP] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]


	CREATE TABLE [Fiscal_Convenio] (
		[Codigo] [int] IDENTITY (1, 1) NOT NULL ,
		[Descricao] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_Fiscal_Convenio] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]


	CREATE TABLE [Fiscal_STFaturamento] (
		[Codigo] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
		[Descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
		CONSTRAINT [PK_Fiscal_STFaturamento] PRIMARY KEY  CLUSTERED 
		(
			[Codigo]
		)  ON [PRIMARY] 
	) ON [PRIMARY]







	COMMIT TRAN

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

go 

---- INFORMAÇOES DAS SITUAÇOES TRIBUTARIA
insert into Fiscal_STFaturamento(Codigo,Descricao)
values ('0','Tributada integralmente')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('10','Tributada e com cobrança do ICMS por substituição tributária')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('20','Com redução de base de cálculo')
 
insert into Fiscal_STFaturamento(Codigo,Descricao)
values ('30','Isenta ou não tributada e com cobrança do ICMS por substituição tributária')

insert into Fiscal_STFaturamento(Codigo,Descricao)
values ('40','Isenta')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('41','Não tributada')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('50','Suspensão')
 
insert into Fiscal_STFaturamento(Codigo,Descricao)
values('51','Diferimento')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('60','ICMS cobrado anteriormente por substituição tributária')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('70','Com redução de base de cálculo e cobrança do ICMS por substituição tributária')

insert into Fiscal_STFaturamento(Codigo,Descricao) 
values ('90','Outras')
 
