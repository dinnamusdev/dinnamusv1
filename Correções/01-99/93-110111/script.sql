-- Obs Executar o script2 para concluir a atualização
--use principal
--go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-110111.1'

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
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='dadosorc' and lower(column_name)='estoqueok')=0 
	  alter table dadosorc add estoqueOK bit null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixas' and lower(column_name)='caixaoff')=0 
	  alter table caixas add caixaoff bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixas' and lower(column_name)='pdvoff')=0 
	  alter table caixas add pdvoff int null
 
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='saldocaixa' and lower(column_name)='pdvoff')=0 
	  alter table saldocaixa add pdvoff int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='abrircaixa' and lower(column_name)='pdvoff')=0 
	  alter table abrircaixa add pdvoff int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='caixa' and lower(column_name)='pdvoff')=0 
	  alter table caixa add pdvoff int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='numero')=0 
	  alter table clientes add numero varchar(20) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='complemento')=0 
	  alter table clientes add complemento varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='codigocidade')=0 
	  alter table clientes add codigocidade int null
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='pais')=0 
	  alter table clientes add pais varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='clientes' and lower(column_name)='codigopais')=0 
	  alter table clientes add codigopais int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='numero')=0 
	  alter table lojas add numero varchar(20) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='complemento')=0 
	  alter table lojas add complemento varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='codigocidade')=0 
	  alter table lojas add codigocidade int null
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='pais')=0 
	  alter table lojas add pais varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='codigopais')=0 
	  alter table lojas add codigopais int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='cep')=0 
	  alter table lojas add cep varchar(10) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='iest')=0 
	  alter table lojas add iest varchar(20) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='im')=0 
	  alter table lojas add im varchar(20) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='cnae')=0 
	  alter table lojas add cnae varchar(20) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='regimetributario')=0 
	  alter table lojas add regimetributario int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nomefantasia')=0 
	  alter table lojas add nomefantasia varchar(100) null
	
	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_ambiente')=0 
	  alter table lojas add nfe_ambiente int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_uf')=0 
	  alter table lojas add nfe_uf int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_municipio_fg')=0 
	  alter table lojas add nfe_municipio_fg int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_natureza_op')=0 
	  alter table lojas add nfe_natureza_op varchar(100) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_serie')=0 
	  alter table lojas add nfe_serie varchar(20) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_modelo')=0 
	  alter table lojas add nfe_modelo varchar(20) null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_numeronota')=0 
	  alter table lojas add nfe_numeronota int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='lojas' and lower(column_name)='nfe_versaoLayout')=0 
	  alter table lojas add nfe_versaoLayout int null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='modalidade_determina_bc')=0 
	  alter table cadproduto add modalidade_determina_bc int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='regimetributario')=0 
	  alter table cadproduto add regimetributario int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='aliquota_icms_st')=0 
	  alter table cadproduto add aliquota_icms_st float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='modalidade_determina_bc_st')=0 
	  alter table cadproduto add modalidade_determina_bc_st int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='perc_reducao_bc_st')=0 
	  alter table cadproduto add perc_reducao_bc_st float null


	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='perc_margem_valor_adic_st')=0 
	  alter table cadproduto add perc_margem_valor_adic_st float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='uf_icms_st')=0 
	  alter table cadproduto add uf_icms_st int null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='vBCSTRet')=0 
	  alter table cadproduto add vBCSTRet  float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='vICMSSTRet')=0 
	  alter table cadproduto add vICMSSTRet float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='fornecedores' and lower(column_name)='isentoicms')=0 
	  alter table fornecedores add isentoicms bit null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='icms_sn_101_aliqaplic')=0 
	  alter table cadproduto add icms_sn_101_aliqaplic float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='icms_sn_101_vlrcred')=0 
	  alter table cadproduto add icms_sn_101_vlrcred float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='SituacaoTributariaIPI')=0 
	  alter table cadproduto add SituacaoTributariaIPI varchar(3) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='clEnq')=0 
	  alter table cadproduto add clEnq varchar(5) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='cEnq')=0 
	  alter table cadproduto add cEnq varchar(3) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='CNPJProd')=0 
	  alter table cadproduto add CNPJProd varchar(14) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='cSelo')=0 
	  alter table cadproduto add cSelo varchar(60) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='cadproduto' and lower(column_name)='qSelo')=0 
	  alter table cadproduto add qSelo varchar(12) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='AliquotaIPI')=0 
	  alter table nfe_prod add AliquotaIPI float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='SituacaoIPI')=0 
	  alter table nfe_prod add SituacaoIPI varchar(3) null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='ValorIPI')=0 
	  alter table nfe_prod add ValorIPI float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='icms_sn_101_aliqaplic')=0 
	  alter table nfe_prod add icms_sn_101_aliqaplic float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='icms_sn_101_vlrcred')=0 
	  alter table nfe_prod add icms_sn_101_vlrcred float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='vBCSTRet')=0 
	  alter table nfe_prod add vBCSTRet  float null

	if(select count(*) from INFORMATION_SCHEMA.COLUMNS where lower(table_name)='nfe_prod' and lower(column_name)='vICMSSTRet')=0 
	  alter table nfe_prod add vICMSSTRet float null



	declare @pk int
	declare @codusuario int, @loja varchar(1)
	declare lista_usuario cursor for 
	SELECT DISTINCT codusuario, LEFT(nivel, 1) AS Loja
	FROM         AcessoUsuario
	
	open lista_usuario
	
	fetch next from lista_usuario
	into @codusuario,@loja
	
	
	while @@fetch_status=0
	begin
			

		exec novocodigotabela 'acessousuario', @pk OUTPUT
		insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
		   (@pk,@codusuario,'ALTERAR SEQUENCIA NFE',@loja +'.3.69','N','ALTSEQNFE')



		fetch next from lista_usuario
		into @codusuario,@loja
	
	end
	
	close lista_usuario
	deallocate lista_usuario	
	 
	insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('ALTERAR SEQUENCIA NFE','3.69','ALTSEQNFE')


	-- ALTERAR O TIPO DO CAMPO Fiscal_STFaturamento DA TABELA CADPRODUTO Para VARCHAR(3)

	
	commit		

	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end
