declare @tabela varchar(100)
declare @caminho varchar(100)

set @caminho ='D:\DTI\bancos\atualizacao_nfe\scripts nfe\'

declare lista cursor for
select 'cep' tabela
union
select 'cep_municipio' 
union
select 'cep_uf'
union
select 'NFE_CFOP'
union
select 'NFE_FinalidadeEmissao'
union
select 'NFE_FormaPagamento'
union
select 'NFE_ModalidadeDetermBCICMS'
union
select 'NFE_ModalidadeDetermBCICMS_ST'
union
select 'NFE_ModalidadeTransp'
union
select 'NFE_Pais'
union
select 'NFE_PROD_OrigemProduto'
union
select 'NFE_PROD_RegimeTributacao'
union
select 'NFE_PROD_SituacaoTributaria'
union
select 'NFE_RegimeTributario'
union
select 'NFE_schemas_xml'
union
select 'NFE_schemas_xml_estrutura'
union
select 'NFE_schemas_xml_estrutura_parametros'
union
select 'NFE_schemas_xml_Query'
union
select 'NFE_schemas_xml_TipoCampo'
union
select 'NFe_schemas_xml_TipoElemento'
union
select 'NFE_TipoAmbiente'
union
select 'NFE_TipoEmissao'
union
select 'NFE_TipoImpDanfe'
union
select 'NFE_TipoOperacao'
union
select 'NFE_PROD_SituacaoIPI'


open lista
while 1=1
begin
	fetch next from lista
	into @tabela

	if @@fetch_status<>0
	   break

	print 'importando registros da tabela ' + @tabela

	exec('delete ' + @tabela) 
	
	exec(  '
	BULK INSERT lindaflor..['+ @tabela +']
	   FROM ''' + @caminho + '' + @tabela + '.txt''
	   WITH
	     (
	        FIELDTERMINATOR = '';'',
	        ROWTERMINATOR = ''\n'',
	        FIRE_TRIGGERS
	      )')
	



end
close lista
deallocate lista


