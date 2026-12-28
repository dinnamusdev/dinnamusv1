

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_qrcode_homologacao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_qrcode_homologacao varchar(500)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_qrcode_producao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_qrcode_producao varchar(500)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_consulta_producao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_consulta_producao varchar(500)  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='url_consulta_homologacao' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add url_consulta_homologacao varchar(500)  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='comprovantesireport' and 
	lower(table_name)='caixas')=0 
begin	
	alter table caixas add comprovantesireport  bit null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='versao' and 
	lower(table_name)='off_nfce_pdv')=0 
begin	
	alter table off_nfce_pdv add versao varchar(10) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='modelo' and 
	lower(table_name)='off_nfce_pdv')=0 
begin	
	alter table off_nfce_pdv add modelo int  null
end

 

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ativanfe' and 
	lower(table_name)='off_nfce_config')=0 
begin	
	alter table off_nfce_config add ativanfe bit  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='modelo' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add modelo int  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='operacaoorigem' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add operacaoorigem bigint  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='tipooperacaoorigem' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add tipooperacaoorigem varchar(10)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='tiponfe' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add tiponfe varchar(10)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='infcpl' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add infcpl varchar(1000)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='UFEmbarq' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add UFEmbarq varchar(2)  null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='xLocEmbarq' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add xLocEmbarq varchar(60)  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='vTotTrib' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add vTotTrib float(8)  null
end



if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='versao' and 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin	
	alter table off_nfce_pdv_notas add versao varchar(10)  null
end



delete from off_scripts

delete from off_scripts_pdv

insert into off_scripts(id,script) values
(10 ,'update dinnamus.off_nfce_config set url_consulta_homologacao =''https://appnfc.sefa.pa.gov.br/portal-homologacao/view/consultas/nfce/consultanfce.seam''')

insert into off_scripts(id,script) values
(11 ,'update dinnamus.off_nfce_config set url_consulta_producao =''https://appnfc.sefa.pa.gov.br/portal/view/consultas/nfce/consultanfce.seam''')

insert into off_scripts(id,script) values
(12, 'update dinnamus.off_nfce_config set url_qrcode_homologacao =''https://appnfc.sefa.pa.gov.br/portal-homologacao/view/consultas/nfce/nfceForm.seam?chNFe=''')

insert into off_scripts(id,script) values
(13 ,'update dinnamus.off_nfce_config set url_qrcode_producao =''https://appnfc.sefa.pa.gov.br/portal/view/consultas/nfce/nfceForm.seam?chNFe=''')

insert into off_scripts(id,script) values
(14 ,'update dinnamus.off_nfce_pdv set modelo=65,versao=''3.10''')
 

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_emit')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (73, 'off_nfe_emit', 'CodigoEmit', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_dest')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (74, 'off_nfe_dest', 'CodigoNFe_Dest', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_prod')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (75, 'off_nfe_prod', 'CodigoNFEProduto', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_transp')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (76, 'off_nfe_transp', 'CodigoNFE_Transp', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_vol')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (77, 'off_nfe_vol', 'CodigoNFe_Vol', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_doc_fiscal_ref')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (78, 'off_nfe_doc_fiscal_ref', 'CodigoNFEDOCRef', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_cartacorrecao')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (79, 'off_nfe_cartacorrecao', 'id', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_cancelamento')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (80, 'off_nfe_cancelamento', 'idNFeCanc', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='nfe_cfop')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (81, 'nfe_cfop', 'id', null, null, null, null, 1, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfe_ide_totais')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (82, 'off_nfe_ide_totais', 'CodigoNFETotais', 'CodigoNFE', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='cep')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (83, 'cep', 'cep', null, null, null, null, 1, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='cep_municipio')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (84, 'cep_municipio', 'codigo', null, null, null, null, 1, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='cep_uf')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (85, 'cep_uf', 'codigo', null, null, null, null, 1, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='NFE_PAIS')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (86, 'NFE_PAIS', 'codigo', null, null, null, null, 1, null,null) 
	end
	 
end



if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_emit' )=0 
begin
exec('CREATE TABLE [off_nfe_emit] (
	[CodigoEmit] [bigint] NOT NULL ,
	[CodigoNFE] [bigint] NULL ,
	[CNPJ] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[RazaoSocial] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[NomeFantasia] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[IE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[IEST] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[IM] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[CNAE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[RegimeTributario] [int] NULL ,
	[Endereco] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Numero] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Complemento] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Bairro] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[CEP] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoPais] [int] NULL ,
	[NomePais] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[CodigoMunicipio] [int] NULL ,
	[Fone] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[UF] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_NFE_Emit_1] PRIMARY KEY  CLUSTERED 
	(
		[CodigoEmit]
	)  ON [PRIMARY] ,
	
)')  
end
 

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_dest' )=0 
begin
exec('CREATE TABLE [off_nfe_dest] (
	[CodigoNFe_Dest] [bigint] NOT NULL ,
	[CodigoNFE] [bigint] NULL ,
	[TipoDocID] [varchar] (4) COLLATE Latin1_General_CI_AS NULL ,
	[IDentificacao] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[RazaoSocial] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[NomeFantasia] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[IE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[IEST] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[IM] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[CNAE] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[ISuframa] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[Logradouro] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Numero] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Complemento] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Bairro] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Cep] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Pais] [int] NULL ,
	[UF] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[Municipio] [int] NULL ,
	[Email] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ISentoICms] [bit] NULL ,
	[Fone] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_NFE_Emit] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFe_Dest]
	)  ON [PRIMARY]  
)')
end 



if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_prod' )=0 
begin
exec('CREATE TABLE [off_nfe_prod] (
	[CodigoNFEProduto] [bigint] NOT NULL ,
	[CodigoNFE] [bigint] NULL ,
	[Item] [int] NULL ,
	[CodigoProduto] [int] NULL ,
	[Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[NCM] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[EXTTIPI] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[CFOP] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[UNComercial] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[QtdComercial] [float] NULL ,
	[ValorUnitComercial] [float] NULL ,
	[UNTributaval] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[QtdTributaval] [float] NULL ,
	[ValorUnitTributario] [money] NULL ,
	[Total] [money] NULL ,
	[Seguro] [float] NULL ,
	[Desconto] [float] NULL ,
	[Frete] [float] NULL ,
	[EAN] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[CST] [int] NULL ,
	[BaseCalcICMS] [float] NULL ,
	[ValorICMS] [float] NULL ,
	[AliqoutaICMS] [float] NULL ,
	[TipoImposto] [int] NULL ,
	[RegimeTributario] [int] NULL ,
	[SituacaoTributaria] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[ModalidadeDetCalcBC] [int] NULL ,
	[OrigemDoProduto] [int] NULL ,
	[ModalidadeDetBaseCalc] [int] NULL ,
	[PercentualReducaoBC] [float] NULL ,
	[BaseCalcICMS_ST] [float] NULL ,
	[ValorICMS_ST] [float] NULL ,
	[ModalidadetBaseCalc_ST] [int] NULL ,
	[AliquotaICMS_ST] [float] NULL ,
	[perc_reducao_bc_st] [float] NULL ,
	[perc_margem_valor_adic_st] [float] NULL ,
	[OutrasDesp] [float] NULL ,
	[vBCSTRet] [float] NULL ,
	[vICMSSTRet] [float] NULL ,
	[icms_sn_101_aliqaplic] [float] NULL ,
	[icms_sn_101_vlrcred] [float] NULL ,
	[AliquotaIPI] [float] NULL ,
	[ValorIPI] [float] NULL ,
	[SituacaoIPI] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[vTotTrib] [float] NULL ,
	[cProdANP] [varchar] (9) COLLATE Latin1_General_CI_AS NULL ,
	[UFCons] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[ValorPIS] [money] NULL ,
	[ValorCOFINS] [money] NULL ,
	[pis_cst] [int] NULL ,
	[cofins_cst] [int] NULL ,
	[pis_aliquota] [money] NULL ,
	[cofins_aliquota] [money] NULL ,
	[vBCUFDest] [money] NULL ,
	[pICMSUFDest] [money] NULL ,
	[pICMSInter] [money] NULL ,
	[pICMSInterPart] [money] NULL ,
	[vICMSUFDest] [money] NULL ,
	[vICMSUFRemet] [money] NULL ,
	[vFCPUFDest] [money] NULL ,
	[pFCPUFDest] [money] NULL ,
	[cest] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_off_NFE_PROD] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFEProduto]
	)  ON [PRIMARY] 
)')
end 


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_transp' )=0 
begin
exec('CREATE TABLE [off_nfe_transp] (
	[CodigoNFE_Transp] [bigint] NOT NULL ,
	[CodigoNFe] [bigint] NULL ,
	[CodigoTransp] [int] NULL ,
	[ModalidadeFrete] [int] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_NFE_Transp] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFE_Transp]
	)  ON [PRIMARY] 
)')
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_vol' )=0 
begin
exec('CREATE TABLE [off_nfe_vol] (
	[CodigoNFe_Vol] [bigint] NOT NULL ,
	[CodigoNFe] [bigint] NULL ,
	[Quantidade] [int] NULL ,
	[Especie] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Marca] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Numeracao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[PesoLiq] [float] NULL ,
	[PesoBruto] [float] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_NFe_Vol] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFe_Vol]
	) 
)')
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_doc_fiscal_ref' )=0 
begin
exec('CREATE TABLE [off_nfe_doc_fiscal_ref] (
	[CodigoNFEDOCRef] [bigint] NOT NULL ,
	[CodigoNFE] [bigint] NULL ,
	[refNFe] [varchar] (54) COLLATE Latin1_General_CI_AS NULL ,
	[cUF_1a] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[AAMM_1a] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[CNPJ_1a] [varchar] (24) COLLATE Latin1_General_CI_AS NULL ,
	[mod_1a] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[serie_1a] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nNF_1a] [varchar] (9) COLLATE Latin1_General_CI_AS NULL ,
	[cUF_NFP] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[AAMM_NFP] [varchar] (5) COLLATE Latin1_General_CI_AS NULL ,
	[CNPJ_NFP] [varchar] (24) COLLATE Latin1_General_CI_AS NULL ,
	[CPF_NFP] [varchar] (22) COLLATE Latin1_General_CI_AS NULL ,
	[IE_NFP] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[mod_NFP] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[serie_NFP] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nNF_NFP] [varchar] (9) COLLATE Latin1_General_CI_AS NULL ,
	[refCTe] [varchar] (54) COLLATE Latin1_General_CI_AS NULL ,
	[mod_ECF] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[nECF_ECF] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[nCOO_ECF] [varchar] (6) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_OFF_NFE_DOC_FISCAL_REF] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFEDOCRef]
	)  ON [PRIMARY] 
)')
end



if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='OFF_NFE_CartaCorrecao' )=0 
begin
exec('CREATE TABLE [off_nfe_cartacorrecao] (
	[id] [bigint] NOT NULL ,
	[CodigoNfe] [bigint] NULL ,
	[xCorrecao] [varchar] (4000) COLLATE Latin1_General_CI_AS NULL ,
	[DataHoraEvento] [smalldatetime] NULL ,
	[Protocolo] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[DataRec] [smalldatetime] NULL ,
	CONSTRAINT [PK_OFF_NFE_CartaCorrecao] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
)') 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_cancelamento' )=0 
begin
exec('CREATE TABLE [off_nfe_cancelamento] (
	[idNFeCanc] [bigint] NOT NULL ,
	[CodigoNFe] [bigint] NULL ,
	[tpAmb] [int] NULL ,
	[xServ] [varchar] (8) COLLATE Latin1_General_CI_AS NULL ,
	[chNFe] [varchar] (44) COLLATE Latin1_General_CI_AS NULL ,
	[nProt] [varchar] (15) COLLATE Latin1_General_CI_AS NULL ,
	[xJust] [varchar] (255) COLLATE Latin1_General_CI_AS NULL ,
	[ProtocoloDeCancelamento] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[DataCancelamento] [smalldatetime] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	CONSTRAINT [PK_off_NFE_Cancelamento] PRIMARY KEY  CLUSTERED 
	(
		[idNFeCanc]
	)  ON [PRIMARY] 
)') 
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='nfe_cfop')=0 
begin	
	alter table nfe_cfop add ultimamodificacao datetime  null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='id' and 
	lower(table_name)='nfe_cfop')=0 
begin	
	alter table nfe_cfop add id int identity(1,1)  not null
end



if(select count(*) from INFORMATION_SCHEMA.CONSTRAINT_COLUMN_USAGE
where CONSTRAINT_NAME ='PK_nfe_cfop')=0
begin

	exec('ALTER TABLE [nfe_cfop] ADD 
	CONSTRAINT [PK_nfe_cfop] PRIMARY KEY  CLUSTERED 
	(
	[id]
	)  ON [PRIMARY]')

end


if(select count(*) from sysobjects where xtype='TR' and name='Gatilho_NFE_CFOP_Versionamento')=0
begin

exec('
CREATE TRIGGER Gatilho_NFE_CFOP_Versionamento ON  [NFE_CFOP] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE  [NFE_CFOP]
			
		    SET  [NFE_CFOP].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.id =  [NFE_CFOP].[id]
		  END
')
end

exec('update nfe_cfop set natureza=natureza')




if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_nfe_ide_totais' )=0 
begin

exec('CREATE TABLE [off_nfe_ide_totais] (
	[CodigoNFETotais] [bigint] NOT NULL ,
	[CodigoNFE] [bigint] NOT NULL ,
	[vBC] [float] NULL ,
	[vICMS] [float] NULL ,
	[vBCST] [float] NULL ,
	[vST] [float] null ,
	[vProd] [float] NULL ,
	[vFrete] [float] NULL ,
	[vSeg] [float] NULL ,
	[vDesc] [float] NULL ,
	[vIPI] [float] NULL ,
	[vPIS] [float] NULL ,
	[vCOFINS] [float] NULL ,
	[vOutro] [float] NULL ,
	[vNF] [float] NULL,
	[vII] [float] NULL ,
	[ultimamodificacao] [datetime] NULL ,
	[vTotTrib] [float] NULL ,
	[vICMSUFDest] [float] NULL ,
	[vICMSUFRemet] [float] NULL ,
	[vFCPUFDest] [float] NULL ,
	CONSTRAINT [PK_off_NFE_TOTAIS] PRIMARY KEY  CLUSTERED 
	(
		[CodigoNFETotais]
	)  ON [PRIMARY] 
)') 

end

--- NFE PAIS

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='NFE_Pais')=0 
begin	
	alter table NFE_Pais add ultimamodificacao DATETIME  null
end



if(select count(*) from sysobjects where 
name='Gatilho_NFE_Pais_Versionamento' and xtype='tr')=0 
begin

exec('CREATE TRIGGER Gatilho_NFE_Pais_Versionamento ON [dbo].[NFE_Pais] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[NFE_Pais]
			
		    SET [dbo].[NFE_Pais].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.Codigo = [dbo].[NFE_Pais].[Codigo]
		  END')
end

if(select count(*) 
	from sysobjects 
	where name='Gatilho_NFE_Pais_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=1 
begin
   exec('alter table NFE_PAIS disable trigger Gatilho_NFE_Pais_Versionamento')
end

if(select count(*) from nfe_pais where codigo=1058)=0
begin

insert into nfe_pais(codigo,nome) valueS (1058,'BRASIL')

end


update NFE_PAIS  set CODIGO=CODIGO ,ultimamodificacao=getdate()

if(select count(*) 
	from sysobjects 
	where name='Gatilho_NFE_Pais_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=0 
begin
   exec('alter table NFE_PAIS enable trigger Gatilho_NFE_Pais_Versionamento')
end



---cep uf

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='CEP_UF')=0 
begin	
	alter table CEP_UF add ultimamodificacao DATETIME  null
end


if(select count(*) from sysobjects where 
name='Gatilho_CEP_UF_Versionamento' and xtype='tr')=0 
begin

exec('CREATE TRIGGER Gatilho_CEP_UF_Versionamento ON [dbo].[CEP_UF] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[CEP_UF]
			
		    SET [dbo].[CEP_UF].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.CODIGO = [dbo].[CEP_UF].[CODIGO]
		  END
')
end

 
if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_UF_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=1 
begin
   exec('alter table CEP_UF disable trigger Gatilho_CEP_UF_Versionamento')
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='PAIS' and 
	lower(table_name)='CEP_UF')=0 
begin	
	alter table CEP_UF add PAIS INT  null
end


update CEP_UF  set PAIS=1058 ,ultimamodificacao=getdate()

if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_UF_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=0 
begin
   exec('alter table CEP_UF enable trigger Gatilho_CEP_UF_Versionamento')
end


----- tabela de cep
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='CEP')=0 
begin	
	alter table CEP add ultimamodificacao DATETIME  null
end




if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=1 
begin
   exec('alter table CEP disable trigger Gatilho_CEP_Versionamento')
end

if(select count(*) from sysobjects where 
name='Gatilho_CEP_Versionamento' and xtype='tr')=0 
begin

exec('CREATE TRIGGER Gatilho_CEP_Versionamento ON [dbo].[CEP] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''.000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[CEP]
			
		    SET [dbo].[CEP].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.CEP = [dbo].[CEP].[CEP]
		  END
')
end


update cep set ultimamodificacao=getdate()

if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=0 
begin
   exec('alter table CEP enable trigger Gatilho_CEP_Versionamento')
end




----- tabela de cep_municipio

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='ultimamodificacao' and 
	lower(table_name)='CEP_MUNICIPIO')=0 
begin	
	alter table CEP_MUNICIPIO add ultimamodificacao DATETIME  null
end


if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_MUNICIPIO_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=1 
begin
   exec('alter table CEP_MUNICIPIO disable trigger Gatilho_CEP_MUNICIPIO_Versionamento')
end

if(select count(*) from sysobjects where 
name='Gatilho_CEP_MUNICIPIO_Versionamento' and xtype='tr')=0 
begin

exec('CREATE TRIGGER Gatilho_CEP_MUNICIPIO_Versionamento ON [dbo].[CEP_MUNICIPIO] 
	          FOR INSERT, UPDATE
		  AS
		  DECLARE @Data datetime
		  set @Data = cast(datepart(year, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(month, getdate()) as varchar)
			+ ''-'' +
			cast(datepart(day, getdate()) as varchar)
			+ '' '' +
			cast(datepart(hour, getdate()) as varchar)
			+ '':'' +
			cast(datepart(minute, getdate()) as varchar)
			+ '':'' +
			cast(datepart(second, getdate()) as varchar(2)) 
			+ ''000''  	
		  IF (SELECT count(*) FROM Sincronismo_SpidBloqueados with (nolock) WHERE PROCESSO=@@SPID)=0 
		  BEGIN
  		    UPDATE [dbo].[CEP_MUNICIPIO]
			
		    SET [dbo].[CEP_MUNICIPIO].[ultimamodificacao] = @Data
		    FROM inserted
		    WHERE inserted.CODIGO = [dbo].[CEP_MUNICIPIO].[CODIGO]
		  END')
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='UF' and 
	lower(table_name)='cep_municipio')=0 
begin	
	alter table cep_municipio add UF varchar(2)  null
end


exec('update 	cep_municipio 
set uf=cuf.codigo
from cep_municipio , cep c, cep_uf cuf
where cep_municipio.codigo = c.codmunicipio and cuf.nome=c.uf') 

--update cep_municipio set ultimamodificacao=getdate()

if(select count(*) 
	from sysobjects 
	where name='Gatilho_CEP_MUNICIPIO_Versionamento' and 
	xtype='TR' and 
	objectproperty(object_id(name),'EXECISTRIGGERDISABLED')=0
)=0 
begin
   exec('alter table cep_municipio enable trigger Gatilho_CEP_MUNICIPIO_Versionamento')
end