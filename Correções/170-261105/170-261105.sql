--SCRIPT PARTE DO PACOTE 170-26112015

if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_config')=0 
begin
exec('CREATE TABLE [off_nfce_config] (
	[id] [int] NOT NULL ,
	[Loja] [int] NULL ,
	[Certificado] [image] NULL ,
	[Certificado_Nome] [varchar] (200),
	[Certificado_Cadeia] [image] NULL ,
	[Certificado_Cadeia_Nome] [varchar] (200),
	[Certificado_Senha] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Modelo] [varchar] (3) COLLATE Latin1_General_CI_AS NULL ,
	[NaturezaOperacao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[IDToken] [varchar] (6) COLLATE Latin1_General_CI_AS NULL ,
	[CSC] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Ativa] [bit] NULL ,
	[Validada] [bit] NULL 
	CONSTRAINT [PK_off_nfce_config] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_pdv')=0 
begin
exec('CREATE TABLE [off_nfce_pdv] (
	[id] [int] NOT NULL ,
	[id_nfce_config] [int] NULL ,
	[pdv] [int] NULL ,
	[ambiente] [int] NULL ,
	[serie] [int] NULL ,
	[numero] [int] NULL ,
	[versao] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[Ativada] [bit] NULL ,
	CONSTRAINT [PK_off_nfce_pdv] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_pdv_notas')=0 
begin
exec('CREATE TABLE [off_nfce_pdv_notas] (
	[id] [bigint] NOT NULL ,
	[id_nfce_pdv] [int] NULL ,
	[pdv] [int] NULL ,
	[ambiente] [int] NULL ,
	[numero] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[serie] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[chave] [varchar] (44) COLLATE Latin1_General_CI_AS NULL ,
	[chave_dv] [varchar] (1) COLLATE Latin1_General_CI_AS NULL ,
	[codigorandomico] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[emissao] [smalldatetime] NULL ,
	[finalidade] [int] NULL ,
	[TipoEmissao] [int] NULL ,
	[TipoImpressao] [int] NULL ,
	[IndicadorDePresenca] [int] NULL ,
	[Protocolo] [varchar] (2000) COLLATE Latin1_General_CI_AS NULL ,
	[DataHoraAutorizacao] [smalldatetime] NULL ,
	[DadosQRCode] [varchar] (600) COLLATE Latin1_General_CI_AS NULL ,
	[codigovenda] [bigint] NULL, 
	CONSTRAINT [PK_off_nfce_pdv_notasa] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]
')
end


if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_pdv_notas_cpl')=0 
begin
exec('CREATE TABLE [off_nfce_pdv_notas_cpl] (
	[id] [bigint] NOT NULL ,
	[id_nfce_pdv_notas] [bigint] NULL ,
	[xmlnfe] [image] NULL ,
	[qrcode] [image] NULL ,
	CONSTRAINT [PK_off_nfce_pdv_notas_cpl] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]
')
end

if(select count(*) from INFORMATION_SCHEMA.tables where	 
	lower(table_name)='off_nfce_pdv_notas_canc')=0 
begin

exec('CREATE TABLE [off_nfce_pdv_notas_canc] (
	[id] [bigint] NULL ,
	[id_nfce_pdv_notas] [bigint] NULL ,
	[DataHora] [smalldatetime] NULL ,
	[Protocolo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[Motivo] [varchar](100) null,
	[XmlCancelamento] [image] NULL 
) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY]')

end





if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo where NomeTabela='off_nfce_config')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (66, 'off_nfce_config', 'id', null, null, null, null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_pdv')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (67, 'off_nfce_pdv', 'id', 'id_nfce_config', 'off_nfce_config', 'id', null, null, null,null) 
	end
	 
end



if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_pdv_notas')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (68, 'off_nfce_pdv_notas', 'id', 'id_nfce_pdv', 'off_nfce_pdv', 'id', null, null, null,null) 
	end
	 
end

if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_pdv_notas_cpl')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (69, 'off_nfce_pdv_notas_cpl', 'id', 'id_nfce_pdv_notas', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end


if(select count(*) from INFORMATION_SCHEMA.TABLES 
	where lower(table_name)='off_tabelasincronismo' )>0 
begin
	if(select count(*) from off_tabelasincronismo 
		where NomeTabela='off_nfce_pdv_notas_canc')=0
	begin
		INSERT INTO off_tabelasincronismo
		(id, NomeTabela, ChavePrimaria, ChaveEstrangeira, TabelaPrimaria, CampoTabelaPrimaria, ChavePrimariaIdentidade, SincRec, SincEnv, UsarCampoSinc)
		VALUES     (70, 'off_nfce_pdv_notas_canc', 'id', 'id_nfce_pdv_notas', 'off_nfce_pdv_notas', 'id', null, null, null,null) 
	end
	 
end