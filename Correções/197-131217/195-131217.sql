
if(select count(*) from INFORMATION_SCHEMA.TABLES where
	 
	lower(table_name)='off_dsw_tabelas')=0 
begin	
exec('
CREATE TABLE [off_dsw_tabelas] (
	[id] [int] NOT NULL ,
	[NomeTabela] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChaveEstrangeira] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[TabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[CampoTabelaPrimaria] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ChavePrimariaIdentidade] [bit] NULL ,
	[SincRec] [bit] NULL ,
	[SincEnv] [bit] NULL ,
	[UsarCampoSinc] [bit] NULL ,
	[ultimamodificacao] [datetime] NULL 
) ON [PRIMARY]

')

	
end



if(select count(*) from INFORMATION_SCHEMA.TABLES where
	 
	lower(table_name)='off_dsw_rest_url')=0 
begin	
exec('
CREATE TABLE [off_dsw_rest_url] (
	[id] [int] NOT NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[url] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	CONSTRAINT [PK_off_dsw_rest_url] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
) ON [PRIMARY]')

	
end

if(select count(*) from off_dsw_rest_url where id=1)=0 
begin

  exec('insert into off_dsw_rest_url(id,nome,url,ativo) values (1,''URL-REST-ENVIARLOG'',''http://192.168.43.136:8080/DSW/rest/carregarLogPDV'',1)')

end

if(select count(*) from off_dsw_tabelas where id=1)=0
begin

  exec('insert into off_dsw_tabelas(id,nometabela,chaveprimaria) values (1,''off_dsw_rest_url'',''id'')')

end 

