-- ESTE SCRIPT INICIALIZA O DINNAMUS UPDATE 
declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-155-090415'
set @cUsuarioExecutor='DINNAMUS UPDATE'

	
if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='descritivo' and 
	lower(table_name)='blv_dti')=0 
begin
	alter table blv_dti add descritivo varchar(4000) null
end

if(select count(*) from INFORMATION_SCHEMA.TABLES where table_name='dinnamus_versao') =0
begin
	exec('CREATE TABLE [dinnamus_versao] (
	[id] [varchar] (10) COLLATE Latin1_General_CI_AS NOT NULL ,
	[ativada] [bit] NULL ,
	CONSTRAINT [PK_dinnamus_versao] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
	) ON [PRIMARY]')
end

if(select count(*) from INFORMATION_SCHEMA.TABLES where table_name='dinnamus_arquivos') =0
BEGIN
	exec('CREATE TABLE [dinnamus_arquivos] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[nomearquivo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[crc] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	[proc_atualizar] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[proc_atualizar_pasta] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[acao_pos_proc] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[servidor] [bit] NULL ,
	[estacao] [bit] NULL ,
	[arquivo] [image] NULL ,
	[sincronizar] [int] NULL ,
	[data] [smalldatetime] NULL ,
	[status] [bit] NULL ,
	[versao] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_dinnamus_arquivos_versao] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_dinnamus_arquivos_dinnamus_versao] FOREIGN KEY 
	(
		[versao]
	) REFERENCES [dinnamus_versao] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
	) ON [PRIMARY] TEXTIMAGE_ON [PRIMARY] ')
END


if(select count(*) from INFORMATION_SCHEMA.TABLES where table_name='dinnamus_pastas') =0
BEGIN
	exec('CREATE TABLE [dinnamus_pastas] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[Pasta] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[versao] [varchar] (10) COLLATE Latin1_General_CI_AS NULL ,
	CONSTRAINT [PK_dinnamus_pastas] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] ,
	CONSTRAINT [FK_dinnamus_pastas_dinnamus_versao] FOREIGN KEY 
	(
		[versao]
	) REFERENCES [dinnamus_versao] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
	) ON [PRIMARY]')
END

if (select count(*) from dinnamus_versao where id='1.1')=0 
begin
   insert into dinnamus_versao(id,ativada) values ('1.1',1)
end

If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
    insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)


	
