-- script parte do pacote 162-260615

exec('if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[FK_BI_Template_Salvos_BI_Template]'') and OBJECTPROPERTY(id, N''IsForeignKey'') = 1)
ALTER TABLE [dbo].[BI_Template_Salvos] DROP CONSTRAINT FK_BI_Template_Salvos_BI_Template


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[FK_BI_Template_Salvos_Filtros_BI_Template_Salvos]'') and OBJECTPROPERTY(id, N''IsForeignKey'') = 1)
ALTER TABLE [dbo].[BI_Template_Salvos_Filtros] DROP CONSTRAINT FK_BI_Template_Salvos_Filtros_BI_Template_Salvos


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[BI_Template]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[BI_Template]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[BI_Template_Salvos]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[BI_Template_Salvos]


if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[BI_Template_Salvos_Filtros]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[BI_Template_Salvos_Filtros]


CREATE TABLE [dbo].[BI_Template] (
	[ID] [int] NOT NULL ,
	[NomeTemplate] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[QueryPrincipal] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposGroupBy] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposExcluidos] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[CamposSumarizados] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL ,
	[SumarizarAutomaticamente] [bit] NULL ,
	[QueryTotalizadoraOpcional] [varchar] (5000) COLLATE Latin1_General_CI_AS NULL ,
	[Filtros] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[BI_Template_Salvos] (
	[ID] [int] NOT NULL ,
	[ID_Template] [int] NULL ,
	[Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Dimensoes] [varchar] (200) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[BI_Template_Salvos_Filtros] (
	[id] [int] NOT NULL ,
	[ID_Template_Salvo] [int] NULL ,
	[Campo_OP] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[Campo_Nome] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[Campo_Valor] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[Campo_Linha] [int] NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[BI_Template] WITH NOCHECK ADD 
	CONSTRAINT [PK_BI_Template] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[BI_Template_Salvos] WITH NOCHECK ADD 
	CONSTRAINT [PK_BI_Template_Salvos] PRIMARY KEY  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[BI_Template_Salvos] ADD 
	CONSTRAINT [FK_BI_Template_Salvos_BI_Template] FOREIGN KEY 
	(
		[ID_Template]
	) REFERENCES [dbo].[BI_Template] (
		[ID]
	)


ALTER TABLE [dbo].[BI_Template_Salvos_Filtros] ADD 
	CONSTRAINT [FK_BI_Template_Salvos_Filtros_BI_Template_Salvos] FOREIGN KEY 
	(
		[ID_Template_Salvo]
	) REFERENCES [dbo].[BI_Template_Salvos] (
		[ID]
	) ON DELETE CASCADE  ON UPDATE CASCADE 


')


print 'importando registros da tabela BI_Template' 

declare @banco varchar(100)
declare @caminho varchar(1000)
set @caminho ='%CAMINHO-TXT%'
set @banco = '%BANCO%'

exec(  '
BULK INSERT '+ @banco +'..[BI_Template]
   FROM ''' + @caminho + 'Dado_BI_Template.txt''
   WITH
     (
        FIELDTERMINATOR = '';'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')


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
	exec novocodigotabela 'acessousuario', @pk OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='BIDinnamuS')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@pk,@codusuario,'BI DinnamuS',@loja +'.3.72','N','BIDinnamuS')


	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario

if (select count(*) from modulosdisponiveis where  opcaomenu='BIDinnamuS')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('BI DinnamuS','3.72','BIDinnamuS')


if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[NomeDoMes]') and xtype in (N'FN', N'IF', N'TF'))
drop function [dbo].[NomeDoMes]

exec('
CREATE FUNCTION NomeDoMes (@dData datetime)  
RETURNS varchar(10)

 as

BEGIN 
declare @cRetorno varchar(10)


if month(@dData)=1 
   SET @cRetorno= ''JANEIRO''		
ELSE
  if month(@dData)=2 
	SET @cRetorno= ''FEVEREIRO''
  ELSE
     if month(@dData)=3 
	SET @cRetorno= ''MARCO''
     ELSE
	  if month(@dData)=4 
	   SET @cRetorno=  ''ABRIL''	
	  ELSE
	     if month(@dData)=5 
	       SET @cRetorno= ''MAIO''	
	     ELSE
	        if month(@dData)=6 
	           SET @cRetorno= ''JUNHO''	 
	        ELSE
	          if month(@dData)=7 
	            SET @cRetorno= ''JULHO''	
	          ELSE
	             if month(@dData)=8 
	                SET @cRetorno= ''AGOSTO''	
       	             ELSE
	                if month(@dData)=9 
	                SET @cRetorno= ''SETEMBRO''	
       	             	ELSE
	                    if month(@dData)=10 
	                       SET @cRetorno= ''OUTUBRO''	
         	            ELSE
	                       if month(@dData)=11 
	                          SET @cRetorno= ''NOVEMBRO''	
           	               ELSE
	                          if month(@dData)=12 
	                            SET @cRetorno= ''DEZEMBRO''	

return @cRetorno

END')

