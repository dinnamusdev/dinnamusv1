
DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO ='%BANCO%'
SET @CAMINHO ='%CAMINHO-TXT%'

DECLARE @PKACESSO INT
declare @codusuario int, @loja varchar(2)
declare lista_usuario cursor for 
SELECT DISTINCT codusuario,  substring(nivel,1,charindex('.',nivel)-1)  AS Loja
FROM         AcessoUsuario WHERE charindex('.',nivel) >0 order by codusuario

open lista_usuario

fetch next from lista_usuario
into @codusuario,@loja

while @@fetch_status=0
begin
	exec novocodigotabela 'acessousuario', @PKACESSO OUTPUT	
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='DESC_ATC')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'GERENCIAR DESCONTO ATACADO POR COR',@loja +'.3.79','N','DESC_ATC')

	

	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario


if (select count(*) from modulosdisponiveis where  opcaomenu='CAT_PRO')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('GERENCIAR DESCONTO ATACADO POR COR','3.79','DESC_ATC')


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='desc_atacado_cor' and 
	lower(table_name)='lojas')=0 
begin	
	alter table lojas add desc_atacado_cor bit null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='desc_atacado_cor' and 
	lower(table_name)='cadproduto')=0 
begin	
	alter table cadproduto add desc_atacado_cor bit null
end

declare @data_type varchar(50)



select @data_type=data_type from INFORMATION_SCHEMA.COLUMNS where TABLE_NAME='dadosorc' and COLUMN_NAME='codigo'

exec('
CREATE TABLE [dadosorc_desc_atacado] (
	[idunico] [bigint] NOT NULL ,
	[dadosorc_codigo] ['+ @data_type +'] NULL ,
	[codigo] [bigint] NULL ,
	[nome] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[cor] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[tamanho] [varchar] (200) COLLATE Latin1_General_CI_AS NULL ,
	[quantidade_vendida] [money] NULL ,
	[preco_vendido] [money] NULL ,
	[total] [money] NULL ,
	[qtparatabelasubstituta] [int] NULL ,
	[tabelasubstituta] [int] NULL ,
	[precosubstituto] [money] NULL ,
	[totalsubstituto] [money] NULL ,
	[diferenca] [money] NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[dadosorc_desc_atacado] WITH NOCHECK ADD 
	CONSTRAINT [PK_dadosorc_desc_atacado] PRIMARY KEY  CLUSTERED 
	(
		[idunico]
	)  ON [PRIMARY] 


 CREATE  INDEX [IX_dadosorc_desc_atacado] ON [dbo].[dadosorc_desc_atacado]([dadosorc_codigo]) ON [PRIMARY]


ALTER TABLE [dbo].[dadosorc_desc_atacado] ADD 
	CONSTRAINT [FK_dadosorc_desc_atacado_dadosorc] FOREIGN KEY 
	(
		[dadosorc_codigo]
	) REFERENCES [dbo].[dadosorc] (
		[codigo]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
')


exec('
CREATE TABLE [dbo].[cadastro_valor_padrao] (
	[id] [int] NOT NULL ,
	[nome] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[descricao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	[query_dados] [varchar] (1000) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[cadastro_valor_padrao_detalhe] (
	[id] [int] NOT NULL ,
	[id_cad_prod_val_pdr] [int] NULL ,
	[descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[tabela] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[campo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[campo_tipo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ui_componente_tipo] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ui_componente_tam] [int] NULL ,
	[ui_componente_mascara] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ui_componente_combo_query] [varchar] (8000) COLLATE Latin1_General_CI_AS NULL ,
	[ui_componente_combo_query_field_value] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ui_componente_combo_query_field_name] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[cadastro_valor_padrao_usuario] (
	[id] [int] NOT NULL ,
	[id_cadastro_padrao_detalhe] [int] NULL ,
	[usuario] [int] NULL 
) ON [PRIMARY]


CREATE TABLE [dbo].[cadastro_valor_padrao_usuario_detalhe] (
	[id] [int] NOT NULL ,
	[id_cadastro_valor_padrao_usuario] [int] NULL ,
	[id_cad_prod_val_pdr_det] [int] NULL ,
	[valor] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[cadastro_valor_padrao] WITH NOCHECK ADD 
	CONSTRAINT [PK_cadastro_valore_padrao] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[cadastro_valor_padrao_detalhe] WITH NOCHECK ADD 
	CONSTRAINT [PK_cadastro_valor_padrao_detalhe] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[cadastro_valor_padrao_usuario] WITH NOCHECK ADD 
	CONSTRAINT [PK_cadastro_valor_padrao_usuario_1] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[cadastro_valor_padrao_usuario_detalhe] WITH NOCHECK ADD 
	CONSTRAINT [PK_cadastro_valor_padrao_usuario] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 


ALTER TABLE [dbo].[cadastro_valor_padrao_detalhe] ADD 
	CONSTRAINT [FK_cadastro_valor_padrao_detalhe_cadastro_valor_padrao] FOREIGN KEY 
	(
		[id_cad_prod_val_pdr]
	) REFERENCES [dbo].[cadastro_valor_padrao] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 


ALTER TABLE [dbo].[cadastro_valor_padrao_usuario_detalhe] ADD 
	CONSTRAINT [FK_cadastro_valor_padrao_usuario_detalhe_cadastro_valor_padrao_detalhe] FOREIGN KEY 
	(
		[id_cad_prod_val_pdr_det]
	) REFERENCES [dbo].[cadastro_valor_padrao_detalhe] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE ,
	CONSTRAINT [FK_cadastro_valor_padrao_usuario_detalhe_cadastro_valor_padrao_usuario] FOREIGN KEY 
	(
		[id_cadastro_valor_padrao_usuario]
	) REFERENCES [dbo].[cadastro_valor_padrao_usuario] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
')


DELETE FROM cadastro_valor_padrao where id=1

exec(  '
BULK INSERT '+ @banco +'..[cadastro_valor_padrao]
   FROM ''' + @caminho + '' + 'cadastro_valor_padrao_dados.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')

exec(  '
BULK INSERT '+ @banco +'..[cadastro_valor_padrao_detalhe]
   FROM ''' + @caminho + '' + 'cadastro_valor_padrao_detalhe_dados.txt''
   WITH
     (
        FIELDTERMINATOR = ''$$'',
        ROWTERMINATOR = ''\n'',
        FIRE_TRIGGERS
      )')

