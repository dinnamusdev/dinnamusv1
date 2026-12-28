-- SCRIPT DO PACOTE 1.1-DTI-165-130815

DECLARE @BANCO VARCHAR(50)
DECLARE @CAMINHO VARCHAR(200)

SET @BANCO = '%BANCO%'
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

exec('
CREATE TABLE [dadosorc_desc_atacado] (
	[idunico] [bigint] NOT NULL ,
	[dadosorc_codigo] [bigint] NULL ,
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