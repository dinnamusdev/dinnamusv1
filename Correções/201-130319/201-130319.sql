----CRIADO O PERFIL DE ACESSO PARA VENDER NO PDV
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
	if (select count(*) from acessousuario where codusuario=@codusuario and nomeopcao='CAT_PRO')=0
	    insert into acessousuario (chaveunica,codusuario,descricao,nivel,acesso,nomeopcao) values
	    (@PKACESSO,@codusuario,'CATALOGO DINNAMUS',@loja +'.3.78','N','CAT_PRO')

	

	fetch next from lista_usuario
	into @codusuario,@loja

end

close lista_usuario
deallocate lista_usuario


if (select count(*) from modulosdisponiveis where  opcaomenu='CAT_PRO')=0
   insert into modulosdisponiveis(descricao,nivel,opcaomenu) values ('CATALOGO DINNAMUS','3.78','CAT_PRO')

EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[FK_catalogoitens_catalogo]'') and OBJECTPROPERTY(id, N''IsForeignKey'') = 1)
ALTER TABLE [dbo].[catalogoitens] DROP CONSTRAINT FK_catalogoitens_catalogo
')

EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[FK_catalogotabelas_catalogo]'') and OBJECTPROPERTY(id, N''IsForeignKey'') = 1)
ALTER TABLE [dbo].[catalogotabelas] DROP CONSTRAINT FK_catalogotabelas_catalogo
')

EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[catalogo]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[catalogo]
')

EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[catalogoitens]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[catalogoitens]
')


EXEC('
if exists (select * from dbo.sysobjects where id = object_id(N''[dbo].[catalogotabelas]'') and OBJECTPROPERTY(id, N''IsUserTable'') = 1)
drop table [dbo].[catalogotabelas]
')

EXEC('
CREATE TABLE [dbo].[catalogo] (
	[id] [bigint] NOT NULL ,
	[descricao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL ,
	[ativo] [bit] NULL ,
	[datacad] [smalldatetime] NULL ,
	[clientesidunico] [int] NULL ,
	[vendedorchaveunica] [int] NULL ,
	[exibirestoque] [bit] NULL ,
	[ultimaatualizacao] [smalldatetime] NULL 
) ON [PRIMARY]
')

EXEC('
CREATE TABLE [dbo].[catalogoitens] (
	[id] [bigint] NOT NULL ,
	[idcatalogo] [bigint] NULL ,
	[cpchaveunica] [int] NULL 
) ON [PRIMARY]
')

EXEC('
CREATE TABLE [dbo].[catalogotabelas] (
	[id] [bigint] NOT NULL ,
	[idcatalogo] [bigint] NULL ,
	[tabeladeprecochaveunica] [char] (10) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
')

EXEC('
ALTER TABLE [dbo].[catalogo] ADD 
	CONSTRAINT [PK_catalogo] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
')
EXEC('
ALTER TABLE [dbo].[catalogoitens] ADD 
	CONSTRAINT [PK_catalogoitens] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
')

EXEC('
ALTER TABLE [dbo].[catalogotabelas] ADD 
	CONSTRAINT [PK_catalogotabelas] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
')


EXEC('
ALTER TABLE [dbo].[catalogoitens] ADD 
	CONSTRAINT [FK_catalogoitens_catalogo] FOREIGN KEY 
	(
		[idcatalogo]
	) REFERENCES [dbo].[catalogo] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
')

EXEC('
ALTER TABLE [dbo].[catalogotabelas] ADD 
	CONSTRAINT [FK_catalogotabelas_catalogo] FOREIGN KEY 
	(
		[idcatalogo]
	) REFERENCES [dbo].[catalogo] (
		[id]
	) ON DELETE CASCADE  ON UPDATE CASCADE 
')



if( select count(*) from INFORMATION_SCHEMA.VIEWS where TABLE_NAME='pagtoorc_itens')>0 
begin
	drop view pagtoorc_itens
end

if( select count(*) from INFORMATION_SCHEMA.VIEWS where TABLE_NAME='pagtoorc_perc')>0 
begin
	drop view pagtoorc_perc
end
exec('

CREATE  view pagtoorc_perc
 as
select p1.codigo, p1.idunico ,p1.valor, p1.cartao,p1.avista, sum(p2.valor) total
	from pagtoorc p1, pagtoorc p2
where p1.codigo=p2.codigo --and p1.codigo =1094070380	
group by p1.codigo, p1.idunico, p1.valor, p1.cartao,p1.avista
')







exec('
create view pagtoorc_itens as
SELECT dadosorc.codigo, 
	dadosorc.data, cadproduto.chaveunica,
	catalogotabelas.idcatalogo, catalogoitens.idcatalogo idcatalogo2,
	 dadosorc.recebido,
	sum(itensorc.liquido) liquido

FROM
    dadosorc dadosorc,
    itensorc itensorc,
    itensgradeproduto itensgradeproduto,
    cadproduto cadproduto,
    Itenstabelapreco Itenstabelapreco,
    Tabeladepreco Tabeladepreco,
    catalogoitens catalogoitens,
    catalogo catalogo,
    catalogotabelas catalogotabelas
WHERE
    dadosorc.codigo = itensorc.codigo AND
    itensorc.codprod = itensgradeproduto.chaveunica AND
    itensgradeproduto.codigo = cadproduto.chaveunica AND
    itensgradeproduto.chaveunica = Itenstabelapreco.Codigoproduto AND
    Itenstabelapreco.Codigo = Tabeladepreco.chaveunica AND
    cadproduto.chaveunica = catalogoitens.cpchaveunica AND
    catalogoitens.idcatalogo = catalogo.id AND
    Tabeladepreco.chaveunica = catalogotabelas.tabeladeprecochaveunica 
    
   
group by dadosorc.codigo, 
	dadosorc.data, cadproduto.chaveunica,
	catalogotabelas.idcatalogo, catalogoitens.idcatalogo,
	 dadosorc.recebido

')
