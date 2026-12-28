

use principal
go

BEGIN TRAN
 
If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-071006.1' )  >0 
   begin	
      print '1.1-DTI-071006.1 JA FOI EXECUTADO NESTE BANCO'
       	
   end
 
else
begin
	    
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'BioMetria')
) =0
	alter table lojas add BioMetria bit null
 


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'NumeroDigitaisBiometria')
) =0
	alter table lojas add NumeroDigitaisBiometria int null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'Servidor_ftp_dinnamus')
) =0
    alter table lojas add Servidor_ftp_dinnamus varchar(100) null
 


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'login_ftp_dinnamus')
) =0
   alter table lojas add login_ftp_dinnamus varchar(50) null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'Senha_ftp_dinnamus')
) =0
   alter table lojas add Senha_ftp_dinnamus varchar(20) null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'Pasta_ftp_dinnamus')
) =0
   alter table lojas add Pasta_ftp_dinnamus varchar(20) null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'lojas') AND (syscolumns.name = 'AtivarCartaoFidelidade')
) =0
   alter table lojas add AtivarCartaoFidelidade bit null
  
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'clientes') AND (syscolumns.name = 'cartaofidelidade')
) =0
   alter table clientes add cartaofidelidade varchar(20) null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensorc') AND (syscolumns.name = 'idLote')
) =0
   alter table itensorc add idLote varchar(20) null
 

IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensped') AND (syscolumns.name = 'idLote')
) =0
   alter table itensped add idLote varchar(20) null
 


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensdevolvidos') AND (syscolumns.name = 'idLote')
) =0
   alter table itensdevolvidos add idLote varchar(20) null
 

 
IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'itensmovestoque') AND (syscolumns.name = 'idLote')
) =0
   alter table itensmovestoque add idLote varchar(20) null


IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'dadosped') AND (syscolumns.name = 'filial')
) =0
   alter table dadosped add filial int null
 

ALTER TABLE [dbo].[ItensPed] WITH NOCHECK ADD 
	CONSTRAINT [PK_ItensPed] PRIMARY KEY  CLUSTERED 
	(
		[idunico]
	)  ON [PRIMARY] 
 


ALTER TABLE [dbo].[fabricante] WITH NOCHECK ADD 
CONSTRAINT [PK_fabricante] PRIMARY KEY  CLUSTERED 
(
	[codigo]
)  ON [PRIMARY] 


CREATE TABLE [dbo].[Lotes] (
	[idLote] [varchar] (20) COLLATE Latin1_General_CI_AS NOT NULL ,
	[DataFabricacao] [datetime] NULL ,
	[DataValidade] [datetime] NULL ,
	[Fabricante] [int] NULL ,
	[UnidadeTempo] [varchar] (2) COLLATE Latin1_General_CI_AS NULL ,
	[QtUnidadeTempo] [int] NULL 
) ON [PRIMARY]
 

ALTER TABLE [dbo].[Lotes] WITH NOCHECK ADD 
	CONSTRAINT [PK_Lotes] PRIMARY KEY  CLUSTERED 
	(
		[idLote]
	)  ON [PRIMARY] 
 

ALTER TABLE [dbo].[Lotes] ADD 
	CONSTRAINT [FK_Lotes_fabricante] FOREIGN KEY 
	(
		[Fabricante]
	) REFERENCES [dbo].[fabricante] (
		[codigo]
	)



CREATE TABLE [dbo].[itensgradeproduto_lotes] (
	[ID] [bigint] IDENTITY (1, 1) NOT NULL ,
	[IDProduto] [int] NULL ,
	[IDLote] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[QtUnidadeProduto] [float] NULL 
) ON [PRIMARY]


ALTER TABLE [dbo].[itensgradeproduto_lotes] WITH NOCHECK ADD 
	CONSTRAINT [IX_itensgradeproduto_lotes_2] UNIQUE  CLUSTERED 
	(
		[ID]
	)  ON [PRIMARY] 
 

 CREATE  INDEX [IX_itensgradeproduto_lotes] ON [dbo].[itensgradeproduto_lotes]([IDProduto]) ON [PRIMARY]
 

 CREATE  INDEX [IX_itensgradeproduto_lotes_1] ON [dbo].[itensgradeproduto_lotes]([IDLote]) ON [PRIMARY]
 

ALTER TABLE [dbo].[itensgradeproduto_lotes] ADD 
	CONSTRAINT [FK_itensgradeproduto_lotes_itensgradeproduto] FOREIGN KEY 
	(
		[IDProduto]
	) REFERENCES [dbo].[itensgradeproduto] (
		[chaveunica]
	),
	CONSTRAINT [FK_itensgradeproduto_lotes_Lotes] FOREIGN KEY 
	(
		[IDLote]
	) REFERENCES [dbo].[Lotes] (
		[idLote]
	)

CREATE TABLE [dbo].[itensped_lote] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[idProduto] [int] NULL ,
	[idLote] [varchar] (20) COLLATE Latin1_General_CI_AS NULL ,
	[QtLoteProduto] [float] NULL 
) ON [PRIMARY]
 

ALTER TABLE [dbo].[itensped_lote] WITH NOCHECK ADD 
	CONSTRAINT [PK_itensped_lote] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
 

 CREATE  INDEX [IX_itensped_lote] ON [dbo].[itensped_lote]([id]) ON [PRIMARY]
 

 CREATE  INDEX [IX_itensped_lote_1] ON [dbo].[itensped_lote]([idProduto]) ON [PRIMARY]
 

ALTER TABLE [dbo].[itensped_lote] ADD 
	CONSTRAINT [FK_itensped_lote_ItensPed] FOREIGN KEY 
	(
		[idProduto]
	) REFERENCES [dbo].[ItensPed] (
		[idunico]
	),
	CONSTRAINT [FK_itensped_lote_Lotes] FOREIGN KEY 
	(
		[idLote]
	) REFERENCES [dbo].[Lotes] (
		[idLote]
	)
 




   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---
  
    -- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
   If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-071006.1' )  =0 
       begin
          insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-071006.1' ,getdate(),'Fernando')
          Print 'Script 1.1-DTI-071006 EXECUTADO COM SUCESSO !!!!'
       end
end 

IF @@ERROR <> 0 
   ROLLBACK TRAN
ELSE
   COMMIT TRAN	
 










