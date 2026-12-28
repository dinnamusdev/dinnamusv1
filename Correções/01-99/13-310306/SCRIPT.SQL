IF ( SELECT     COUNT(*) AS Expr1
FROM         sysobjects INNER JOIN
                      syscolumns ON sysobjects.id = syscolumns.id
WHERE     (sysobjects.name = 'BLV_DTI') 
) =0

CREATE TABLE [BLV_DTI] (
	[id] [int] IDENTITY (1, 1) NOT NULL ,
	[IDScriptAtualizacao] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[DataExecucao] [datetime] NULL ,
	[RespExecucao] [varchar] (100) COLLATE Latin1_General_CI_AS NULL 
) ON [PRIMARY]
GO



If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-310306' )  =0 
   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-310306',getdate(),'FERNANDO')




