if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[Auditoria_Caixa]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[Auditoria_Caixa]
GO

CREATE TABLE [dbo].[Auditoria_Caixa] (
	[id] [varchar] (15) COLLATE Latin1_General_CI_AS NOT NULL ,
	[numero_venda] [bigint] NULL ,
	[acao] [int] NULL 
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[Auditoria_Caixa] WITH NOCHECK ADD 
	CONSTRAINT [PK_Auditoria_Caixa] PRIMARY KEY  CLUSTERED 
	(
		[id]
	)  ON [PRIMARY] 
GO


CREATE TRIGGER AuditarExclusao ON [dbo].[caixa] 
FOR DELETE 
AS
declare @orcamento as varchar(10) ,@idCodigo bigint,@cDescricao as varchar(100)
declare lista cursor for
select codigoorc,codigo,descricao from deleted

open lista
fetch next from lista
into @orcamento,@idCodigo,@cDescricao 

while @@fetch_status=0
begin
     if @cDescricao='Exclusão' or @orcamento is null     	        
          insert into auditoria_caixa (numero_venda,acao,id) values(@orcamento,1,cast(@idCodigo as varchar(8))+'-1' )
    else
          begin	
              RAISERROR ( 'Uma operação ilegal esta tentando excluir um registro de caixa. Favor informar esta ocorrencia ao suporte DTI . No.%s', 16, 1,@orcamento)
              ROLLBACK TRANSACTION
          end	
      fetch next from lista
      into @orcamento,@idCodigo,@cDescricao 

end

close lista
deallocate lista












GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE TRIGGER AuditarInclusao ON [dbo].[caixa] 
FOR INSERT 
AS
declare @orcamento as varchar(10) ,@idCodigo as bigint
declare lista cursor for
select codigoorc,codigo from inserted

open lista
fetch next from lista
into @orcamento,@idCodigo

while @@fetch_status=0
begin

      insert into auditoria_caixa (numero_venda,acao,id) values(@orcamento,0,cast(@idCodigo as varchar(8))+'-0' )
 
      fetch next from lista
      into @orcamento,@idCodigo

end

close lista
deallocate lista







GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

