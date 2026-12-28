CREATE TRIGGER ExclusaoGrupoServico ON [dbo].[gruposervico] 
FOR DELETE 
AS

declare @CodigoGrupo int
select @CodigoGrupo=Codigo from deleted

if (select count(*) from TabelaDeServicos where CodGrupo=@CodigoGrupo) > 0  
  begin
   raiserror( 'Não é possível a exclusão de Grupos que possuam serviços vinculados a ele',16,1)
   rollback
  end