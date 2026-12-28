
-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

CREATE PROCEDURE Estoque
(
 @Filial int,
 @Grupo int,
 @Subgrupo int,
 @Fornecedor int,
 @Produto bigint,
 @Tabela int,
 @Fabricante int,
 @IdGrade bigint
)


AS

select distinct cp.Codigo,cp.nome Produto,ig.chaveunica IdChaveUnicaProduto ,f.nomefilial LocalEstoque,ef.Estoque,itp.Precovenda,cp.ultimopreco PrecoCompra,
	        ig.tamanho,ig.cor,l.nome Loja,ig.referencia,cp.francionado,cp.Chaveunica ChaveUnica_Cadproduto,isnull(max(fp.codigo) ,0) TemFornecedor

	From Cadproduto cp
		left outer join forneceproduto fp
			on fp.codigo=cp.chaveunica
		inner join Itensgradeproduto Ig
			on Ig.Codigo=Cp.Chaveunica
		inner join EstoqueFilial ef
			on ef.CodigoProduto=ig.Chaveunica
		Inner Join Filial f
			on f.CodigoFilial=ef.CodigoFilial
		inner join ItensTabelapreco Itp
			on itp.Codigoproduto=ig.chaveunica
		inner join Lojas l
			on  l.Codigo=cp.Loja
	where --not FP.CodigoForn is null  and
		(case when @Filial=0 then f.CodigoFilial else @Filial end)=f.CodigoFilial and
		(case when @Produto=0 then cp.chaveunica else @Produto end)=cp.chaveunica and
		(case when @Grupo=0 then isnull(cp.Grupo,0) else @Grupo end)=isnull(cp.Grupo,0) and
		(case when @SubGrupo=0 then isnull(cp.IdSubGrupo,0) else @subGrupo end)=isnull(cp.IdSubGrupo,0) and
		(case when @Fabricante=0 then isnull(cp.Fabricante,0) else @Fabricante end)=isnull(cp.Fabricante,0) and
		(case when @IdGrade=0 then ig.chaveunica else @IdGrade end)=ig.chaveunica and 		
		  itp.codigo=@Tabela 

	Group by cp.Codigo,cp.nome ,ig.chaveunica  ,f.nomefilial ,ef.Estoque,itp.Precovenda,cp.ultimopreco ,
	ig.tamanho,ig.cor,l.nome ,ig.referencia,cp.francionado,cp.Chaveunica,Fp.CodigoForn
	having  (case when @Fornecedor=0 then isnull(Fp.CodigoForn,0)  else @Fornecedor end  ) = isnull(Fp.CodigoForn,0)

order by cp.codigo
GO

If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-150507' )  >0 
   begin	
      print '1.1-DTI-150507 JA FOI EXECUTADO NESTE BANCO'  
   end
else
   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-150507' ,getdate(),'FERNANDO ZOE')

GO