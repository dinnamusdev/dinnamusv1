BEGIN TRAN

use principal
go
DECLARE @TESTE VARCHAR(2000)
declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-070406.1'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
       	
   end
 
else
    
	    
   ----************************** ---
   ----    INICIO DO SCRIPT	  ---	
   ----************************** ---
drop procedure [dbo].[PosicaoEstoqueFilial]
GO
SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS OFF 
GO

CREATE PROCEDURE PosicaoEstoqueFilial

 AS
declare @dDataInicial datetime,@dDataFinal datetime
declare @cCentroAdm int
declare @cTipoMov varchar(1)
select distinct @dDataInicial =Datai , @dDataFinal=dataf , @cCentroAdm = cast( ParTextoG as int)  , @cTipoMov =partexto1  from parRelatorios

SELECT   filial.ordem, 
	   Cadproduto.codigo,cadproduto.nome,
	  itensgradeproduto.referencia,
	 itenstabelapreco.precovenda,itenstabelapreco.codigo ChaveUnicaTabelaPreco,  
	Filial.NomeFilial,
             dbo.EstoqueFilial.Estoque, 
	dbo.DadosMoviEstoque.tipomov, 
             dbo.DadosMoviEstoque.loja, max(ParRelatorios.DataI) DataInicial , max(ParRelatorios.DataF) DataFinal,
            SUM(dbo.ItensMovEstoque.quantidade) AS TOTAIS
FROM     DadosMoviEstoque
	    INNER JOIN  dbo.itensmovestoque ON dbo.ItensMovEstoque.codigo = dbo.DadosMoviEstoque.codigo 
	 inner join itensgradeproduto on itensgradeproduto.chaveunica=itensmovestoque.codprod		
	  inner join cadproduto on itensgradeproduto.codigo = cadproduto.chaveunica	
	 inner join filial on filial.codigofilial=dadosmoviestoque.Codigofilial and filial.codigoloja=dadosmoviestoque.loja
	inner join itenstabelapreco on itenstabelapreco.codigoproduto=itensmovestoque.codprod
	inner join Parrelatorios on parrelatorios.codigo=dadosmoviestoque.loja
	inner join EstoqueFilial on EstoqueFilial.codigoproduto=ItensMovEstoque.Codprod 
		and EstoqueFilial.Codigofilial=Dadosmoviestoque.Codigofilial	
	
 
 

wHERE dbo.dadosmoviestoque.data >= @dDataInicial and dbo.dadosmoviestoque.data <=@dDataFinal
	and Filial.centroAdministrativo = @cCentroAdm and dadosmoviestoque.tipomov = @cTipoMov
	and itenstabelapreco.codigo=3
group by  filial.ordem, 
	   Cadproduto.codigo,cadproduto.nome,
	  itensgradeproduto.referencia,
	 itenstabelapreco.precovenda,itenstabelapreco.codigo ,  
	Filial.NomeFilial,
             dbo.EstoqueFilial.Estoque, 
	dbo.DadosMoviEstoque.tipomov, 
             dbo.DadosMoviEstoque.loja
order by itensgradeproduto.referencia
GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO
 
   ----************************** ---
   ----    FIM DO SCRIPT	  ---	
   ----************************** ---
  
    -- DOCUMENTACAO DA ATUALIZACAO EXECUTADA
	
   If (select count(*) from blv_dti where idScriptAtualizacao = '1.1-DTI-070406.1' )  =0 
       begin
          insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values ('1.1-DTI-070406.1' ,getdate(),'Fernando')
          Print 'Script 1.1-DTI-070406.1 EXECUTADO COM SUCESSO !!!!'
       end
 

IF @@ERROR <> 0 
   ROLLBACK TRAN
ELSE
   COMMIT TRAN	
 


