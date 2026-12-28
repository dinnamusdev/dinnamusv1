SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS OFF 
GO


CREATE PROCEDURE BalanceteCaixa (@dDataInicial datetime,@dDataFinal datetime,@nLoja int,@nFilial as int)

 AS

SELECT pl.conta, 
	pl.Descricao,dbo.SomaValoresContaCaixa(pl.conta,@nLoja,@nFilial,@dDataInicial,@dDataFinal) Saldo ,
	fl.NomeFilial
FROM Planodecontas pl	
	INNER JOIN  filial fl
		on fl.codigoloja=pl.Loja and fl.Codigofilial =@nFilial
ORDER BY pl.conta

GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO


SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS OFF 
GO

CREATE FUNCTION dbo.FormataClassificacaoConta (@cContaOriginal varchar(30))  
RETURNS varchar(30)  AS  
BEGIN 

declare @novaconta varchar(30)
declare @ParteConta varchar(30)
declare @nInd int
set @NovaConta=''
set @ParteConta =''
set @nInd=1
set @cContaOriginal=@cContaOriginal +'.'

 
while @nInd <= len(ltrim(rtrim(@cContaOriginal)))
begin
	 

	if substring(@cContaOriginal,@nInd,1)='.'
	   begin
   	     -- print @ParteConta			
	      set @NovaConta =@NovaConta+ replicate('0',3-len(@ParteConta)) + @ParteConta + '.'
	      set @ParteConta=''
	   end	
	else
	   begin 	
   	      set @ParteConta=@ParteConta+substring(@cContaOriginal,@nInd,1)	

	   end

	set @nInd=@nInd+1
end


return left(@NovaConta,len(@NovaConta)-1)

END


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO


SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS OFF 
GO

SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS OFF 
GO


CREATE FUNCTION dbo.SomaValoresContaCaixa (@cConta varchar(20), @nLoja int, @nFilial int, @dDataInicial datetime, @dDataFinal datetime)  
RETURNS money AS  
BEGIN 
declare @nValorEntrada money
declare @nValorSaida money

select @nValorEntrada=sum(valor) from caixa where conta like @cConta + '%'  and loja=@nLoja and filial_mov=@nFilial and tipo='Entrada' and data >=@dDataInicial and data <=@dDataFinal
select @nValorSaida=sum(valor) from caixa where conta like @cConta + '%'  and loja=@nLoja and filial_mov=@nFilial and tipo='Saída' and data >=@dDataInicial and data <=@dDataFinal

return abs(isnull(@nValorEntrada,0) - isnull(@nValorSaida,0))

END



GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

