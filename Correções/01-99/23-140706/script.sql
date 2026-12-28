
alter table caixa add saldo money null
go
SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS OFF 
GO

CREATE PROCEDURE AtualizaSaldoCaixa
(@dDataInicial datetime,@dDataFinal datetime, @nLoja int, @cControleCX varchar(20))

 AS


declare @saldo money 
declare @codigo int , @tipo varchar(1) , @data datetime, @valor money

if len(rtrim(@cControleCX))= 0 
begin
	declare Caixa cursor for
	SELECT     codigo,tipo, valor FROM       caixa where data >=@dDataInicial and data <=@dDataFinal and loja=@nLoja order by codigo
end
else
begin
	declare Caixa cursor for
	SELECT     codigo,tipo, valor FROM       caixa where controlecx=@cControlecx order by codigo
end
set @saldo=0

open caixa
fetch next from caixa
into @codigo,@tipo  , @valor 


while @@fetch_status=0
begin
	
	if @Tipo ='E'
	   set @saldo=@saldo+@valor
	else
           set @saldo=@saldo-@valor
    	
	update caixa set saldo=@saldo where codigo=@codigo  	

	fetch next from caixa
	into @codigo,@tipo  , @valor 

end
GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

