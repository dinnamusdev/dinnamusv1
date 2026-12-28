--4
set nocount on
declare @nCodigo bigint
declare @nConta int
set @nConta=1
while @nConta <=10000
begin
	exec GerarNovoSequencialTabela 'dadosorc','05/14/08',@nCodigo output
	print @nCodigo
	set @nConta=@nConta+1

end

set nocount off


