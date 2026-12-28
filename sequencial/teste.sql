declare @nTentativa int
declare @nCodigo bigint
set @nTentativa=1

while @nTentativa<=1000
begin
	exec GerarNovoSequencialTabela 'Dadosorc' ,@nCodigo output 
	print @nCodigo
	set @nTentativa=@nTentativa+1
end



