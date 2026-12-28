
declare @id int

select @id = max(id) from off_modeloimpressoranaofiscal

if(@id) is null 
  set @id=1
else
  set @id=@id+1

if(select  count(*) from off_modeloimpressoranaofiscal where modeloimp ='Daruma DR-700')=0
begin
	INSERT INTO off_modeloimpressoranaofiscal(id, ModeloImp, CodigoAcionarGaveta, CodigoAcionarGuilhotina, codigocompactado, codigoiniciarimpressora, codigocentralizar, codigoesquerda, codigoesquerd)
	VALUES(@id, 'Daruma DR-700', '<27><112>', '<27><109>', '<27><15>', '<27><64>', '<27><106><49>', '<27><106><48>', '<27><106><48>')
end


