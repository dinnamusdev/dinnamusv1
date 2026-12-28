---181-150616


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigocompactado' and 
	lower(table_name)='off_modeloimpressoranaofiscal')=0 
begin
	alter table off_modeloimpressoranaofiscal add codigocompactado varchar(100) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigoiniciarimpressora' and 
	lower(table_name)='off_modeloimpressoranaofiscal')=0 
begin
	alter table off_modeloimpressoranaofiscal add codigoiniciarimpressora varchar(100) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigocentralizar' and 
	lower(table_name)='off_modeloimpressoranaofiscal')=0 
begin
	alter table off_modeloimpressoranaofiscal add codigocentralizar varchar(100) null
end


if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigoesquerd' and 
	lower(table_name)='off_modeloimpressoranaofiscal')=0 
begin
	alter table off_modeloimpressoranaofiscal add codigoesquerd varchar(100) null
end

if(select count(*) from INFORMATION_SCHEMA.COLUMNS 
	where lower(column_name)='codigoesquerda' and 
	lower(table_name)='off_modeloimpressoranaofiscal')=0 
begin
	alter table off_modeloimpressoranaofiscal add codigoesquerda varchar(100) null
end



exec('update off_modeloimpressoranaofiscal
	set codigocompactado=''<27><33><1>'',
	    codigoiniciarimpressora=''<27><64>'',
	    codigocentralizar=''<27><97><1>'',
	    codigoesquerd=''<27><97><0>''	
where modeloimp <> ''Daruma''')
		 
		

exec('update off_modeloimpressoranaofiscal
	set codigocompactado=''<27><15>'',
	    codigoiniciarimpressora=''<27><64>'',
	    codigocentralizar=''<27><106><49>'',
	    CodigoAcionarGuilhotina=''<27><109>'',
	    CodigoAcionarGaveta=''<27><112>'',
	    codigoesquerd=''<27><106><48>''	
where modeloimp = ''Daruma''')
		 


--select * from off_modeloimpressoranaofiscal