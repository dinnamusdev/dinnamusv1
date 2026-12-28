-- mata tabelas desnecessarias
if (select count(*) from sysobjects where name='sys~sequencial' and type='U')>0
   drop table [sys~sequencial]

if (select count(*) from sysobjects where name='vendedor_original' and type='U')>0
   drop table [vendedor_original]

if (select count(*) from sysobjects where name='tab1' and type='U')>0
   drop table [tab1]

go
--Cria campos auto-inc + chave primaria p/ tabela q não possuiam este campo

declare @sql varchar(1000)
declare @NomeTabela as varchar(100)
declare Lista Cursor for
select sysob.name 
	from sysobjects sysob
		where sysob.type='U' and not sysob.id in
(	
--Tabela q possuem campos auto-inc	
select distinct sysob2.id 
	from sysobjects sysob2 
		inner join syscolumns syscol2
			on sysob2.id=syscol2.id and syscol2.status=0x80
	where sysob2.type='U'
)
and
not sysob.id in
(
-- Tabela q possou PK	
 select sysob.id 
	from sysindexes sysind  
		inner join sysobjects sysob  
			on sysob.id=sysind.id  
		inner join sysindexkeys sysindkey  
			on sysindkey.id = sysob.id and sysindkey.indid=sysind.indid  
		inner join syscolumns syscol  on syscol.colid=sysindkey.colid  and syscol.id=sysob.id  
where  sysind.indid=1 and sysob.xtype='U'
)


open lista


while 1=1
begin

fetch next from lista
into @NomeTabela
if @@fetch_status<>0
   break	
   print 'Processando tabela ' + @NomeTabela
   set @sql= 'ALTER TABLE ' + @NomeTabela + ' ADD ChavePrimaria INT IDENTITY CONSTRAINT ChavePrimaria_' + @NomeTabela + ' PRIMARY KEY'
   exec(@sql)
   
end

close lista
deallocate lista
go



-- Cria chaves primarias para as tabela q não possuem
declare @sql varchar(1000)
declare @NomeTabela as varchar(100),@NomeColuna varchar(100)

declare lista cursor for

select distinct sysob2.name,syscol2.name
	from sysobjects sysob2 
		inner join syscolumns syscol2
			on syscol2.id=sysob2.id 
		where syscol2.status=128 and sysob2.xtype='U' and not sysob2.id in 
(
 select sysob.id 
	from sysindexes sysind  
		inner join sysobjects sysob  
			on sysob.id=sysind.id  
		inner join sysindexkeys sysindkey  
			on sysindkey.id = sysob.id and sysindkey.indid=sysind.indid  
		inner join syscolumns syscol  on syscol.colid=sysindkey.colid  and syscol.id=sysob.id  
where  sysind.indid=1 and sysob.xtype='U'
)
order by sysob2.name


open lista


while 1=1
begin

fetch next from lista
into @NomeTabela,@NomeColuna 
if @@fetch_status<>0
   break	
   print 'Processando tabela ' + @NomeTabela 
   set @sql = 'ALTER TABLE [dbo].['+ @NomeTabela +'] ADD ' +
              ' CONSTRAINT [ChavePrimaria_'+ @NomeTabela +'] PRIMARY KEY CLUSTERED ' +
	      ' ( ' +
			'['+ @NomeColuna +'] ' +
	      ' )  ON [PRIMARY] ' 

   exec(@sql)
   
end

close lista
deallocate lista
go








