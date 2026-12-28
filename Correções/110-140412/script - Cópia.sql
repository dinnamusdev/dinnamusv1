-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-110-140412'
set @cUsuarioExecutor='Fernando'


If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  >0 
   begin	
      print @cVersaoScript + ' JA FOI EXECUTADO NESTE BANCO'
      return     
   end
else
   begin
	BEGIN TRANSACTION
	-- DOCUMENTACAO DA ATUALIZACAO EXECUTADA

	if (select count(*) from sysobjects where xtype='P' and name='SALDO_ESTOQUE')>0
	begin
		drop procedure SALDO_ESTOQUE
	end
		
	exec('
	CREATE   PROCEDURE SALDO_ESTOQUE(@Filial INT,@Produto INT,@Grupo INT,@SubGrupo INT,
@fabricante INT,@IdGrade INT,@Tabela INT,@Fornecedor INT,@TipoOpcao VARCHAR(20))

AS

select  cp.codigo,cp.nome,cp.ultimopreco,cp.precodecompra,cp.cor TemCor, cp.grade TemGrade,
	ig.chaveunica,ig.codicorprod,ig.cor,ig.tamanho,ig.referencia,ig.codbarraforn,
	itp.precovenda,
	f.nomefilial,ef.estoque,
	g.codigo codigogrupo, g.descricao nomegrupo,
	sg.codigo codigosubgrupo, sg.descricao nomesubgrupo,
	case 
		when isnull(ef.estoque,0) =0 
			then ''ZERADO'' 
			else (
				case when isnull(ef.estoque,0) > 0 
					then ''POSITIVO'' 
					else ''NEGATIVO'' 
			 	end
		              ) 
		end SITUACAOESTOQUE

	from cadproduto cp
		inner join itensgradeproduto ig
			on cp.chaveunica = ig.codigo
		inner join itenstabelapreco itp
			on itp.codigoproduto = ig.chaveunica
		inner join estoquefilial ef
			on ef.codigoproduto=ig.chaveunica
		inner join filial f
			on f.codigofilial = ef.codigofilial and f.codigoloja=ef.codigoloja
		inner join tabeladepreco tp
			on tp.chaveunica=itp.codigo
		left outer join grupo g
		        on cp.grupo = g.Codigo 
		left outer join subgrupo sg
		        on cp.idsubgrupo = sg.chaveunica
		left outer join fabricante fab
			on fab.codigo=cp.fabricante
		left outer join forneceproduto fp
			on fp.codigo=cp.chaveunica
	where  tp.chaveunica=@tabela 
		and @filial  = (case when @filial = 0 then @filial else  f.codigofilial end)
		and @produto = (case when @produto = 0 then @produto else  cp.codigo end)		
		and @idgrade = (case when @idgrade = 0 then @idgrade else  ig.chaveunica end)		
		and @grupo = (case when @grupo = 0 then @grupo else  g.codigo end)
		and @subgrupo = (case when @subgrupo = 0 then @subgrupo else  sg.codigo end)
		and @fabricante = (case when @fabricante = 0 then @fabricante else  cp.fabricante end)
		and @fornecedor = (case when @fornecedor = 0 then @fornecedor else fp.codigoforn end)
		and 
		(case 
		when isnull(ef.estoque,0) =0 
			then ''ZERADO'' 
			else (
				case when isnull(ef.estoque,0) > 0 
					then ''POSITIVO'' 
					else ''NEGATIVO'' 
			 	end
		              ) 
		end )  =  CASE WHEN @tipoopcao=''TODOS'' THEN
				(case 
				when isnull(ef.estoque,0) =0 
					then ''ZERADO'' 
					else (
						case when isnull(ef.estoque,0) > 0 
							then ''POSITIVO'' 
							else ''NEGATIVO''
					 	end
				              ) 
				end )

			  ELSE
		 		@tipoopcao
			  END')	



	if (select count(*) from sysobjects where xtype='P' and name='SALDO_ESTOQUE_TAMANHOS')>0
	begin
	   drop procedure SALDO_ESTOQUE_TAMANHOS
	end


	EXEC ('CREATE PROCEDURE SALDO_ESTOQUE_TAMANHOS(@Filial INT,@Produto INT,@Grupo INT,@SubGrupo INT,
@fabricante INT,@IdGrade INT,@Tabela INT,@Fornecedor INT,@TipoOpcao VARCHAR(20))

AS


select  ig.tamanho, sum(ef.estoque) estoque
	from cadproduto cp
		inner join itensgradeproduto ig
			on cp.chaveunica = ig.codigo
		inner join itenstabelapreco itp
			on itp.codigoproduto = ig.chaveunica
		inner join estoquefilial ef
			on ef.codigoproduto=ig.chaveunica
		inner join filial f
			on f.codigofilial = ef.codigofilial and f.codigoloja=ef.codigoloja
		inner join tabeladepreco tp
			on tp.chaveunica=itp.codigo
		left outer join grupo g
		        on cp.grupo = g.Codigo 
		left outer join subgrupo sg
		        on cp.idsubgrupo = sg.chaveunica
		left outer join fabricante fab
			on fab.codigo=cp.fabricante
		left outer join forneceproduto fp
			on fp.codigo=cp.chaveunica
	where  tp.chaveunica=@tabela 
		and @filial  = (case when @filial = 0 then @filial else  f.codigofilial end)
		and @produto = (case when @produto = 0 then @produto else  cp.codigo end)		
		and @idgrade = (case when @idgrade = 0 then @idgrade else  ig.chaveunica end)		
		and @grupo = (case when @grupo = 0 then @grupo else  g.codigo end)
		and @subgrupo = (case when @subgrupo = 0 then @subgrupo else  sg.codigo end)
		and @fabricante = (case when @fabricante = 0 then @fabricante else  cp.fabricante end)
		and @fornecedor = (case when @fornecedor = 0 then @fornecedor else fp.codigoforn end)
		and 
		(case 
		when isnull(ef.estoque,0) =0 
			then ''ZERADO'' 
			else (
				case when isnull(ef.estoque,0) > 0 
					then ''POSITIVO'' 
					else ''NEGATIVO'' 
			 	end
		              ) 
		end )  =  CASE WHEN @TipoOpcao=''TODOS'' THEN
				(case 
				when isnull(ef.estoque,0) =0 
					then ''ZERADO'' 
					else (
						case when isnull(ef.estoque,0) > 0 
							then ''POSITIVO'' 
							else ''NEGATIVO'' 
					 	end
				              ) 
				end )

			  ELSE
		 		@tipoopcao
			  END
		group by  ig.tamanho')
	 

	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






