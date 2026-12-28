-- Obs Executar o script2 para concluir a atualização

--use principal
go

declare @cVersaoScript varchar(20)
declare @cUsuarioExecutor as varchar(50)

set @cVersaoScript ='1.1-DTI-112-300412'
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

	exec('

		alter vIEW dbo.DETALHES_FINAL_TOTAL_VENDEDOR
	AS
	SELECT     TOP 100 PERCENT CAST(dbo.dadosorc.codvendedor AS int) AS CodigoVendedor, dbo.dadosorc.vendedor AS Vendedor, SUM(dbo.pagtoorc.valor) 
	                      AS ValorVendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.pagtoorc.ControleCX
	FROM         dbo.dadosorc INNER JOIN
	                      dbo.pagtoorc ON dbo.dadosorc.codigo = dbo.pagtoorc.codigo
	WHERE     (dbo.dadosorc.recebido = ''S'') AND (dbo.dadosorc.feito <> ''U'')
	GROUP BY dbo.dadosorc.codvendedor, dbo.dadosorc.vendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.pagtoorc.ControleCX
	UNION
	SELECT     CAST(dadosorc.codvendedor AS int) AS CodigoVendedor, dadosorc.vendedor AS Vendedor, SUM(pagtounif.valor) AS ValorVendedor, dbo.dadosorc.data, 
	                      dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dbo.dadosorc.objetocaixa, dbo.dadosorc.ControleCX
	FROM         notasunificadas INNER JOIN
	                      pagtounif ON notasunificadas.docgerado = pagtounif.codigo AND notasunificadas.nota = pagtounif.NOTA INNER JOIN
	                      dadosorc ON notasunificadas.nota = dadosorc.codigo
	WHERE     (dbo.dadosorc.recebido = ''S'') AND (dbo.dadosorc.feito = ''U'')
	GROUP BY dadosorc.codvendedor, dadosorc.vendedor, dbo.dadosorc.data, dbo.dadosorc.loja, dbo.dadosorc.codcaixa, dadosorc.objetocaixa, dbo.dadosorc.ControleCX

	UNION
	SELECT     TOP 100 PERCENT CAST(dbo.atendimento.codatendente AS int) AS CodigoVendedor, dbo.atendimento.nomeatendente+''-(OS)'' AS Vendedor, SUM(dbo.PagtoServico.valor) 
	                      AS ValorVendedor, dbo.PagtoServico.data, dbo.Atendimento.loja, dbo.PagtoServico.codcaixa, dbo.PagtoServico.objetocaixa, dbo.PagtoServico.ControleCX
	FROM         dbo.Atendimento INNER JOIN
	                      dbo.PagtoServico ON dbo.Atendimento.codigo = dbo.PagtoServico.codigo
	 
	GROUP BY dbo.Atendimento.codatendente, dbo.Atendimento.nomeatendente+''-(OS)'', dbo.PagtoServico.data, dbo.Atendimento.loja, dbo.PagtoServico.codcaixa, dbo.PagtoServico.objetocaixa, 
	                      dbo.PagtoServico.ControleCX


	')		 

	
	COMMIT TRAN
	If (select count(*) from blv_dti where idScriptAtualizacao = @cVersaoScript )  =0 
	   insert into blv_dti (idScriptAtualizacao ,DataExecucao,RespExecucao) values (@cVersaoScript ,getdate(),@cUsuarioExecutor)
	print 'Script ' +  @cVersaoScript +  ' EXECUTADO COM SUCESSO !!!!'

end

-- delete from blv_dti where idScriptAtualizacao='1.1-DTI-110-140412'






