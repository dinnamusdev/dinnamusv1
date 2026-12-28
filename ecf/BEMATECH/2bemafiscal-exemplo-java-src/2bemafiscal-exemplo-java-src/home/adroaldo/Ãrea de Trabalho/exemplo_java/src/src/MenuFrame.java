import bemajava.*;

import javax.swing.*;
import javax.swing.border.Border;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;

public class MenuFrame extends JFrame 
{
	private JLabel FunctionReturn, PrinterStatus;
	public int iReturn;

	protected void setStatusBarFunctionReturn(int iValue)
	{
		FunctionReturn.setText(" Retorno da Função: " + Integer.toString(iValue));
	}
	
	protected void setStatusBarPrinterStatus()
	{
		BemaInteger iACK = new BemaInteger();
		BemaInteger iST1 = new BemaInteger();
		BemaInteger iST2 = new BemaInteger();
		BemaInteger iST3 = new BemaInteger();
		
		Bematech.RetornoImpressoraMFD(iACK, iST1, iST2, iST3);
		PrinterStatus.setText(" Status da Impressora: ACK: " + Integer.toString(iACK.number) + ", ST1: " + Integer.toString(iST1.number) + ", ST2: " + Integer.toString(iST2.number)+ ", ST3: " + Integer.toString(iST3.number));
	}
	
	protected void setMessageDialog(String strMessage)
	{
		JOptionPane.showMessageDialog(null, strMessage, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	protected void setMessageDialog(String strMessage, String strValue)
	{
		JOptionPane.showMessageDialog(null, strMessage + strValue, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	protected void setMessageDialog(String strMessage, int value)
	{
		JOptionPane.showMessageDialog(null, strMessage + value, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	protected void setMessageDialog(String strMessage1, String strValue1, String strMessage2, String strValue2)
	{
		JOptionPane.showMessageDialog(null, strMessage1 + strValue1 + "\n" + strMessage2 + strValue2, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	protected void setMessageDialog(String strMessage1, String strValue1, String strMessage2, String strValue2, String strMessage3, String strValue3)
	{
		JOptionPane.showMessageDialog(null, strMessage1 + strValue1 + "\n" + strMessage2 + strValue2 + "\n" + strMessage3 + strValue3, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	protected void setMessageDialog(String strMessage1, String strValue1, String strMessage2, String strValue2, String strMessage3, String strValue3, String strMessage4, String strValue4)
	{
		JOptionPane.showMessageDialog(null, strMessage1 + strValue1 + "\n" + strMessage2 + strValue2 + "\n" + strMessage3 + strValue3 + "\n" + strMessage4 + strValue4, "Retorno", JOptionPane.INFORMATION_MESSAGE);
	}
	
	public MenuFrame()
	{
		super("Aplicativo Exemplo - Biblioteca Fiscal Java");
		
		JMenu fileMenuCupomFiscal = new JMenu("Cupom Fiscal");
		JMenuItem menuAbreBilhetePassagem = new JMenuItem("Abre Bilhete Passagem");
		menuAbreBilhetePassagem.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreBilhetePassagem("1", "1", "Curitiba", "São Paulo", "Leito", "123", "Carlos", "Penha", "11/01/09", "23:30:00", "15", "D11"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuAbreBilhetePassagemMFD = new JMenuItem("Abre Bilhete Passagem MFD");
		menuAbreBilhetePassagemMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreBilhetePassagemMFD("Curitiba", "São Paulo", "Curitiba/São Paulo - Leito", "Penha", "11/01/09", "23:30:00", "15", "D11", "3", "1.234.567-8", "Getúlio Vargas", "Av. da República, 1500", "PR"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuAbreCupom = new JMenuItem("Abre Cupom");
		menuAbreCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreCupom("123.456.789-10"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAbreCupomMFD = new JMenuItem("Abre Cupom MFD");
		menuAbreCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreCupomMFD("123.456.789-10", "Nome do Cliente", "Endereço do Cliente"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAcrescimoDescontoItemMFD = new JMenuItem("Acréscimo/Desconto Item MFD");
		menuAcrescimoDescontoItemMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcrescimoDescontoItemMFD("001", "A", "$", "10,00"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAcrescimoDescontoSubtotalMFD = new JMenuItem("Acréscimo/Desconto Subtotal MFD");
		menuAcrescimoDescontoSubtotalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcrescimoDescontoSubtotalMFD("D", "%", "10,00"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAumentaDescricaoItem = new JMenuItem("Aumenta Descrição Item");
		menuAumentaDescricaoItem.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AumentaDescricaoItem("Pode-se preencher então uma descrição bem longa com até 200 caracteres, ou seja, longa, bem longa");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAutenticacao = new JMenuItem("Autenticação");
		menuAutenticacao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.Autenticacao();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAutenticacaoMFD = new JMenuItem("Autenticação MFD");
		menuAutenticacaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AutenticacaoMFD("5", "Autenticação Mecânica");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaAcrescimoDescontoItemMFD = new JMenuItem("Cancela Acréscimo/Desconto Item MFD");
		menuCancelaAcrescimoDescontoItemMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaAcrescimoDescontoItemMFD("A", "001");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaAcrescimoDescontoSubtotalMFD = new JMenuItem("Cancela Acréscimo/Desconto Subtotal MFD");
		menuCancelaAcrescimoDescontoSubtotalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaAcrescimoDescontoSubtotalMFD("D");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaCupom = new JMenuItem("Cancela Cupom");
		menuCancelaCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaCupom();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaCupomMFD = new JMenuItem("Cancela Cupom MFD");
		menuCancelaCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaCupomMFD("123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaItemAnterior = new JMenuItem("Cancela Item Anterior");
		menuCancelaItemAnterior.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaItemAnterior();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaItemGenerico = new JMenuItem("Cancela Item Genérico");
		menuCancelaItemGenerico.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaItemGenerico("002");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCupomAdicionalMFD = new JMenuItem("Cupom Adicional MFD");
		menuCupomAdicionalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CupomAdicionalMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEfetuaFormaPagamento = new JMenuItem("Efetua Forma Pagamento");
		menuEfetuaFormaPagamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaFormaPagamento("Dinheiro", "100,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEfetuaFormaPagamentoDescricaoForma = new JMenuItem("Efetua Forma Pagamento Descrição Forma");
		menuEfetuaFormaPagamentoDescricaoForma.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaFormaPagamentoDescricaoForma("Cartão", "254,68", "Vencimento em 25/12/2009");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEfetuaFormaPagamentoIndice = new JMenuItem("Efetua Forma Pagamento Índice");
		menuEfetuaFormaPagamentoIndice.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaFormaPagamentoIndice("01", "1000,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuEfetuaFormaPagamentoIndiceMFD = new JMenuItem("Efetua Forma Pagamento Índice MFD");
		menuEfetuaFormaPagamentoIndiceMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaFormaPagamentoIndiceMFD("01", "1000,00", "3", "Compra Parcelada");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEfetuaFormaPagamentoMFD = new JMenuItem("Efetua Forma Pagamento MFD");	
		menuEfetuaFormaPagamentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaFormaPagamentoMFD("Dinheiro", "1000,00", "3", "Compra Parcelada");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	
		
		JMenuItem menuEstornoFormasPagamento = new JMenuItem("Estorno Formas Pagamento");
		menuEstornoFormasPagamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EstornoFormasPagamento("Cartão", "Dinheiro", "254,68");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	

		JMenuItem menuFechaCupom = new JMenuItem("Fecha Cupom");
		menuFechaCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaCupom("Cartão", "A", "$", "01,00", "1000,00", "Obrigado, volte sempre!!");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	

		JMenuItem menuFechaCupomResumido = new JMenuItem("Fecha Cupom Resumido");
		menuFechaCupomResumido.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaCupomResumido("Cartão", "1000,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	
		
		JMenuItem menuIniciaFechamentoCupom = new JMenuItem("Inicia Fechamento Cupom");
		menuIniciaFechamentoCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.IniciaFechamentoCupom("D", "%", "05,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	

		JMenuItem menuIniciaFechamentoCupomMFD = new JMenuItem("Inicia Fechamento Cupom MFD");
		menuIniciaFechamentoCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.IniciaFechamentoCupomMFD("X", "%", "05,00", "02,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);	

		JMenuItem menuSubTotalizaCupomMFD = new JMenuItem("Subtotaliza Cupom MFD");
		menuSubTotalizaCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.SubTotalizaCupomMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuTerminaFechamentoCupom = new JMenuItem("Termina Fechamento Cupom");
		menuTerminaFechamentoCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.TerminaFechamentoCupom("Obrigado, volte sempre !!");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuTerminaFechamentoCupomCodigoBarrasMFD = new JMenuItem("Termina Fechamento Cupom Código de Barras MFD");
		menuTerminaFechamentoCupomCodigoBarrasMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.TerminaFechamentoCupomCodigoBarrasMFD("Obrigado, volte sempre !!!", "EAN13", "123456789012", 100, 1, 3, 0, 5, 4, 5);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuTotalizaCupomMFD = new JMenuItem("Totaliza Cupom MFD");
		menuTotalizaCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.TotalizaCupomMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuUsaUnidadeMedida = new JMenuItem("Usa Unidade de Medida");
		menuUsaUnidadeMedida.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.UsaUnidadeMedida("Lb");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuVendeItem = new JMenuItem("Vende Item"); 
		menuVendeItem.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.VendeItem("1712", "Barril de Petróleo", "0800", "I", "5", 2, "50,00", "%", "01,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuVendeItemArredondamentoMFD = new JMenuItem("Vende Item Arredondamento MFD");
		menuVendeItemArredondamentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.VendeItemArredondamentoMFD("1712", "Barril de Petróleo", "II", "kg", "2,030", "1,000", "0,00", "0,00", 1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
	
		JMenuItem menuVendeItemDepartamento = new JMenuItem("Vende Item Departamento");
		menuVendeItemDepartamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.VendeItemDepartamento("1712", "Barril de Petróleo", "0800", "50,00", "5", "0", "0", "01", "UN"); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileMenuCupomFiscal.add(menuAbreBilhetePassagem);
		fileMenuCupomFiscal.add(menuAbreBilhetePassagemMFD);
		fileMenuCupomFiscal.add(menuAbreCupom);
		fileMenuCupomFiscal.add(menuAbreCupomMFD);
		fileMenuCupomFiscal.add(menuAcrescimoDescontoItemMFD);
		fileMenuCupomFiscal.add(menuAcrescimoDescontoSubtotalMFD);
		fileMenuCupomFiscal.add(menuAumentaDescricaoItem);
		fileMenuCupomFiscal.add(menuAutenticacao);
		fileMenuCupomFiscal.add(menuAutenticacaoMFD);
		fileMenuCupomFiscal.add(menuCancelaAcrescimoDescontoItemMFD);
		fileMenuCupomFiscal.add(menuCancelaAcrescimoDescontoSubtotalMFD);
		fileMenuCupomFiscal.add(menuCancelaCupom);
		fileMenuCupomFiscal.add(menuCancelaCupomMFD);
		fileMenuCupomFiscal.add(menuCancelaItemAnterior);
		fileMenuCupomFiscal.add(menuCancelaItemGenerico);
		fileMenuCupomFiscal.add(menuCupomAdicionalMFD);
		fileMenuCupomFiscal.add(menuEfetuaFormaPagamento);
		fileMenuCupomFiscal.add(menuEfetuaFormaPagamentoDescricaoForma);
		fileMenuCupomFiscal.add(menuEfetuaFormaPagamentoIndice);
		fileMenuCupomFiscal.add(menuEfetuaFormaPagamentoIndiceMFD);
		fileMenuCupomFiscal.add(menuEfetuaFormaPagamentoMFD);
		fileMenuCupomFiscal.add(menuEstornoFormasPagamento);
		fileMenuCupomFiscal.add(menuFechaCupom);
		fileMenuCupomFiscal.add(menuFechaCupomResumido);
		fileMenuCupomFiscal.add(menuIniciaFechamentoCupom);
		fileMenuCupomFiscal.add(menuIniciaFechamentoCupomMFD);
		fileMenuCupomFiscal.add(menuSubTotalizaCupomMFD);
		fileMenuCupomFiscal.add(menuTerminaFechamentoCupom);
		fileMenuCupomFiscal.add(menuTerminaFechamentoCupomCodigoBarrasMFD);
		fileMenuCupomFiscal.add(menuTotalizaCupomMFD);
		fileMenuCupomFiscal.add(menuUsaUnidadeMedida);
		fileMenuCupomFiscal.add(menuVendeItem);
		fileMenuCupomFiscal.add(menuVendeItemArredondamentoMFD);
		fileMenuCupomFiscal.add(menuVendeItemDepartamento);
		
		JMenu fileMenuOperacoesNaoFiscais = new JMenu("Operações Não Fiscais");
		JMenuItem menuAbreComprovanteNaoFiscalVinculado = new JMenuItem("Abre Comprovante Não Fiscal Vinculado");
		menuAbreComprovanteNaoFiscalVinculado.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreComprovanteNaoFiscalVinculado("Cartão", "", "");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAbreComprovanteNaoFiscalVinculadoMFD = new JMenuItem("Abre Comprovante Não Fiscal Vinculado MFD");
		menuAbreComprovanteNaoFiscalVinculadoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreComprovanteNaoFiscalVinculadoMFD("Cartão", "", "", "123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAbreRecebimentoNaoFiscalMFD = new JMenuItem("Abre Recebimento Não Fiscal MFD");
		menuAbreRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreRecebimentoNaoFiscalMFD("123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAbreRelatorioGerencialMFD = new JMenuItem("Abre Relatório Gerencial MFD");
		menuAbreRelatorioGerencialMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AbreRelatorioGerencialMFD("01");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAcionaGuilhotinaMFD = new JMenuItem("Aciona Guilhotina MFD");
		menuAcionaGuilhotinaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcionaGuilhotinaMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAcrescimoDescontoSubtotalRecebimentoMFD = new JMenuItem("Acréscimo/Desconto Subtotal Recebimento MFD");
		menuAcrescimoDescontoSubtotalRecebimentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcrescimoDescontoSubtotalRecebimentoMFD("D", "$", "10,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAcrescimoItemNaoFiscalMFD = new JMenuItem("Acréscimo Item Não Fiscal MFD");
		menuAcrescimoItemNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcrescimoItemNaoFiscalMFD("001", "A", "$", "01,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaGuilhotinaMFD = new JMenuItem("Ativa/Desativa Guilhotina MFD");
		menuAtivaDesativaGuilhotinaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaGuilhotinaMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAvancaPapelAcionaGuilhotinaMFD = new JMenuItem("Avança Papel Aciona Guilhotina MFD");
		menuAvancaPapelAcionaGuilhotinaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AvancaPapelAcionaGuilhotinaMFD(5, 1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaAcrescimoDescontoSubtotalRecebimentoMFD = new JMenuItem("Cancela Acréscimo/Desconto Subtotal Recebimento MFD");
		menuCancelaAcrescimoDescontoSubtotalRecebimentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaAcrescimoDescontoSubtotalRecebimentoMFD("D");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaAcrescimoNaoFiscalMFD = new JMenuItem("Cancela Acréscimo Não Fiscal MFD");
		menuCancelaAcrescimoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaAcrescimoNaoFiscalMFD("001", "A");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaItemNaoFiscalMFD = new JMenuItem("Cancela Item Não Fiscal MFD");
		menuCancelaItemNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaItemNaoFiscalMFD("001");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuCancelaRecebimentoNaoFiscalMFD = new JMenuItem("Cancela Recebimento Não Fiscal MFD");
		menuCancelaRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaRecebimentoNaoFiscalMFD("123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem subMenuCodigoBarras = new JMenu("Código de Barras");
		
		JMenuItem meunCodigoBarrasCODABARMFD = new JMenuItem("Código de Barras CODABAR MFD");
		meunCodigoBarrasCODABARMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasCODABARMFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasCODE128MFD = new JMenuItem("Código de Barras CODE128 MFD");
		meunCodigoBarrasCODE128MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasCODE128MFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasCODE39MFD = new JMenuItem("Código de Barras CODE39 MFD");
		meunCodigoBarrasCODE39MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasCODE39MFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasCODE93MFD = new JMenuItem("Código de Barras CODE93 MFD");
		meunCodigoBarrasCODE93MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasCODE93MFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasEAN13MFD = new JMenuItem("Código de Barras EAN13 MFD");
		meunCodigoBarrasEAN13MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasEAN13MFD("1234567");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasEAN8MFD = new JMenuItem("Código de Barras EAN8 MFD");
		meunCodigoBarrasEAN8MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasEAN8MFD("1234567");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasISBNMFD = new JMenuItem("Código de Barras ISBN MFD");
		meunCodigoBarrasISBNMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasISBNMFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasITFMFD = new JMenuItem("Código de Barras ITF MFD");
		meunCodigoBarrasITFMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasITFMFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasMSIMFD = new JMenuItem("Código de Barras MSI MFD");
		meunCodigoBarrasMSIMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasMSIMFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasPDF417MFD = new JMenuItem("Código de Barras PDF417 MFD");
		meunCodigoBarrasPDF417MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasPDF417MFD(1, 8, 4, 28, "12345678910");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasPLESSEYMFD = new JMenuItem("Código de Barras PLESSEY MFD");
		meunCodigoBarrasPLESSEYMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasPLESSEYMFD("123456789");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasUPCAMFD = new JMenuItem("Código de Barras UPCA MFD");
		meunCodigoBarrasUPCAMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasUPCAMFD("123456");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem meunCodigoBarrasUPCEMFD = new JMenuItem("Código de Barras UPCE MFD");
		meunCodigoBarrasUPCEMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CodigoBarrasUPCEMFD("123456");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuConfiguraCodigoBarrasMFD = new JMenuItem("Configura Código Barras MFD");
		menuConfiguraCodigoBarrasMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ConfiguraCodigoBarrasMFD(180, 0, 0, 0, 5);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEfetuaRecebimentoNaoFiscalMFD = new JMenuItem("Efetua Recebimento Não Fiscal MFD");
		menuEfetuaRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EfetuaRecebimentoNaoFiscalMFD("01", "35,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuEstornoNaoFiscalVinculadoMFD = new JMenuItem("Estorno Não Fiscal Vinculado MFD");
		menuEstornoNaoFiscalVinculadoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EstornoNaoFiscalVinculadoMFD("123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEstornoNaoFiscalVinculadoPosteriorMFD = new JMenuItem("Estorno Não Fiscal Vinculado Posterior MFD");
		menuEstornoNaoFiscalVinculadoPosteriorMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  	
				int iNumeroCupom, iNumeroCOO, iNumeroCOO_CDC = 0;
				BemaString strNumeroCupom = new BemaString();
				Bematech.NumeroCupom(strNumeroCupom);
				
				iNumeroCupom = Integer.parseInt(strNumeroCupom.buffer);
				iNumeroCOO = iNumeroCupom - 2;
				iNumeroCOO_CDC = iNumeroCupom - 1;
				
				iReturn = Bematech.EstornoNaoFiscalVinculadoPosteriorMFD("Cartão", "254,68", Integer.toString(iNumeroCOO), Integer.toString(iNumeroCOO_CDC), "123.456.789-10", "Nome do Cliente", "Endereço do Cliente");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuFechaComprovanteNaoFiscalVinculado = new JMenuItem("Fecha Comprovante Não Fiscal Vinculado");
		menuFechaComprovanteNaoFiscalVinculado.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaComprovanteNaoFiscalVinculado();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuFechaRecebimentoNaoFiscalMFD = new JMenuItem("Fecha Recebimento Não Fiscal MFD");
		menuFechaRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaRecebimentoNaoFiscalMFD("Obrigado. Volte Sempre!!");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuFechaRelatorioGerencial = new JMenuItem("Fecha Relatório Gerencial");
		menuFechaRelatorioGerencial.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaRelatorioGerencial();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuIniciaFechamentoRecebimentoNaoFiscalMFD = new JMenuItem("Inicia Fechamento Recebimento Não Fiscal MFD");
		menuIniciaFechamentoRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.IniciaFechamentoRecebimentoNaoFiscalMFD("X", "%", "12,00", "10,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuLinhasEntreCupons = new JMenuItem("Linhas Entre Cupons");
		menuLinhasEntreCupons.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LinhasEntreCupons(12); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRecebimentoNaoFiscal = new JMenuItem("Recebimento Não Fiscal");
		menuRecebimentoNaoFiscal.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RecebimentoNaoFiscal("01", "50,00", "Dinheiro");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuReimpressaoNaoFiscalVinculadoMFD = new JMenuItem("Reimpressão Não Fiscal Vinculado MFD");
		menuReimpressaoNaoFiscalVinculadoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ReimpressaoNaoFiscalVinculadoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRelatorioGerencial = new JMenuItem("Relatório Gerencial");
		menuRelatorioGerencial.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RelatorioGerencial("Texto a ser impresso em um relatório gerencial. Seu conteúdo é livre, passível de qualquer texto.");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuResetaImpressora = new JMenuItem("Reseta Impressora");
		menuResetaImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ResetaImpressora();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuSangria = new JMenuItem("Sangria");
		menuSangria.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.Sangria("1500,00");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuSegundaViaNaoFiscalVinculadoMFD = new JMenuItem("Segunda Via Não Fiscal Vinculado MFD");
		menuSegundaViaNaoFiscalVinculadoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.SegundaViaNaoFiscalVinculadoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuSubtotalizaRecebimentoMFD = new JMenuItem("Subtotaliza Recebimento MFD");
		menuSubtotalizaRecebimentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.SubTotalizaRecebimentoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuSuprimento = new JMenuItem("Suprimento");
		menuSuprimento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.Suprimento("1000,00", "Dinheiro");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuTotalizaRecebimentoMFD = new JMenuItem("Totaliza Recebimento MFD");
		menuTotalizaRecebimentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.TotalizaRecebimentoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuUsaComprovanteNaoFiscalVinculado = new JMenuItem("Usa Comprovante Não Fiscal Vinculado");
		menuUsaComprovanteNaoFiscalVinculado.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.UsaComprovanteNaoFiscalVinculado("Texto a ser impresso no comprovante fiscal não vinculado. Ele será impresso desta maneira.");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuUsaComprovanteNaoFiscalVinculadoTEF = new JMenuItem("Usa Comprovante Não Fiscal Vinculado TEF");
		menuUsaComprovanteNaoFiscalVinculadoTEF.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.UsaComprovanteNaoFiscalVinculadoTEF("Texto a ser impresso no comprovante fiscal não vinculado TEF. Ele será impresso desta maneira.");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuUsaRelatorioGerencialMFD = new JMenuItem("Usa Relatório Gerencial MFD");	
		menuUsaRelatorioGerencialMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.UsaRelatorioGerencialMFD("Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuUsaRelatorioGerencialMFDTEF = new JMenuItem("Usa Relatório Gerencial MFD TEF");	
		menuUsaRelatorioGerencialMFDTEF.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.UsaRelatorioGerencialMFDTEF("Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso        Texto a ser impresso");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileMenuOperacoesNaoFiscais.add(menuAbreComprovanteNaoFiscalVinculado);
		fileMenuOperacoesNaoFiscais.add(menuAbreComprovanteNaoFiscalVinculadoMFD);
		fileMenuOperacoesNaoFiscais.add(menuAbreRecebimentoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuAbreRelatorioGerencialMFD);
		fileMenuOperacoesNaoFiscais.add(menuAcionaGuilhotinaMFD);
		fileMenuOperacoesNaoFiscais.add(menuAcrescimoDescontoSubtotalRecebimentoMFD);
		fileMenuOperacoesNaoFiscais.add(menuAcrescimoItemNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuAtivaDesativaGuilhotinaMFD);
		fileMenuOperacoesNaoFiscais.add(menuAvancaPapelAcionaGuilhotinaMFD);
		fileMenuOperacoesNaoFiscais.add(menuCancelaAcrescimoDescontoSubtotalRecebimentoMFD);
		fileMenuOperacoesNaoFiscais.add(menuCancelaAcrescimoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuCancelaItemNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuCancelaRecebimentoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(subMenuCodigoBarras);
		subMenuCodigoBarras.add(meunCodigoBarrasCODABARMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasCODE128MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasCODE39MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasCODE93MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasEAN13MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasEAN8MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasISBNMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasITFMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasMSIMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasPDF417MFD);
		subMenuCodigoBarras.add(meunCodigoBarrasPLESSEYMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasUPCAMFD);
		subMenuCodigoBarras.add(meunCodigoBarrasUPCEMFD);
		subMenuCodigoBarras.add(menuConfiguraCodigoBarrasMFD);
		fileMenuOperacoesNaoFiscais.add(menuEfetuaRecebimentoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuEstornoNaoFiscalVinculadoMFD);
		fileMenuOperacoesNaoFiscais.add(menuEstornoNaoFiscalVinculadoPosteriorMFD);
		fileMenuOperacoesNaoFiscais.add(menuFechaComprovanteNaoFiscalVinculado);
		fileMenuOperacoesNaoFiscais.add(menuFechaRecebimentoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuFechaRelatorioGerencial);
		fileMenuOperacoesNaoFiscais.add(menuIniciaFechamentoRecebimentoNaoFiscalMFD);
		fileMenuOperacoesNaoFiscais.add(menuLinhasEntreCupons);
		fileMenuOperacoesNaoFiscais.add(menuRecebimentoNaoFiscal);
		fileMenuOperacoesNaoFiscais.add(menuReimpressaoNaoFiscalVinculadoMFD);
		fileMenuOperacoesNaoFiscais.add(menuRelatorioGerencial);
		fileMenuOperacoesNaoFiscais.add(menuResetaImpressora);
		fileMenuOperacoesNaoFiscais.add(menuSangria);
		fileMenuOperacoesNaoFiscais.add(menuSegundaViaNaoFiscalVinculadoMFD);
		fileMenuOperacoesNaoFiscais.add(menuSubtotalizaRecebimentoMFD);
		fileMenuOperacoesNaoFiscais.add(menuSuprimento);
		fileMenuOperacoesNaoFiscais.add(menuTotalizaRecebimentoMFD);
		fileMenuOperacoesNaoFiscais.add(menuUsaComprovanteNaoFiscalVinculado);
		fileMenuOperacoesNaoFiscais.add(menuUsaComprovanteNaoFiscalVinculadoTEF);
		fileMenuOperacoesNaoFiscais.add(menuUsaRelatorioGerencialMFD);
		fileMenuOperacoesNaoFiscais.add(menuUsaRelatorioGerencialMFDTEF);
		
		JMenu fileMenuRelatoriosFiscais = new JMenu("Relatórios Fiscais");
		
		JMenuItem menuFechaRelatorioXZ = new JMenuItem("Fecha Relatório X ou Z");
		menuFechaRelatorioXZ.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechaRelatorioXouZ();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem subMenuLeituraMemoriaFiscal = new JMenu("Leitura da Memória Fiscal");
		
		JMenuItem menuLeituraMemoriaFiscalData = new JMenuItem("Leitura Memória Fiscal Data");
		menuLeituraMemoriaFiscalData.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalData("01/01/2009", "30/01/2009");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalDataMFD = new JMenuItem("Leitura Memória Fiscal Data MFD");
		menuLeituraMemoriaFiscalDataMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalDataMFD("01/01/2009", "30/01/2009", "s");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalReducao = new JMenuItem("Leitura Memória Fiscal Redução Z");
		menuLeituraMemoriaFiscalReducao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalReducao("1", "30");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalReducaoMFD = new JMenuItem("Leitura Memória Fiscal Redução MFD");
		menuLeituraMemoriaFiscalReducaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalReducaoMFD("1", "30", "s");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalSerialData = new JMenuItem("Leitura Memória Fiscal Serial Data");
		menuLeituraMemoriaFiscalSerialData.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalSerialData("01/01/2009", "30/01/2009");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalSerialDataMFD = new JMenuItem("Leitura Memória Fiscal Serial Data MFD");
		menuLeituraMemoriaFiscalSerialDataMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalSerialDataMFD("01/01/2009", "30/01/2009", "s");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalSerialReducao = new JMenuItem("Leitura Memória Fiscal Serial Redução Z");
		menuLeituraMemoriaFiscalSerialReducao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalSerialReducao("1", "30");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraMemoriaFiscalSerialReducaoMFD = new JMenuItem("Leitura Memória Fiscal Serial Redução MFD");
		menuLeituraMemoriaFiscalSerialReducaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraMemoriaFiscalSerialReducaoMFD("1", "30", "s");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraX = new JMenuItem("Leitura X");
		menuLeituraX.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraX(); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraXSerial = new JMenuItem("Leitura X Serial");
		menuLeituraXSerial.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.LeituraXSerial(); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
				
		JMenuItem menuReducaoZ = new JMenuItem("Redução Z");
		menuReducaoZ.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ReducaoZ("", "");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileMenuRelatoriosFiscais.add(menuFechaRelatorioXZ);
		fileMenuRelatoriosFiscais.add(subMenuLeituraMemoriaFiscal);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalData);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalDataMFD);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalReducao);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalReducaoMFD);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalSerialData);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalSerialDataMFD);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalSerialReducao);
		subMenuLeituraMemoriaFiscal.add(menuLeituraMemoriaFiscalSerialReducaoMFD);
		fileMenuRelatoriosFiscais.add(menuLeituraX);
		fileMenuRelatoriosFiscais.add(menuLeituraXSerial);
		fileMenuRelatoriosFiscais.add(menuReducaoZ);
		
		JMenu fileMenuInicializacao = new JMenu("Inicialização");
		
		JMenuItem menuAlteraSimboloMoeda = new JMenuItem("Altera Símbolo Moeda");
		menuAlteraSimboloMoeda.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AlteraSimboloMoeda("R ");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaAlinhamentoEsquerdaMFD = new JMenuItem("Ativa/Desativa Alinhamento Esquerda MFD");
		menuAtivaDesativaAlinhamentoEsquerdaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaAlinhamentoEsquerdaMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaCancelamentoCupom2HorasMFD = new JMenuItem("Ativa/Desativa Cancelamento Cupom 2 Horas MFD");
		menuAtivaDesativaCancelamentoCupom2HorasMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaCancelamentoCupom2HorasMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaCorteProximoMFD = new JMenuItem("Ativa/Desativa Corte Próximo MFD");
		menuAtivaDesativaCorteProximoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaCorteProximoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		
		JMenuItem menuAtivaDesativaCorteTotalMFD = new JMenuItem("Ativa/Desativa Corte Total MFD");
		menuAtivaDesativaCorteTotalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaCorteTotalMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaTratamentoONOFFLineMFD = new JMenuItem("Ativa/Desativa Tratamento ON/OFF Line MFD");
		menuAtivaDesativaTratamentoONOFFLineMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaTratamentoONOFFLineMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaVendaUmaLinhaMFD = new JMenuItem("Ativa/Desativa Venda uma Linha MFD");
		menuAtivaDesativaVendaUmaLinhaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaVendaUmaLinhaMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuAtivaDesativaSensorPoucoPapelMFD = new JMenuItem("Ativa/Desativa Sensor Pouco Papel MFD");
		menuAtivaDesativaSensorPoucoPapelMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AtivaDesativaSensorPoucoPapelMFD(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuConfiguraCorteGuilhotinaMFD = new JMenuItem("Configura Corte Guilhotina MFD");
		menuConfiguraCorteGuilhotinaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ConfiguraCorteGuilhotinaMFD(100);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuEspacoEntreLinhas = new JMenuItem("Espaço Entre Linhas");
		menuEspacoEntreLinhas.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.EspacoEntreLinhas(10);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuForcaImpactoAgulhas = new JMenuItem("Força Impacto Agulhas");
		menuForcaImpactoAgulhas.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ForcaImpactoAgulhas(1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuNomeiaDepartamento = new JMenuItem("Nomeia Departamento");
		menuNomeiaDepartamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.NomeiaDepartamento(02, "Cosméticos");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuNomeiaRelatorioGerencialMFD = new JMenuItem("Nomeia Relatório Gerencial MFD");
		menuNomeiaRelatorioGerencialMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.NomeiaRelatorioGerencialMFD("02", "Relatório Teste");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuNomeiaTotalizadorNaoSujeitoICMS = new JMenuItem("Nomeia Totalizador Não Sujeito ICMS");
		menuNomeiaTotalizadorNaoSujeitoICMS.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.NomeiaTotalizadorNaoSujeitoIcms(02, "Ticket");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaAliquota = new JMenuItem("Programa Alíquota");
		menuProgramaAliquota.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaAliquota("0100", 0);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaArrendondamento = new JMenuItem("Programa Arredondamento");
		menuProgramaArrendondamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaArredondamento();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaCaracterAutenticacao = new JMenuItem("Programa Caracter Autenticação");
		menuProgramaCaracterAutenticacao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaCaracterAutenticacao("001,002,004,008,016,032,064,128,064,032,016,008,004,002,129,129,129,129");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaFormaPagamentoMFD = new JMenuItem("Programa Forma Pagamento MFD");
		menuProgramaFormaPagamentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaFormaPagamentoMFD("Cartão", "1");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaHorarioVerao = new JMenuItem("Programa/Desprograma Horário de Verão");
		menuProgramaHorarioVerao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaHorarioVerao();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaIDAplicativoMFD = new JMenuItem("Programa ID Aplicativo MFD");
		menuProgramaIDAplicativoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaIdAplicativoMFD("APP_BEMAJAVA.EXE");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaTruncamento = new JMenuItem("Programa Truncamento");		
		menuProgramaTruncamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaTruncamento();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileMenuInicializacao.add(menuAlteraSimboloMoeda);	
		fileMenuInicializacao.add(menuAtivaDesativaAlinhamentoEsquerdaMFD);
		fileMenuInicializacao.add(menuAtivaDesativaCancelamentoCupom2HorasMFD);
		fileMenuInicializacao.add(menuAtivaDesativaCorteProximoMFD);
		fileMenuInicializacao.add(menuAtivaDesativaCorteTotalMFD);
		fileMenuInicializacao.add(menuAtivaDesativaTratamentoONOFFLineMFD);
		fileMenuInicializacao.add(menuAtivaDesativaVendaUmaLinhaMFD);
		fileMenuInicializacao.add(menuAtivaDesativaSensorPoucoPapelMFD);
		fileMenuInicializacao.add(menuConfiguraCorteGuilhotinaMFD);
		fileMenuInicializacao.add(menuEspacoEntreLinhas);
		fileMenuInicializacao.add(menuForcaImpactoAgulhas);
		fileMenuInicializacao.add(menuNomeiaDepartamento);
		fileMenuInicializacao.add(menuNomeiaRelatorioGerencialMFD);
		fileMenuInicializacao.add(menuNomeiaTotalizadorNaoSujeitoICMS);
		fileMenuInicializacao.add(menuProgramaAliquota);
		fileMenuInicializacao.add(menuProgramaArrendondamento);
		fileMenuInicializacao.add(menuProgramaCaracterAutenticacao);		
		fileMenuInicializacao.add(menuProgramaFormaPagamentoMFD);	
		fileMenuInicializacao.add(menuProgramaHorarioVerao);
		fileMenuInicializacao.add(menuProgramaIDAplicativoMFD);
		fileMenuInicializacao.add(menuProgramaTruncamento);
		
		JMenu fileInformacoes = new JMenu("Informações");
		
		JMenuItem menuAcrescimos = new JMenuItem("Acréscimos");
		menuAcrescimos.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strAcrescimo = new BemaString();
				
				iReturn = Bematech.Acrescimos(strAcrescimo); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Acréscimos: ", strAcrescimo.buffer);
				}  
			}
		);
		
		JMenuItem menuCancelamentos = new JMenuItem("Cancelamentos");
		menuCancelamentos.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strCancelamentos = new BemaString();
				
				iReturn = Bematech.Cancelamentos(strCancelamentos); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Cancelamentos: ", strCancelamentos.buffer);
				}  
			}
		);
		
		JMenuItem menuCGCIE = new JMenuItem("CGC/IE");
		menuCGCIE.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strCGC_IE = new BemaString();
				
				iReturn = Bematech.CGCIE(strCGC_IE); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("CGC/IE: ", strCGC_IE.buffer);
				}  
			}
		);
			
		JMenuItem menuContadoresTotalizadoresNaoFiscais = new JMenuItem("Contadores Totalizadores Não Fiscais");
		menuContadoresTotalizadoresNaoFiscais.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadoresTotalizadoresNF = new BemaString();
				
				iReturn = Bematech.ContadoresTotalizadoresNaoFiscais(strContadoresTotalizadoresNF); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contadores Totalizadores Não Fiscais: ", strContadoresTotalizadoresNF.buffer);
				}  
			}
		);
		
		JMenuItem menuDadosUltimaReducao = new JMenuItem("Dados Última Redução Z");
		menuDadosUltimaReducao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDadosUltimaReducaoZ = new BemaString();
				
				iReturn = Bematech.DadosUltimaReducao(strDadosUltimaReducaoZ); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus(); 
				if(iReturn >= 0)
					setMessageDialog("Dados Última Redução Z:\r\n", strDadosUltimaReducaoZ.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuDescontos = new JMenuItem("Descontos");
		menuDescontos.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDescontos = new BemaString();
				
				iReturn = Bematech.Descontos(strDescontos); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Descontos: ", strDescontos.buffer);
				}  
			}
		);
		
		JMenuItem menuFlagsFiscais = new JMenuItem("Flags Fiscais");
		menuFlagsFiscais.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iFlagsFiscais = new BemaInteger();
				
				iReturn = Bematech.FlagsFiscais(iFlagsFiscais); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Flags Fiscais: ", Integer.toString(iFlagsFiscais.number));
				}  
			}
		);
		
		JMenuItem menuFlagsVinculacaoISS = new JMenuItem("Flags Vinculação ISS");
		menuFlagsVinculacaoISS.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iFlag1 = new BemaInteger();
				BemaInteger iFlag2 = new BemaInteger();
			
				iReturn = Bematech.FlagsVinculacaoIss(iFlag1, iFlag2); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Flag 1: ", Integer.toString(iFlag1.number), "Flag 2: ", Integer.toString(iFlag2.number));
				}  
			}
		);
		
		JMenuItem menuGrandeTotal = new JMenuItem("Grande Total");
		menuGrandeTotal.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strGrandeTotal = new BemaString();
				
				iReturn = Bematech.GrandeTotal(strGrandeTotal); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Grande Total: ", strGrandeTotal.buffer);
				}  
			}
		);
		
		JMenuItem subMenuInformacoesMFD = new JMenu("Informações MFD");
		
		JMenuItem menuCNPJMFD = new JMenuItem("CNPJ MFD");
		menuCNPJMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strCNPJMFD = new BemaString();
				
				iReturn = Bematech.CNPJMFD(strCNPJMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("CNPJ: ", strCNPJMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuComprovantesNaoFiscaisNaoEmitidosMFD = new JMenuItem("Comprovantes Não Fiscais Não Emitidos MFD");
		menuComprovantesNaoFiscaisNaoEmitidosMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strComprovantesNFNaoEmitidosMFD = new BemaString();
				
				iReturn = Bematech.ComprovantesNaoFiscaisNaoEmitidosMFD(strComprovantesNFNaoEmitidosMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Comprovantes Não Fiscais Não Emitidos: ", strComprovantesNFNaoEmitidosMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuContadorComprovantesCreditoMFD = new JMenuItem("Contador Comprovantes Crédito MFD");
		menuContadorComprovantesCreditoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorComprovantesCreditoMFD = new BemaString();
				
				iReturn = Bematech.ContadorComprovantesCreditoMFD(strContadorComprovantesCreditoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Comprovantes de Crédito: ", strContadorComprovantesCreditoMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuContadorCupomFiscalMFD = new JMenuItem("Contador Cupom Fiscal MFD");
		menuContadorCupomFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorCupomFiscalMFD = new BemaString();
				
				iReturn = Bematech.ContadorCupomFiscalMFD(strContadorCupomFiscalMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Cupom Fiscal: ", strContadorCupomFiscalMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuContadorFitaDetalheMFD = new JMenuItem("Contador Fita Detalhe MFD");
		menuContadorFitaDetalheMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorFitaDetalheMFD = new BemaString();
				
				iReturn = Bematech.ContadorFitaDetalheMFD(strContadorFitaDetalheMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Fita Detalhe MFD: ", strContadorFitaDetalheMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuContadorOperacoesNaoFiscaisCanceladasMFD = new JMenuItem("Contador Operações Não Fiscais Canceladas MFD");
		menuContadorOperacoesNaoFiscaisCanceladasMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorOperacoesNaoFiscaisCanceladasMFD = new BemaString();
				
				iReturn = Bematech.ContadorOperacoesNaoFiscaisCanceladasMFD(strContadorOperacoesNaoFiscaisCanceladasMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Operações Não Fiscais Canceladas: ", strContadorOperacoesNaoFiscaisCanceladasMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuContadoresTotalizadoresNaoFiscaisMFD = new JMenuItem("Contadores Totalizadores Não Fiscais MFD");
		menuContadoresTotalizadoresNaoFiscaisMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadoresTotalizadoresNaoFiscaisMFD = new BemaString();
				
				iReturn = Bematech.ContadoresTotalizadoresNaoFiscaisMFD(strContadoresTotalizadoresNaoFiscaisMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contadores Totalizadores Não Fiscais MFD:\r\n", strContadoresTotalizadoresNaoFiscaisMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuDataHoraUltimoDocumentoMFD = new JMenuItem("Data Hora Último Documento MFD");
		menuDataHoraUltimoDocumentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataHoraUltimoDocumentoMFD = new BemaString();
				
				iReturn = Bematech.DataHoraUltimoDocumentoMFD(strDataHoraUltimoDocumentoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Data Hora Último Documento MFD: ", strDataHoraUltimoDocumentoMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuDataMovimentoUltimaReducaoMFD = new JMenuItem("Data Movimento Última Redução Z MFD");
		menuDataMovimentoUltimaReducaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataMovimentoUltimaReducaoMFD = new BemaString();
				
				iReturn = Bematech.DataMovimentoUltimaReducaoMFD(strDataMovimentoUltimaReducaoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Data Movimento Última Redução MFD: ", strDataMovimentoUltimaReducaoMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuFlagsFiscais3MFD = new JMenuItem("Flags Fiscais 3 MFD");
		menuFlagsFiscais3MFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger flagsFiscais3MFD = new BemaInteger();
				
				iReturn = Bematech.FlagsFiscais3MFD(flagsFiscais3MFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Flags Fiscais 3 MFD: ", flagsFiscais3MFD.number);
				}  
			}
		);
		
		JMenuItem menuGrandeTotalUltimaReducaoMFD = new JMenuItem("Grande Total Última Redução MFD");
		menuGrandeTotalUltimaReducaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strGrandeTotalUltimaReducaoMFD = new BemaString();
				
				iReturn = Bematech.GrandeTotalUltimaReducaoMFD(strGrandeTotalUltimaReducaoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Grande Total Última Redução MFD: ", strGrandeTotalUltimaReducaoMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuInicioFimCOOsMFD = new JMenuItem("Início Fim COOs MFD");
		menuInicioFimCOOsMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strInicioCOOsMFD = new BemaString();
				BemaString strFimCOOsMFD = new BemaString();
				
				iReturn = Bematech.InicioFimCOOsMFD(strInicioCOOsMFD, strFimCOOsMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Início COO MFD: ", strInicioCOOsMFD.buffer, "Fim COO MFD: ", strFimCOOsMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuInicioFimGTsMFD = new JMenuItem("Início Fim GTs MFD");
		menuInicioFimGTsMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strInicioGTsMFD = new BemaString();
				BemaString strFimGTsMFD = new BemaString();
				
				iReturn = Bematech.InicioFimGTsMFD(strInicioGTsMFD, strFimGTsMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Início GT MFD: ", strInicioGTsMFD.buffer, "Fim GT MFD: ", strFimGTsMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuInscricaoEstadualMFD = new JMenuItem("Inscrição Estadual MFD");
		menuInscricaoEstadualMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strInscricaoEstadualMFD = new BemaString();
				
				iReturn = Bematech.InscricaoEstadualMFD(strInscricaoEstadualMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Inscrição Estadual MFD: ", strInscricaoEstadualMFD.buffer);
				}  
			}
		);
				
		JMenuItem menuInscricaoMunicipalMFD = new JMenuItem("Inscrição Municipal MFD");
		menuInscricaoMunicipalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strInscricaoMunicipalMFD = new BemaString();
				
				iReturn = Bematech.InscricaoMunicipalMFD(strInscricaoMunicipalMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Inscrição Municipal MFD: ", strInscricaoMunicipalMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuMinutosEmitindoDocumentosFiscaisMFD = new JMenuItem("Minutos Emitindo Documentos Fiscais MFD");
		menuMinutosEmitindoDocumentosFiscaisMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strMinutosEmitindoDocumentosFiscaisMFD = new BemaString();
				
				iReturn = Bematech.MinutosEmitindoDocumentosFiscaisMFD(strMinutosEmitindoDocumentosFiscaisMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Minutos Emitindo Documentos Fiscais MFD: ", strMinutosEmitindoDocumentosFiscaisMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroSerieMemoriaMFD = new JMenuItem("Número Série Memória MFD");
		menuNumeroSerieMemoriaMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSerieMemoriaMFD = new BemaString();
				
				iReturn = Bematech.NumeroSerieMemoriaMFD(strNumeroSerieMemoriaMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Série Memória MFD: ", strNumeroSerieMemoriaMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroSerieMFD = new JMenuItem("Número Série MFD");
		menuNumeroSerieMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSerieMFD = new BemaString();
				
				iReturn = Bematech.NumeroSerieMFD(strNumeroSerieMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Série MFD: ", strNumeroSerieMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuPercentualLivreMFD = new JMenuItem("Percentual Livre MFD");
		menuPercentualLivreMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strPercentualLivreMFD = new BemaString();
				
				iReturn = Bematech.PercentualLivreMFD(strPercentualLivreMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Percentual Livre MFD: ", strPercentualLivreMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuReducoesRestantesMFD = new JMenuItem("Reduções Restantes MFD");
		menuReducoesRestantesMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strReducoesRestantesMFD = new BemaString();
				
				iReturn = Bematech.ReducoesRestantesMFD(strReducoesRestantesMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Reduções Restantes MFD: ", strReducoesRestantesMFD.buffer);
				}  
			}
		);

		JMenuItem menuRetornoImpressoraMFD = new JMenuItem("Retorno Impressora MFD");
		menuRetornoImpressoraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iACK = new BemaInteger();
				BemaInteger iST1 = new BemaInteger();
				BemaInteger iST2 = new BemaInteger();
				BemaInteger iST3 = new BemaInteger();
				
				iReturn = Bematech.RetornoImpressoraMFD(iACK, iST1, iST2, iST3); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("ACK: ", Integer.toString(iACK.number), "ST1: ", Integer.toString(iST1.number), "ST2: ", Integer.toString(iST2.number), "ST3: ", Integer.toString(iST3.number));
				}  
			}
		);

		JMenuItem menuStatusEstendidoMFD = new JMenuItem("Status Estendido MFD");
		menuStatusEstendidoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iStatusEstendidoMFD = new BemaInteger();

				iReturn = Bematech.StatusEstendidoMFD(iStatusEstendidoMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Status Estendido MFD: ", Integer.toString(iStatusEstendidoMFD.number));					
				}  
			}
		);

		JMenuItem menuSubTotalComprovanteNaoFiscalMFD = new JMenuItem("Subtotal Comprovante Não Fiscal MFD");
		menuSubTotalComprovanteNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strSubTotalComprovanteNaoFiscalMFD = new BemaString();

				iReturn = Bematech.SubTotalComprovanteNaoFiscalMFD(strSubTotalComprovanteNaoFiscalMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Comprovante Não Fiscal MFD: ", strSubTotalComprovanteNaoFiscalMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuTamanhoTotalMFD = new JMenuItem("Tamanho Total MFD");
		menuTamanhoTotalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strTamanhoTotalMFD = new BemaString();

				iReturn = Bematech.TamanhoTotalMFD(strTamanhoTotalMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Tamanho Total MFD: ", strTamanhoTotalMFD.buffer);					
				}  
			}
		);

		JMenuItem menuTempoOperacionalMFD = new JMenuItem("Tempo Operacional MFD");
		menuTempoOperacionalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strTempoOperacionalMFD = new BemaString();

				iReturn = Bematech.TempoOperacionalMFD(strTempoOperacionalMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Tempo Operacional MFD: ", strTempoOperacionalMFD.buffer);					
				}  
			}
		);

		JMenuItem menuTempoRestanteComprovanteMFD = new JMenuItem("Tempo Restante Comprovante MFD");
		menuTempoRestanteComprovanteMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strTempoRestanteComprovanteMFD = new BemaString();

				iReturn = Bematech.TempoRestanteComprovanteMFD(strTempoRestanteComprovanteMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Tempo Restante Comprovante MFD: ", strTempoRestanteComprovanteMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuTotalISSCupomMFD = new JMenuItem("Total ISS Cupom MFD");
		menuTotalISSCupomMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strTotalISSCupomMFD = new BemaString();

				iReturn = Bematech.TotalIssCupomMFD(strTotalISSCupomMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Total ISS Cupom MFD: ", strTotalISSCupomMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuTotalLivreMFD = new JMenuItem("Total Livre MFD");
		menuTotalLivreMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strTotalLivreMFD = new BemaString();

				iReturn = Bematech.TotalLivreMFD(strTotalLivreMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Total Livre MFD: ", strTotalLivreMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuUFProprietarioMFD = new JMenuItem("UF Proprietário MFD");
		menuUFProprietarioMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strUFProprietarioMFD = new BemaString();

				iReturn = Bematech.UFProprietarioMFD(strUFProprietarioMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("UF Proprietário MFD: ", strUFProprietarioMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuValorFormaPagamentoMFD = new JMenuItem("Valor Forma Pagamento MFD");
		menuValorFormaPagamentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strValorFormaPagamentoMFD = new BemaString();

				iReturn = Bematech.ValorFormaPagamentoMFD("Dinheiro", strValorFormaPagamentoMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Valor Forma de Pagamento Dinheiro: ", strValorFormaPagamentoMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuValorTotalizadorNaoFiscalMFD = new JMenuItem("Valor Totalizador Não Fiscal MFD");
		menuValorTotalizadorNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strValorTotalizadorNaoFiscalMFD = new BemaString();

				iReturn = Bematech.ValorTotalizadorNaoFiscalMFD("Ticket", strValorTotalizadorNaoFiscalMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Valor Totalizador Não Fiscal Ticket: ", strValorTotalizadorNaoFiscalMFD.buffer);					
				}  
			}
		);
		
		JMenuItem menuVerificaCancelamentoCupom2HorasMFD = new JMenuItem("Verifica Cancelamento Cupom 2 Horas MFD");
		menuVerificaCancelamentoCupom2HorasMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaCancelamentoCupom2HorasMFD = new BemaString();
				
				iReturn = Bematech.VerificaCancelamentoCupom2HorasMFD(strVerificaCancelamentoCupom2HorasMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
				{
					if(strVerificaCancelamentoCupom2HorasMFD.buffer.equals("1"))
						setMessageDialog("Verifica Cancelamento Cupom 2 Horas MFD: Habilitado.");
					else
						setMessageDialog("Verifica Cancelamento Cupom 2 Horas MFD: Desabilitado.");
				}  
			}
		});

		JMenuItem menuVerificaEstadoImpressoraMFD = new JMenuItem("Verifica Estado Impressora MFD");
		menuVerificaEstadoImpressoraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iACK = new BemaInteger();
				BemaInteger iST1 = new BemaInteger();
				BemaInteger iST2 = new BemaInteger();
				BemaInteger iST3 = new BemaInteger();
				
				iReturn = Bematech.VerificaEstadoImpressoraMFD(iACK, iST1, iST2, iST3); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("ACK: ", Integer.toString(iACK.number), "ST1: ", Integer.toString(iST1.number), "ST2: ", Integer.toString(iST2.number), "ST3: ", Integer.toString(iST3.number));
				}  
			}
		);

		JMenuItem menuVerificaFlagCorteMFD = new JMenuItem("Verifica Flag Corte MFD");
		menuVerificaFlagCorteMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iVerificaFlagCorteMFD = new BemaInteger();

				iReturn = Bematech.VerificaFlagCorteMFD(iVerificaFlagCorteMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Flag Corte MFD: ", Integer.toString(iVerificaFlagCorteMFD.number));
				}  
			}
		);

		JMenuItem menuVerificaFormasPagamentoMFD = new JMenuItem("Verifica Formas Pagamento MFD");
		menuVerificaFormasPagamentoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaFormasPagamentoMFD = new BemaString();

				iReturn = Bematech.VerificaFormasPagamentoMFD(strVerificaFormasPagamentoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Formas Pagamento MFD:\r\n", strVerificaFormasPagamentoMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);

		JMenuItem menuVerificaRecebimentoNaoFiscalMFD = new JMenuItem("Verifica Recebimento Não Fiscal MFD");
		menuVerificaRecebimentoNaoFiscalMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaRecebimentoNaoFiscalMFD = new BemaString();

				iReturn = Bematech.VerificaRecebimentoNaoFiscalMFD(strVerificaRecebimentoNaoFiscalMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Recebimento Não Fiscal MFD:\r\n", strVerificaRecebimentoNaoFiscalMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaRelatorioGerencialMFD = new JMenuItem("Verifica Relatório Gerencial MFD");
		menuVerificaRelatorioGerencialMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaRelatorioGerencialMFD = new BemaString();

				iReturn = Bematech.VerificaRelatorioGerencialMFD(strVerificaRelatorioGerencialMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Relatório Gerencial MFD:\r\n", strVerificaRelatorioGerencialMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaTotalizadoresNaoFiscaisMFD = new JMenuItem("Verifica Totalizadores Não Fiscais MFD");
		menuVerificaTotalizadoresNaoFiscaisMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaTotalizadoresNaoFiscaisMFD = new BemaString();

				iReturn = Bematech.VerificaTotalizadoresNaoFiscaisMFD(strVerificaTotalizadoresNaoFiscaisMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Totalizadores Não Fiscais MFD:\r\n", strVerificaTotalizadoresNaoFiscaisMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaTotalizadoresParciaisMFD = new JMenuItem("Verifica Totalizadores Parciais MFD");
		menuVerificaTotalizadoresParciaisMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaTotalizadoresParciaisMFD = new BemaString();

				iReturn = Bematech.VerificaTotalizadoresParciaisMFD(strVerificaTotalizadoresParciaisMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Totalizadores Parciais MFD:\r\n", strVerificaTotalizadoresParciaisMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVersaoFirmwareMFD = new JMenuItem("Versão Firmware MFD");
		menuVersaoFirmwareMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVersaoFirmwareMFD = new BemaString();

				iReturn = Bematech.VersaoFirmwareMFD(strVersaoFirmwareMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Versão Firmware MFD: ", strVersaoFirmwareMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuModeloImpressora = new JMenuItem("Modelo Impressora");
		menuModeloImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strModeloImpressora = new BemaString();

				iReturn = Bematech.ModeloImpressora(strModeloImpressora); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Modelo Impressora: ", strModeloImpressora.buffer);
				}  
			}
		);
		
		JMenuItem menuMonitoramentoPapel = new JMenuItem("Monitoramento Papel");
		menuMonitoramentoPapel.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iMonitoramentoPapel = new BemaInteger();

				iReturn = Bematech.MonitoramentoPapel(iMonitoramentoPapel); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Monitoramento Papel: ", Integer.toString(iMonitoramentoPapel.number));
				}  
			}
		);
		
		JMenuItem menuNumeroCupom = new JMenuItem("Número Cupom");
		menuNumeroCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroCupom = new BemaString();

				iReturn = Bematech.NumeroCupom(strNumeroCupom); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Cupom: ", strNumeroCupom.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroCuponsCancelados = new JMenuItem("Número Cupons Cancelados");
		menuNumeroCuponsCancelados.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroCuponsCancelados = new BemaString();

				iReturn = Bematech.NumeroCuponsCancelados(strNumeroCuponsCancelados); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Cupons Cancelados: ", strNumeroCuponsCancelados.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroReducoesZ = new JMenuItem("Número Reduções Z");
		menuNumeroReducoesZ.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroReducoesZ = new BemaString();

				iReturn = Bematech.NumeroReducoes(strNumeroReducoesZ); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Reduções Z: ", strNumeroReducoesZ.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroSerie = new JMenuItem("Número Série");
		menuNumeroSerie.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSerie = new BemaString();

				iReturn = Bematech.NumeroSerie(strNumeroSerie); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número de Série: ", strNumeroSerie.buffer);
				}  
			}
		);
		
		JMenuItem subMenuOutrasInformacoes = new JMenu("Outras Informações");
		
		JMenuItem menuClicheProprietario = new JMenuItem("Clichê Proprietário");
		menuClicheProprietario.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strClicheProprietario = new BemaString();

				iReturn = Bematech.ClicheProprietario(strClicheProprietario); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Clichê Proprietário: ", strClicheProprietario.buffer);
				}  
			}
		);
				
		JMenuItem menuContadorBilhetePassagem = new JMenuItem("Contador Bilhete Passagem");
		menuContadorBilhetePassagem.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorBilhetePassagem = new BemaString();

				iReturn = Bematech.ContadorBilhetePassagem(strContadorBilhetePassagem); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Bilhete Passagem: ", strContadorBilhetePassagem.buffer);
				}  
			}
		);
		
		JMenuItem menuContadorRelatoriosGerenciaisMFD = new JMenuItem("Contador Relatórios Gerenciais MFD");
		menuContadorRelatoriosGerenciaisMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strContadorRelatoriosGerenciaisMFD = new BemaString();

				iReturn = Bematech.ContadorRelatoriosGerenciaisMFD(strContadorRelatoriosGerenciaisMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Contador Relatórios Gerenciais MFD: ", strContadorRelatoriosGerenciaisMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuDadosUltimaReducaoMFD = new JMenuItem("Dados Última Redução MFD");
		menuDadosUltimaReducaoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDadosUltimaReducaoMFD = new BemaString();

				iReturn = Bematech.DadosUltimaReducaoMFD(strDadosUltimaReducaoMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Dados Última Redução MFD:\r\n", strDadosUltimaReducaoMFD.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuDataHoraImpressora = new JMenuItem("Data Hora Impressora");
		menuDataHoraImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataImpressora = new BemaString();
				BemaString strHoraImpressora = new BemaString();

				iReturn = Bematech.DataHoraImpressora(strDataImpressora, strHoraImpressora); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Data da Impressora: ", strDataImpressora.buffer, "Hora da Impressora: ", strHoraImpressora.buffer);
				}  
			}
		);
		
		JMenuItem menuDataHoraReducao = new JMenuItem("Data Hora Redução Z");
		menuDataHoraReducao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataReducaoZ = new BemaString();
				BemaString strHoraReducaoZ = new BemaString();

				iReturn = Bematech.DataHoraReducao(strDataReducaoZ, strHoraReducaoZ); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Data da Redução Z: ", strDataReducaoZ.buffer, "Hora da Redução Z: ", strHoraReducaoZ.buffer);
				}  
			}
		);
		
		JMenuItem menuDataMovimento = new JMenuItem("Data Movimento");
		menuDataMovimento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataMovimento = new BemaString();

				iReturn = Bematech.DataMovimento(strDataMovimento); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Data do Movimento: ", strDataMovimento.buffer);
				}  
			}
		);
		
		JMenuItem menuMarcaModeloTipoImpressoraMFD = new JMenuItem("Marca Modelo Tipo Impressora MFD");
		menuMarcaModeloTipoImpressoraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strMarcaImpressoraMFD = new BemaString();
				BemaString strModeloImpressoraMFD = new BemaString();
				BemaString strTipoImpressoraMFD = new BemaString();

				iReturn = Bematech.MarcaModeloTipoImpressoraMFD(strMarcaImpressoraMFD, strModeloImpressoraMFD, strTipoImpressoraMFD); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Marca da Impressora MFD: ", strMarcaImpressoraMFD.buffer, "Modelo da Impressora MFD: ", strModeloImpressoraMFD.buffer, "Tipo da Impressora MFD: ", strTipoImpressoraMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuMinutosImprimindo = new JMenuItem("Minutos Imprimindo");
		menuMinutosImprimindo.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strMinutosImprimindo = new BemaString();

				iReturn = Bematech.MinutosImprimindo(strMinutosImprimindo); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Minutos Imprimindo: ", strMinutosImprimindo.buffer);
				}  
			}
		);
		
		JMenuItem menuMinutosLigada = new JMenuItem("Minutos Ligada");
		menuMinutosLigada.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strMinutosLigada = new BemaString();

				iReturn = Bematech.MinutosLigada(strMinutosLigada); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Minutos Ligada: ", strMinutosLigada.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroCaixa = new JMenuItem("Número Caixa");
		menuNumeroCaixa.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroCaixa = new BemaString();

				iReturn = Bematech.NumeroCaixa(strNumeroCaixa); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Caixa: ", strNumeroCaixa.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroIntervencoes = new JMenuItem("Número Intervenções");
		menuNumeroIntervencoes.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroIntervencoes = new BemaString();

				iReturn = Bematech.NumeroIntervencoes(strNumeroIntervencoes); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Intervenções: ", strNumeroIntervencoes.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroLoja = new JMenuItem("Número Loja");
		menuNumeroLoja.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroLoja = new BemaString();

				iReturn = Bematech.NumeroLoja(strNumeroLoja); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Loja: ", strNumeroLoja.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroOperacoesNaoFiscais = new JMenuItem("Número Operações Não Fiscais");
		menuNumeroOperacoesNaoFiscais.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroOperacoesNaoFiscais = new BemaString();

				iReturn = Bematech.NumeroOperacoesNaoFiscais(strNumeroOperacoesNaoFiscais); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Operações Não Fiscais: ", strNumeroOperacoesNaoFiscais.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroSubstituicoesProprietario = new JMenuItem("Número Substituições Proprietário");
		menuNumeroSubstituicoesProprietario.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSubstituicoesProprietario = new BemaString();

				iReturn = Bematech.NumeroSubstituicoesProprietario(strNumeroSubstituicoesProprietario); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Número Substituições Proprietário: ", strNumeroSubstituicoesProprietario.buffer);
				}  
			}
		);
		
		JMenuItem menuSimboloMoeda = new JMenuItem("Símbolo Moeda");
		menuSimboloMoeda.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strSimboloMoeda = new BemaString();

				iReturn = Bematech.SimboloMoeda(strSimboloMoeda); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Símbolo Moeda: ", strSimboloMoeda.buffer);
				}  
			}
		);
		
		JMenuItem menuValorFormaPagamento = new JMenuItem("Valor Forma Pagamento");
		menuValorFormaPagamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strValorFormaPagamento = new BemaString();

				iReturn = Bematech.ValorFormaPagamento("Dinheiro", strValorFormaPagamento); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Valor Forma de Pagamento Dinheiro: ", strValorFormaPagamento.buffer);
				}  
			}
		);
		
		JMenuItem menuValorPagoUltimoCupom = new JMenuItem("Valor Pago Último Cupom");
		menuValorPagoUltimoCupom.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strValorPagoUltimoCupom = new BemaString();

				iReturn = Bematech.ValorPagoUltimoCupom(strValorPagoUltimoCupom); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Valor Pago Último Cupom: ", strValorPagoUltimoCupom.buffer);
				}  
			}
		);
		
		JMenuItem menuValorTotalizadorNaoFiscal = new JMenuItem("Valor Totalizador Não Fiscal");
		menuValorTotalizadorNaoFiscal.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strValorTotalizadorNaoFiscal = new BemaString();

				iReturn = Bematech.ValorTotalizadorNaoFiscal("Ticket", strValorTotalizadorNaoFiscal); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Valor Totalizador Não Fiscal Ticket: ", strValorTotalizadorNaoFiscal.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaEPROMConectada = new JMenuItem("Verifica EPROM Conectada");
		menuVerificaEPROMConectada.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaEPROMConectada = new BemaString();

				iReturn = Bematech.VerificaEpromConectada(strVerificaEPROMConectada); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
				{
					if(strVerificaEPROMConectada.buffer.equals("1"))
						setMessageDialog("EPROM Conectada");
					else
						setMessageDialog("EPROM Desconectada");
				} 
			}
		});
		
		JMenuItem menuVerificaEstadoImpressora = new JMenuItem("Verifica Estado Impressora");
		menuVerificaEstadoImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iACK = new BemaInteger();
				BemaInteger iST1 = new BemaInteger();
				BemaInteger iST2 = new BemaInteger();

				iReturn = Bematech.VerificaEstadoImpressora(iACK, iST1, iST2); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("ACK: ", Integer.toString(iACK.number), "ST1: ", Integer.toString(iST1.number), "ST2: ", Integer.toString(iST2.number));
				}  
			}
		);
		
		JMenuItem menuVerificaModoOperacao = new JMenuItem("Verifica Modo Operação");
		menuVerificaModoOperacao.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaModoOperacao = new BemaString();

				iReturn = Bematech.VerificaModoOperacao(strVerificaModoOperacao); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Modo Operação: ", strVerificaModoOperacao.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaTipoImpressora = new JMenuItem("Verifica Tipo Impressora");
		menuVerificaTipoImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iVerificaTipoImpressora = new BemaInteger();

				iReturn = Bematech.VerificaTipoImpressora(iVerificaTipoImpressora); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Tipo Impressora: ", Integer.toString(iVerificaTipoImpressora.number));
				}  
			}
		);
		
		JMenuItem menuVerificaTruncamento = new JMenuItem("Verifica Truncamento");
		menuVerificaTruncamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaTruncamento = new BemaString();

				iReturn = Bematech.VerificaTruncamento(strVerificaTruncamento); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Truncamento: ", strVerificaTruncamento.buffer);
				}  
			}
		);
		
		JMenuItem menuRetornoAliquotas = new JMenuItem("Retorno Alíquotas");
		menuRetornoAliquotas.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strRetornoAliquotas = new BemaString();

				iReturn = Bematech.RetornoAliquotas(strRetornoAliquotas); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Retorno Alíquotas: ", strRetornoAliquotas.buffer);
				}  
			}
		);
		
		JMenuItem menuRetornoImpressora = new JMenuItem("Retorno Impressora");
		menuRetornoImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iACK = new BemaInteger();
				BemaInteger iST1 = new BemaInteger();
				BemaInteger iST2 = new BemaInteger();

				iReturn = Bematech.RetornoImpressora(iACK, iST1, iST2); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("ACK: ", Integer.toString(iACK.number), "ST1: ", Integer.toString(iST1.number), "ST2: ", Integer.toString(iST2.number));
				}  
			}
		);
		
		JMenuItem menuSubTotal = new JMenuItem("Sub Total");
		menuSubTotal.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strSubTotal = new BemaString();

				iReturn = Bematech.SubTotal(strSubTotal); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Sub Total: ", strSubTotal.buffer);
				}  
			}
		);
		
		JMenuItem menuVendaBruta = new JMenuItem("Venda Bruta");
		menuVendaBruta.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVendaBruta = new BemaString();

				iReturn = Bematech.VendaBruta(strVendaBruta); 
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Venda Bruta: ", strVendaBruta.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaAliquotasISS = new JMenuItem("Verifica Alíquotas ISS");
		menuVerificaAliquotasISS.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaAliquotasISS = new BemaString();

				iReturn = Bematech.VerificaAliquotasIss(strVerificaAliquotasISS);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Alíquotas ISS: ", strVerificaAliquotasISS.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaDepartamentos = new JMenuItem("Verifica Departamentos");
		menuVerificaDepartamentos.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaDepartamentos = new BemaString();

				iReturn = Bematech.VerificaDepartamentos(strVerificaDepartamentos);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Departamentos:\r\n", strVerificaDepartamentos.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaFormasPagamento = new JMenuItem("Verifica Formas Pagamento");
		menuVerificaFormasPagamento.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaFormasPagamento = new BemaString();

				iReturn = Bematech.VerificaFormasPagamento(strVerificaFormasPagamento);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Formas Pagamento:\r\n", strVerificaFormasPagamento.buffer.replaceAll("([^\r\n]{100}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaIndiceAliquotasISS = new JMenuItem("Verifica Índice Alíquotas ISS");
		menuVerificaIndiceAliquotasISS.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaIndiceAliquotasISS = new BemaString();

				iReturn = Bematech.VerificaIndiceAliquotasIss(strVerificaIndiceAliquotasISS);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Índice Alíquotas ISS: ", strVerificaIndiceAliquotasISS.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaRecebimentoNaoFiscal = new JMenuItem("Verifica Recebimento Não Fiscal");
		menuVerificaRecebimentoNaoFiscal.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaRecebimentoNaoFiscal = new BemaString();

				iReturn = Bematech.VerificaRecebimentoNaoFiscal(strVerificaRecebimentoNaoFiscal);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Recebimento Não Fiscal:\r\n", strVerificaRecebimentoNaoFiscal.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaReducaoZAutomatica = new JMenuItem("Verifica Redução Z Automática");
		menuVerificaReducaoZAutomatica.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iVerificaReducaoZAutomatica = new BemaInteger();

				iReturn = Bematech.VerificaReducaoZAutomatica(iVerificaReducaoZAutomatica);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Redução Z Automática: ", Integer.toString(iVerificaReducaoZAutomatica.number));
				}  
			}
		);
		
		JMenuItem menuVerificaSensorPoucoPapelMFD = new JMenuItem("Verifica Sensor Pouco Papel MFD");	
		menuVerificaSensorPoucoPapelMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaSensorPoucoPapelMFD = new BemaString();

				iReturn = Bematech.VerificaSensorPoucoPapelMFD(strVerificaSensorPoucoPapelMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Sensor Pouco Papel MFD: ", strVerificaSensorPoucoPapelMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuVerificaTotalizadoresNaoFiscais = new JMenuItem("Verifica Totalizadores Não Fiscais");
		menuVerificaTotalizadoresNaoFiscais.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaTotalizadoresNaoFiscais = new BemaString();

				iReturn = Bematech.VerificaTotalizadoresNaoFiscais(strVerificaTotalizadoresNaoFiscais);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Totalizadores Não Fiscais:\r\n", strVerificaTotalizadoresNaoFiscais.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVerificaTotalizadoresParciais = new JMenuItem("Verifica Totalizadores Parciais");
		menuVerificaTotalizadoresParciais.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVerificaTotalizadoresParciais = new BemaString();

				iReturn = Bematech.VerificaTotalizadoresParciais(strVerificaTotalizadoresParciais);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Totalizadores Parciais:\r\n", strVerificaTotalizadoresParciais.buffer.replaceAll("([^\r\n]{60}+)([0-9])", "$1\r\n$2"));
				}  
			}
		);
		
		JMenuItem menuVersaoFirmware = new JMenuItem("Versão Firmware");
		menuVersaoFirmware.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strVersaoFirmware = new BemaString();

				iReturn = Bematech.VersaoFirmware(strVersaoFirmware);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Versão Firmware: ", strVersaoFirmware.buffer);
				}  
			}
		);
		
		JMenuItem menuUltimoItemVendido = new JMenuItem("Último Item Vendido");
		menuUltimoItemVendido.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strUltimoItemVendido = new BemaString();

				iReturn = Bematech.UltimoItemVendido(strUltimoItemVendido);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Último Item Vendido: ", strUltimoItemVendido.buffer);
				}  
			}
		);
		
		fileInformacoes.add(menuAcrescimos);
		fileInformacoes.add(menuCancelamentos);	
		fileInformacoes.add(menuCGCIE);	
		fileInformacoes.add(menuContadoresTotalizadoresNaoFiscais);	
		fileInformacoes.add(menuDadosUltimaReducao);	
		fileInformacoes.add(menuDescontos);	
		fileInformacoes.add(menuFlagsFiscais);	
		fileInformacoes.add(menuFlagsVinculacaoISS);
		fileInformacoes.add(menuGrandeTotal);	
		fileInformacoes.add(subMenuInformacoesMFD);	
		subMenuInformacoesMFD.add(menuCNPJMFD);
		subMenuInformacoesMFD.add(menuComprovantesNaoFiscaisNaoEmitidosMFD);
		subMenuInformacoesMFD.add(menuContadorComprovantesCreditoMFD);
		subMenuInformacoesMFD.add(menuContadorCupomFiscalMFD);
		subMenuInformacoesMFD.add(menuContadoresTotalizadoresNaoFiscaisMFD);
		subMenuInformacoesMFD.add(menuContadorFitaDetalheMFD);		
		subMenuInformacoesMFD.add(menuContadorOperacoesNaoFiscaisCanceladasMFD);	
		subMenuInformacoesMFD.add(menuDataHoraUltimoDocumentoMFD);	
		subMenuInformacoesMFD.add(menuDataMovimentoUltimaReducaoMFD);	
		subMenuInformacoesMFD.add(menuFlagsFiscais3MFD);	
		subMenuInformacoesMFD.add(menuGrandeTotalUltimaReducaoMFD);	
		subMenuInformacoesMFD.add(menuInicioFimCOOsMFD);	
		subMenuInformacoesMFD.add(menuInicioFimGTsMFD);	
		subMenuInformacoesMFD.add(menuInscricaoEstadualMFD);
		subMenuInformacoesMFD.add(menuInscricaoMunicipalMFD);
		subMenuInformacoesMFD.add(menuMinutosEmitindoDocumentosFiscaisMFD);	
		subMenuInformacoesMFD.add(menuNumeroSerieMemoriaMFD);	
		subMenuInformacoesMFD.add(menuNumeroSerieMFD);	
		subMenuInformacoesMFD.add(menuPercentualLivreMFD);	
		subMenuInformacoesMFD.add(menuReducoesRestantesMFD);
		subMenuInformacoesMFD.add(menuRetornoImpressoraMFD);
		subMenuInformacoesMFD.add(menuStatusEstendidoMFD);	
		subMenuInformacoesMFD.add(menuSubTotalComprovanteNaoFiscalMFD);	
		subMenuInformacoesMFD.add(menuTamanhoTotalMFD);	
		subMenuInformacoesMFD.add(menuTempoOperacionalMFD);	
		subMenuInformacoesMFD.add(menuTempoRestanteComprovanteMFD);	
		subMenuInformacoesMFD.add(menuTotalISSCupomMFD);	
		subMenuInformacoesMFD.add(menuTotalLivreMFD);	
		subMenuInformacoesMFD.add(menuUFProprietarioMFD);	
		subMenuInformacoesMFD.add(menuValorFormaPagamentoMFD);	
		subMenuInformacoesMFD.add(menuValorTotalizadorNaoFiscalMFD);
		subMenuInformacoesMFD.add(menuVerificaCancelamentoCupom2HorasMFD);
		subMenuInformacoesMFD.add(menuVerificaEstadoImpressoraMFD);	
		subMenuInformacoesMFD.add(menuVerificaFlagCorteMFD);	
		subMenuInformacoesMFD.add(menuVerificaFormasPagamentoMFD);	
		subMenuInformacoesMFD.add(menuVerificaRecebimentoNaoFiscalMFD);	
		subMenuInformacoesMFD.add(menuVerificaRelatorioGerencialMFD);	
		subMenuInformacoesMFD.add(menuVerificaTotalizadoresNaoFiscaisMFD);	
		subMenuInformacoesMFD.add(menuVerificaTotalizadoresParciaisMFD);	
		subMenuInformacoesMFD.add(menuVersaoFirmwareMFD);	
		fileInformacoes.add(menuModeloImpressora);
		fileInformacoes.add(menuMonitoramentoPapel);
		fileInformacoes.add(menuNumeroCupom);
		fileInformacoes.add(menuNumeroCuponsCancelados);
		fileInformacoes.add(menuNumeroReducoesZ);
		fileInformacoes.add(menuNumeroSerie);
		fileInformacoes.add(subMenuOutrasInformacoes);
		subMenuOutrasInformacoes.add(menuClicheProprietario);
		subMenuOutrasInformacoes.add(menuContadorBilhetePassagem);
		subMenuOutrasInformacoes.add(menuContadorRelatoriosGerenciaisMFD);
		subMenuOutrasInformacoes.add(menuDadosUltimaReducaoMFD);
		subMenuOutrasInformacoes.add(menuDataHoraImpressora);
		subMenuOutrasInformacoes.add(menuDataHoraReducao);
		subMenuOutrasInformacoes.add(menuDataMovimento);
		subMenuOutrasInformacoes.add(menuMarcaModeloTipoImpressoraMFD);
		subMenuOutrasInformacoes.add(menuMinutosImprimindo);
		subMenuOutrasInformacoes.add(menuMinutosLigada);
		subMenuOutrasInformacoes.add(menuNumeroCaixa);
		subMenuOutrasInformacoes.add(menuNumeroIntervencoes);
		subMenuOutrasInformacoes.add(menuNumeroLoja);
		subMenuOutrasInformacoes.add(menuNumeroOperacoesNaoFiscais);
		subMenuOutrasInformacoes.add(menuNumeroSubstituicoesProprietario);
		subMenuOutrasInformacoes.add(menuSimboloMoeda);
		subMenuOutrasInformacoes.add(menuValorFormaPagamento);
		subMenuOutrasInformacoes.add(menuValorPagoUltimoCupom);
		subMenuOutrasInformacoes.add(menuValorTotalizadorNaoFiscal);
		subMenuOutrasInformacoes.add(menuVerificaEPROMConectada);
		subMenuOutrasInformacoes.add(menuVerificaEstadoImpressora);
		subMenuOutrasInformacoes.add(menuVerificaModoOperacao);
		subMenuOutrasInformacoes.add(menuVerificaTipoImpressora);
		subMenuOutrasInformacoes.add(menuVerificaTruncamento);
		fileInformacoes.add(menuRetornoAliquotas);
		fileInformacoes.add(menuRetornoImpressora);
		fileInformacoes.add(menuSubTotal);
		fileInformacoes.add(menuVendaBruta);
		fileInformacoes.add(menuVerificaAliquotasISS);
		fileInformacoes.add(menuVerificaDepartamentos);
		fileInformacoes.add(menuVerificaFormasPagamento);
		fileInformacoes.add(menuVerificaIndiceAliquotasISS);
		fileInformacoes.add(menuVerificaRecebimentoNaoFiscal);
		fileInformacoes.add(menuVerificaReducaoZAutomatica);
		fileInformacoes.add(menuVerificaSensorPoucoPapelMFD);
		fileInformacoes.add(menuVerificaTotalizadoresNaoFiscais);
		fileInformacoes.add(menuVerificaTotalizadoresParciais);
		fileInformacoes.add(menuVersaoFirmware);
		fileInformacoes.add(menuUltimoItemVendido);

		JMenu fileGaveta = new JMenu("Gaveta de Dinheiro");
		
		JMenuItem menuAcionaGaveta = new JMenuItem("Aciona Gaveta");
		menuAcionaGaveta.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AcionaGaveta();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
			}
		});
		
		JMenuItem menuVerificaEstadoGaveta = new JMenuItem("Verifica Estado Gaveta");
		menuVerificaEstadoGaveta.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iVerificaEstadoGaveta = new BemaInteger();

				iReturn = Bematech.VerificaEstadoGaveta(iVerificaEstadoGaveta);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
				{
					if(iVerificaEstadoGaveta.number == 0)
						setMessageDialog("Gaveta Fechada");
					else
						setMessageDialog("Gaveta Aberta");
				}  
			}
		});
		
		fileGaveta.add(menuAcionaGaveta);
		fileGaveta.add(menuVerificaEstadoGaveta);
		
		JMenu fileCheque = new JMenu("Cheque");
		
		JMenuItem menuCancelaImpressaoCheque = new JMenuItem("Cancela Impressao Cheque");
		menuCancelaImpressaoCheque.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.CancelaImpressaoCheque();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeCheque = new JMenuItem("Imprime Cheque");
		menuImprimeCheque.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeCheque("001", "50,00", "Bematech S/A", "Curitiba", "01/01/2009", "Telefone:");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeChequeMFD = new JMenuItem("Imprime Cheque MFD");
		menuImprimeChequeMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeChequeMFD("001", "50,00", "Bematech S/A", "Curitiba", "01/01/09", "Telefone:", "1", "2");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeChequeMFDEx = new JMenuItem("Imprime Cheque MFD Ex");
		menuImprimeChequeMFDEx.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeChequeMFD("001", "50,00", "Bematech S/A", "Curitiba", "01/01/09", "Telefone:", "1", "2");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeCopiaCheque = new JMenuItem("Imprime Cópia Cheque");
		menuImprimeCopiaCheque.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeCopiaCheque();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeInformacaoChequeMFD = new JMenuItem("Imprime Informação Cheque MFD");
		menuImprimeInformacaoChequeMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeInformacaoChequeMFD(0, 2, "Texto adicional a ser impresso no cheque");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuIncluiCidadeFavorecido = new JMenuItem("Inclui Cidade Favorecido");
		menuIncluiCidadeFavorecido.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.IncluiCidadeFavorecido("Curitiba", "Bematech S/A");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuLeituraChequeMFD = new JMenuItem("Leitura Cheque MFD");
		menuLeituraChequeMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strLeituraChequeMFD = new BemaString();
				
				iReturn = Bematech.LeituraChequeMFD(strLeituraChequeMFD);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Leitura Cheque MFD: ", strLeituraChequeMFD.buffer);
				}  
			}
		);
		
		JMenuItem menuProgramaMoedaPlural = new JMenuItem("Programa Moeda Plural");
		menuProgramaMoedaPlural.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaMoedaPlural("Reais");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuProgramaMoedaSingular = new JMenuItem("Programa Moeda Singular");
		menuProgramaMoedaSingular.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ProgramaMoedaPlural("Real");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuVerificaStatusCheque = new JMenuItem("Verifica Status Cheque");
		menuVerificaStatusCheque.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaInteger iVerificaStatusCheque = new BemaInteger();
				
				iReturn = Bematech.VerificaStatusCheque(iVerificaStatusCheque);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Verifica Status Cheque: ", Integer.toString(iVerificaStatusCheque.number));
				}  
			}
		);
		
		JMenuItem menuViraChequeMFD = new JMenuItem("Vira Cheque MFD");
		menuViraChequeMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ViraChequeMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileCheque.add(menuCancelaImpressaoCheque);
		fileCheque.add(menuImprimeCheque);
		fileCheque.add(menuImprimeChequeMFD);
		fileCheque.add(menuImprimeChequeMFDEx);
		fileCheque.add(menuImprimeCopiaCheque);
		fileCheque.add(menuImprimeInformacaoChequeMFD);
		fileCheque.add(menuIncluiCidadeFavorecido);
		fileCheque.add(menuLeituraChequeMFD);
		fileCheque.add(menuProgramaMoedaPlural);
		fileCheque.add(menuProgramaMoedaSingular);
		fileCheque.add(menuVerificaStatusCheque);
		fileCheque.add(menuViraChequeMFD);
		
		JMenu fileUtilidades = new JMenu("Utilidades");
		
		JMenuItem menuImpressaoCarne = new JMenuItem("Impressão Carnê");
		menuImpressaoCarne.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImpressaoCarne("Carnê de Exemplo", "1200,00;1200,00", "30/01/2009;28/02/2009", 2, "Pague em dia e sempre tenha crédito!", "Nome do Cliente", "1.234.567-8", "000123", 2, 1);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuInfoBalanca = new JMenuItem("Info Balança");
		menuInfoBalanca.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strInfoBalancaPeso = new BemaString();
				BemaString strInfoBalancaPrecoKG = new BemaString();
				BemaString strInfoBalancaTotal = new BemaString();
				
				iReturn = Bematech.InfoBalanca("/dev/ttyS0", 2, strInfoBalancaPeso, strInfoBalancaPrecoKG, strInfoBalancaTotal);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				if(iReturn >= 0)
					setMessageDialog("Peso: ", strInfoBalancaPeso.buffer, "Preço/KG: ", strInfoBalancaPrecoKG.buffer, "Total: ", strInfoBalancaTotal.buffer);
				}  
			}
		);
		
		fileUtilidades.add(menuImpressaoCarne);
		fileUtilidades.add(menuInfoBalanca);		

		JMenu fileOutras = new JMenu("Outras Funções");
		
		JMenuItem menuAberturaDia = new JMenuItem("Abertura do Dia");
		menuAberturaDia.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.AberturaDoDia("1000,00", "Dinheiro");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);

		JMenuItem menuDadosSintegra = new JMenuItem("Dados Sintegra");
		menuDadosSintegra.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataReducao = new BemaString();
				BemaString strHoraReducao = new BemaString();
				String strDataInicial = new String();
				String strDataFinal = new String();
				
				iReturn = Bematech.DataHoraReducao(strDataReducao, strHoraReducao);
				
				strDataInicial = "01/" + strDataReducao.buffer.substring(2, 4) + "/" + strDataReducao.buffer.substring(4, 6);
				strDataFinal = strDataReducao.buffer.substring(0, 2) + "/" + strDataReducao.buffer.substring(2, 4) + "/" + strDataReducao.buffer.substring(4, 6);
				
				iReturn = Bematech.DadosSintegra(strDataInicial, strDataFinal);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
			
		JMenuItem menuDadosSintegraMFD = new JMenuItem("Dados Sintegra MFD");
		menuDadosSintegraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strDataReducao = new BemaString();
				BemaString strHoraReducao = new BemaString();
				String strDataInicial = new String();
				String strDataFinal = new String();
				
				iReturn = Bematech.DataHoraReducao(strDataReducao, strHoraReducao);
				
				strDataInicial = "01/" + strDataReducao.buffer.substring(2, 4) + "/" + strDataReducao.buffer.substring(4, 6);
				strDataFinal = strDataReducao.buffer.substring(0, 2) + "/" + strDataReducao.buffer.substring(2, 4) + "/" + strDataReducao.buffer.substring(4, 6);
				
				iReturn = Bematech.DadosSintegraMFD(strDataInicial, strDataFinal);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem subMenuDownloadMFD = new JMenu("Download MFD");
		
		JMenuItem menuDownloadMF = new JMenuItem("Download MF");
		menuDownloadMF.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.DownloadMF("Download.mf");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuDownloadMFD = new JMenuItem("Download MFD");
		menuDownloadMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.DownloadMFD("Download.mfd", "0", "", "", "1");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuDownloadSB = new JMenuItem("Download SB");
		menuDownloadSB.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.DownloadSB("Download.sb");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuFormatoDadosMFD = new JMenuItem("Formato Dados MFD");
		menuFormatoDadosMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FormatoDadosMFD("Download.mfd", "Download.txt", "0", "0", "", "", "1");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuFechamentoDia = new JMenuItem("Fechamento do Dia");
		menuFechamentoDia.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.FechamentoDoDia();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuGeraRelatorioSintegraMFD = new JMenuItem("Gera Relatório Sintegra MFD");
		menuGeraRelatorioSintegraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.GeraRelatorioSintegraMFD(63, "Download.mfd", "Sintegra.TXT", "01", "2009", "Razão Social", "Endereço", "123", "Casa", "Centro", "Curitiba", "80000-000", "3333-1234", "3333-1235", "Fulano");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuHabilitaDesabilitaRetornoEstendidoMFD = new JMenuItem("Habilita/Desabilita Retorno Estendido MFD");
		menuHabilitaDesabilitaRetornoEstendidoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.HabilitaDesabilitaRetornoEstendidoMFD("1");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeClicheMFD = new JMenuItem("Imprime Clichê MFD");
		menuImprimeClicheMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeClicheMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeConfiguracoesImpressora = new JMenuItem("Imprime Configurações Impressora");
		menuImprimeConfiguracoesImpressora.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeConfiguracoesImpressora();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuImprimeDepartamentos = new JMenuItem("Imprime Departamentos");
		menuImprimeDepartamentos.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.ImprimeDepartamentos();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuMapaResumo = new JMenuItem("Mapa Resumo");
		menuMapaResumo.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.MapaResumo();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuMapaResumoMFD = new JMenuItem("Mapa Resumo MFD");
		menuMapaResumoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.MapaResumoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuNumeroSerieCriptografado = new JMenuItem("Número Série Criptografado");
		menuNumeroSerieCriptografado.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSerie = new BemaString();
				iReturn = Bematech.NumeroSerieCriptografado(strNumeroSerie);
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();

				if(iReturn >= 0)
					setMessageDialog("Número Série Criptografado: ", strNumeroSerie.buffer);
				}  
			}
		);
		
		JMenuItem menuNumeroSerieDescriptografado = new JMenuItem("Número Série Descriptografado");
		menuNumeroSerieDescriptografado.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				BemaString strNumeroSerie = new BemaString();
				iReturn = Bematech.NumeroSerieCriptografado(strNumeroSerie);
				if(iReturn >= 0) {
					BemaString strNumeroSerieDesc = new BemaString();
					iReturn = Bematech.NumeroSerieDescriptografado(strNumeroSerie.buffer, strNumeroSerieDesc);
					if(iReturn >= 0)
						setMessageDialog("Número Série Descriptografado: ", strNumeroSerieDesc.buffer);
					}
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRegistrosTipo60 = new JMenuItem("Registros Tipo 60");
		menuRegistrosTipo60.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RegistrosTipo60();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRelatorioSintegraMFD = new JMenuItem("Relatório Sintegra MFD");
		menuRelatorioSintegraMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RelatorioSintegraMFD(63, "SINTEGRA.TXT", "01", "2009", "Razão Social", "Endereço", "123", "Casa", "Centro", "Curitiba", "80000-000", "3333-1234", "3333-1235", "Fulano");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}
			}
		);
		
		JMenuItem menuRelatorioTipo60Analitico = new JMenuItem("Relatório Tipo 60 Analítico");
		menuRelatorioTipo60Analitico.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RelatorioTipo60Analitico();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRelatorioTipo60AnaliticoMFD = new JMenuItem("Relatório Tipo 60 Analítico MFD");
		menuRelatorioTipo60AnaliticoMFD.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RelatorioTipo60AnaliticoMFD();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuRelatorioTipo60Mestre = new JMenuItem("Relatório Tipo 60 Mestre");
		menuRelatorioTipo60Mestre.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.RelatorioTipo60Mestre();
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		JMenuItem menuVerificaImpressoraLigada = new JMenuItem("Verifica Impressora Ligada");
		menuVerificaImpressoraLigada.addActionListener(new ActionListener() 
		{  
			public void actionPerformed(ActionEvent event) 
			{  
				iReturn = Bematech.VerificaImpressoraLigada();
				if(iReturn >= 1)
					setMessageDialog("Impressora Ligada");
				else
					setMessageDialog("Impressora Desligada");
				setStatusBarFunctionReturn(iReturn);
				setStatusBarPrinterStatus();
				}  
			}
		);
		
		fileOutras.add(menuAberturaDia);
		fileOutras.add(menuAtivaDesativaCorteProximoMFD);
		fileOutras.add(menuDadosSintegra);
		fileOutras.add(menuDadosSintegraMFD);
		fileOutras.add(subMenuDownloadMFD);
		subMenuDownloadMFD.add(menuDownloadMF);
		subMenuDownloadMFD.add(menuDownloadMFD);
		subMenuDownloadMFD.add(menuDownloadSB);
		subMenuDownloadMFD.add(menuFormatoDadosMFD);
		fileOutras.add(menuFechamentoDia);
		fileOutras.add(menuGeraRelatorioSintegraMFD);
		fileOutras.add(menuHabilitaDesabilitaRetornoEstendidoMFD);
		fileOutras.add(menuImprimeClicheMFD);
		fileOutras.add(menuImprimeConfiguracoesImpressora);
		fileOutras.add(menuImprimeDepartamentos);
		fileOutras.add(menuMapaResumo);
		fileOutras.add(menuMapaResumoMFD);
		fileOutras.add(menuNumeroSerieCriptografado);
		fileOutras.add(menuNumeroSerieDescriptografado);
		fileOutras.add(menuRegistrosTipo60);
		fileOutras.add(menuRelatorioSintegraMFD);
		fileOutras.add(menuRelatorioTipo60Analitico);
		fileOutras.add(menuRelatorioTipo60AnaliticoMFD);
		fileOutras.add(menuRelatorioTipo60Mestre);
		fileOutras.add(menuVerificaImpressoraLigada);

		Container screen = getContentPane();
		
		BorderLayout layout = new BorderLayout();
		screen.setLayout(layout);
		Border border = BorderFactory.createLoweredBevelBorder();
		
		FunctionReturn = new JLabel(" Retorno da Função:", JLabel.LEFT);
		FunctionReturn.setPreferredSize(new Dimension(443, 20));
		FunctionReturn.setBorder(border);
		   
		PrinterStatus = new JLabel(" Status da Impressora:", JLabel.LEFT);
		PrinterStatus.setPreferredSize(new Dimension(443, 20));
		PrinterStatus.setBorder(border);

		JPanel StatusBar = new JPanel();
		StatusBar.setLayout(new FlowLayout(FlowLayout.LEFT, 1, 0));
		StatusBar.add(FunctionReturn);
		StatusBar.add(PrinterStatus);
		screen.add(StatusBar, BorderLayout.SOUTH);
		
		JMenuBar MenuBar = new JMenuBar();
		setJMenuBar(MenuBar);
		MenuBar.add(fileMenuCupomFiscal);
		MenuBar.add(fileMenuOperacoesNaoFiscais);
		MenuBar.add(fileMenuRelatoriosFiscais);
		MenuBar.add(fileMenuInicializacao);
		MenuBar.add(fileInformacoes);
		MenuBar.add(fileGaveta);
		MenuBar.add(fileCheque);
		MenuBar.add(fileUtilidades);
		MenuBar.add(fileOutras);
		
	}
}
	

