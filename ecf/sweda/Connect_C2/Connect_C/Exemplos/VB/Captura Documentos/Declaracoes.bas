Attribute VB_Name = "Module1"
Public Declare Function ECF_AbreCupomMFD Lib "CONVECF.DLL" (ByVal cCPF As String, ByVal cNome As String, ByVal cEnd As String) As Integer
Public Declare Function ECF_VendeItem Lib "CONVECF.DLL" (ByVal CodProd As String, ByVal Descr As String, ByVal Aliq As String, ByVal TipQtde As String, ByVal Qtde As String, ByVal CasasDec As Integer, ByVal Preço As String, ByVal TipoDesc As String, ByVal Desc As String) As Integer
Public Declare Function ECF_AcrescimoDescontoItemMFD Lib "CONVECF.DLL" (ByVal item As String, ByVal AcrescDesc As String, ByVal TipoAcrDesc As String, ByVal Valor As String) As Integer
Public Declare Function ECF_CancelaItemGenerico Lib "CONVECF.DLL" (ByVal NumItem As String) As Integer
Public Declare Function ECF_SubTotalizaCupomMFD Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_AcrescimoDescontoSubtotalMFD Lib "CONVECF.DLL" (ByVal AcrescDesc As String, ByVal TipoAcrDesc As String, ByVal Valor As String) As Integer
Public Declare Function ECF_TotalizaCupomMFD Lib "CONVECF.DLL" ()
Public Declare Function ECF_FechaCupom Lib "CONVECF.DLL" (ByVal MeioPag As String, ByVal AcresDesc As String, ByVal TipoAcrDesc As String, ByVal ValAcrDesc As String, ByVal ValorPago As String, ByVal Mens As String) As Integer
Public Declare Function ECF_AbreComprovanteNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal FormaPag As String, ByVal Valor As String, ByVal NumeroCupom As String, ByVal CGC As String, ByVal Nome As String, ByVal Endereco As String) As Integer
Public Declare Function ECF_UsaComprovanteNaoFiscalVinculadoTEF Lib "CONVECF.DLL" (ByVal Texto As String) As Integer
Public Declare Function ECF_FechaComprovanteNaoFiscalVinculado Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_SegundaViaNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_ReimpressaoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_EstornoNaoFiscalVinculadoMFD Lib "CONVECF.DLL" (ByVal CGC As String, ByVal Nome As String, ByVal Endereco As String) As Integer
Public Declare Function ECF_AbrePortaSerial Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_FechaPortaSerial Lib "CONVECF.DLL" () As Integer
Public Declare Function ECF_LigaDesligaJanelas Lib "CONVECF.DLL" (ByVal impressora As String, ByVal resto As String) As Integer
Public Declare Function ECF_VerificaEstadoImpressoraMFD Lib "CONVECF.DLL" (ByRef Ack As Long, ByRef St1 As Long, ByRef St2 As Long, ByRef St3 As Long) As Integer
Public Declare Function ECF_RetornoImpressoraMFD Lib "CONVECF.DLL" (ByRef Ack As Long, ByRef St1 As Long, ByRef St2 As Long, ByRef St3 As Long) As Integer
Public Declare Function ECF_SubTotal Lib "CONVECF.DLL" (ByVal Subtotal As String) As Integer
Public Declare Function ECF_AbreRelatorioGerencialMFD Lib "CONVECF.DLL" (ByVal Indice As String) As Integer
Public Declare Function ECF_CapturaDocumentos Lib "CONVECF.DLL" (ByVal TIPO As String, ByVal FAIXA1 As String, ByVal FAIXA2 As String, ByVal DESTINO As String, ByVal EXIBE As String) As Integer

