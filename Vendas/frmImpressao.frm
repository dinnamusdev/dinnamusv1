VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmImpressao 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   1290
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   4170
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmImpressao.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   4170
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog impressora 
      Left            =   1620
      Top             =   810
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin VB.CommandButton brSair 
      BackColor       =   &H00C0C0C0&
      Caption         =   "x"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   230
      Left            =   3920
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   10
      Width           =   255
   End
   Begin VB.OptionButton optImpressora 
      BackColor       =   &H00000000&
      Caption         =   "Papel A4."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   1
      Left            =   0
      TabIndex        =   2
      Top             =   810
      Width           =   1935
   End
   Begin VB.OptionButton optImpressora 
      BackColor       =   &H00000000&
      Caption         =   "Bobina (Mini-impressora)."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   360
      Width           =   2535
   End
   Begin VB.CommandButton btImprimir 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Imprimir - F9"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2880
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1020
      Width           =   1215
   End
   Begin Crystal.CrystalReport RelOrcamento 
      Left            =   2400
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   330
      Left            =   0
      Top             =   1200
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ParRelatorios"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Image Image2 
      Height          =   1350
      Left            =   5
      Picture         =   "frmImpressao.frx":1E5A
      Top             =   0
      Width           =   4125
   End
End
Attribute VB_Name = "frmImpressao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bIgnoraFormActive As Boolean
Public VendaRapida As Boolean
Public vNomeDocumento As String
Public vCodigoOrcamento As Double
Public vDocImpresso As String

Private vTotalDevolvido As Currency
Private vTotalBurto As Currency
Private vTotalDesconto As Currency
Private vTotalnota As Currency
Private vTipoVenda As String

Private vTotalDescontoPed As Currency
Private vTotalped As Currency
Private vTotalIPI As Currency

Private itensorc As New ADODB.Recordset
Private datPrimaryRs As New ADODB.Recordset
Private ItensADevolver As New ADODB.Recordset
Private Pagtoorc As New ADODB.Recordset
Private Parcorc As New ADODB.Recordset
Public cTipoComprovante As String


Private Sub Form_Activate()
On Error GoTo eorjkrj
    If bIgnoraFormActive Then Exit Sub
    
    If VendaRapida = True Then
        optImpressora(0).Value = True
        optImpressora(1).Value = False
        btImprimir_Click
        Unload Me
        Exit Sub
    End If

    If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
            optImpressora(0).Value = True
            optImpressora(1).Value = False
            cTipoComprovante = ""
        ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
            optImpressora(0).Value = False
            optImpressora(1).Value = True
        Else
            optImpressora(0).Value = True
            optImpressora(1).Value = False
        End If
    End If
    btImprimir.SetFocus
    
Exit Sub
eorjkrj:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo eorjkrj
    
    If datPrimaryRs.State = 1 Then
        datPrimaryRs.Close
    End If
    If itensorc.State = 1 Then
        itensorc.Close
    End If
    If Pagtoorc.State = 1 Then
        Pagtoorc.Close
    End If
    If Parcorc.State = 1 Then
        Parcorc.Close
    End If
    If ItensADevolver.State = 1 Then
        ItensADevolver.Close
    End If

Exit Sub
eorjkrj:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")

End Sub

Private Sub btImprimir_Click()
On Error GoTo eorjkrj
    Dim vTotalLinhas As Integer
    Dim nIndice As Integer
    If vDocImpresso <> "PedidoCompra" Then
        If optImpressora(0).Value = True Then
            If vNomeDocumento = "Orçamento" Or vNomeDocumento = "Venda" Or vNomeDocumento = "Cotação" Then
                While Imprimindo_Venda = False
                    If MsgBox("Ocorreram erros durante a impressão do documento." & vbCrLf & "Você deseja imprimir novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        Exit Sub
                    End If
                Wend
            ElseIf vNomeDocumento = "Reimprimir" Then
                vNomeDocumento = "Orçamento"
                If Len(Trim(vCodigoOrcamento)) <= 0 Then
                    MsgBox "Parâmetros inválidos." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Codigo da venda não informado.", "")
                End If
                While Set_Parametros_Venda(vCodigoOrcamento, vNomeDocumento) = False
                    If MsgBox("Ocorreram erros ao carregar o documento." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        Exit Sub
                    End If
                Wend
                While Imprimindo_Venda = False
                    If MsgBox("Ocorreram erros durante a impressão do documento." & vbCrLf & "Você deseja imprimir novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        Exit Sub
                    End If
                Wend
            Else
                Imprimindo
            End If
        ElseIf optImpressora(1).Value = True Then
            If UCase(cTipoComprovante = "") Then
                If UCase(Orcamento.tipodocumento) = "COTAÇÃO" Then
                   RelOrcamento.ReportFileName = "Orcamento.rpt"
                ElseIf UCase(Orcamento.tipodocumento) = "ORÇAMENTO" Then
                        RelOrcamento.ReportFileName = IIf(IsNull(Form1.lojaAtual.Recordset!ArquivoComprovanteOrcamento), "OrcamentoModoTexto.rpt", Form1.lojaAtual.Recordset!ArquivoComprovanteOrcamento)
                ElseIf UCase(Orcamento.tipodocumento) = "VENDA" Then
                        RelOrcamento.ReportFileName = IIf(IsNull(Form1.lojaAtual.Recordset!ArquivoComprovanteVenda), "OrcamentoModoTexto.rpt", Form1.lojaAtual.Recordset!ArquivoComprovanteVenda)
                Else
                   RelOrcamento.ReportFileName = "OrcamentoModoTexto.rpt"
                End If
            Else
                RelOrcamento.ReportFileName = "Orcamento.rpt"
            End If
            
            
            LogarRelatorio RelOrcamento
            RelOrcamento.ParameterFields(0) = "CodigoOrcamento;" & vCodigoOrcamento & ";true"
             
            RelOrcamento.Action = 1
        End If
    Else
        If optImpressora(0).Value = True Then
            While Set_Parametros_Compra(vCodigoOrcamento, vNomeDocumento) = False
                If MsgBox("Ocorreram erros ao carregar o documento." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    Exit Sub
                End If
            Wend
            While Imprimindo_Compra = False
                If MsgBox("Ocorreram erros durante a impressão do documento." & vbCrLf & "Você deseja imprimir novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    Exit Sub
                End If
            Wend
        ElseIf optImpressora(1).Value = True Then
             
             
            
            RelOrcamento.ReportFileName = "compra.rpt"
            LogarRelatorio RelOrcamento
            
            
            RelOrcamento.SelectionFormula = "{dadosped.codigo}=" & vCodigoOrcamento
            RelOrcamento.Action = 1
             
        End If
    End If
    
    brSair_Click

Exit Sub
eorjkrj:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Resume Next
End Sub

Private Sub brSair_Click()
    Unload Me
End Sub

Public Function Set_datPrimaryrs(adoParametro As ADODB.Recordset) As Boolean
On Error GoTo Erro

Set datPrimaryRs = adoParametro

Set_datPrimaryrs = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Set_datPrimaryrs = False
End Function

Public Function Set_itensorc(adoParametro As ADODB.Recordset) As Boolean
On Error GoTo Erro

Set itensorc = adoParametro

Set_itensorc = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Set_itensorc = False
End Function

Public Function Set_Parcorc(adoParametro As ADODB.Recordset) As Boolean
On Error GoTo Erro

Set Parcorc = adoParametro

Set_Parcorc = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Set_Parcorc = False
End Function

Public Function Set_Pagtoorc(adoParametro As ADODB.Recordset) As Boolean
On Error GoTo Erro

Set Pagtoorc = adoParametro

Set_Pagtoorc = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Set_Pagtoorc = False
End Function

Public Function Set_ItensADevolver(adoParametro As ADODB.Recordset) As Boolean
On Error GoTo Erro

Set ItensADevolver = adoParametro

Set_ItensADevolver = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Set_ItensADevolver = False
End Function

Public Function Set_Parametros_Venda(CodigoOrcamento As Double, TipodaVenda As String) As Boolean
On Error GoTo eorjkrj
            
            paramentros.RecordSource = "select * from dadosorc where codigo=" & CodigoOrcamento & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
            paramentros.Refresh
            If paramentros.Recordset.RecordCount <= 0 Then
                MsgBox "Venda não encontrada.", vbInformation, "Reimpressão"
                Set_Parametros_Venda = False
                Exit Function
            Else
                Set_datPrimaryrs paramentros.Recordset
            End If
            
            If Form1.lojaAtual.Recordset!imprimirnotaordemalfa Then
               paramentros.RecordSource = "select * from itensorc where codigo=" & CodigoOrcamento & " order by descricao"
            Else
               paramentros.RecordSource = "select * from itensorc where codigo=" & CodigoOrcamento
            End If
            paramentros.Refresh
            If paramentros.Recordset.RecordCount <= 0 Then
                MsgBox "Venda não encontrada.", vbInformation, "Reimpressão"
                Set_Parametros_Venda = False
                Exit Function
            Else
                Set_itensorc paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from pagtoorc where codigo=" & CodigoOrcamento
            paramentros.Refresh
            If paramentros.Recordset.RecordCount > 0 Then
                Set_Pagtoorc paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from parcorc where codigo=" & CodigoOrcamento
            paramentros.Refresh
            If paramentros.Recordset.RecordCount > 0 Then
                Set_Parcorc paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from itensdevolvidos where codigo=" & CodigoOrcamento
            paramentros.Refresh
            If paramentros.Recordset.RecordCount > 0 Then
                Set_ItensADevolver paramentros.Recordset
            End If
            
            vTotalBurto = datPrimaryRs!totalbruto
            vTotalDesconto = datPrimaryRs!Desconto
            vTotalnota = datPrimaryRs!valor
    
Exit Function
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Function

Public Function Set_Parametros_Compra(CodigoCompra As Double, TipodaVenda As String) As Boolean
On Error GoTo eorjkrj
            
            paramentros.RecordSource = "select * from dadosped where codigo=" & CodigoCompra & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
            paramentros.Refresh
            If paramentros.Recordset.RecordCount <= 0 Then
                MsgBox "Nota não encontrada.", vbInformation, "Reimpressão"
                Set_Parametros_Compra = False
                Exit Function
            Else
                Set_datPrimaryrs paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from ItensPed where codigo=" & CodigoCompra
            paramentros.Refresh
            If paramentros.Recordset.RecordCount <= 0 Then
                MsgBox "Nota não encontrada.", vbInformation, "Reimpressão"
                Set_Parametros_Compra = False
                Exit Function
            Else
                Set_itensorc paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from pagtoPED where codigo=" & CodigoCompra
            paramentros.Refresh
            If paramentros.Recordset.RecordCount > 0 Then
                Set_Pagtoorc paramentros.Recordset
            End If
            
            paramentros.RecordSource = "select * from parcPED where codigo=" & CodigoCompra
            paramentros.Refresh
            If paramentros.Recordset.RecordCount > 0 Then
                Set_Parcorc paramentros.Recordset
            End If
            
            vTotalBurto = IIf(IsNull(datPrimaryRs!totalbruto) = True, 0, datPrimaryRs!totalbruto)
            vTotalIPI = IIf(IsNull(datPrimaryRs!ValorIPI) = True, 0, datPrimaryRs!ValorIPI)
            vTotalDescontoPed = IIf(IsNull(datPrimaryRs!DescontoPed) = True, 0, datPrimaryRs!DescontoPed)
            vTotalDesconto = IIf(IsNull(datPrimaryRs!Desconto) = True, 0, datPrimaryRs!Desconto)
            vTotalped = IIf(IsNull(datPrimaryRs!valorped) = True, 0, datPrimaryRs!valorped)
            vTotalnota = IIf(IsNull(datPrimaryRs!valor) = True, 0, datPrimaryRs!valor)
            
            Set_Parametros_Compra = True
    
Exit Function
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Function

Private Function Imprimindo_Compra() As Boolean
On Error GoTo eorjkrj
Dim strImpresso, strDetalhes, strQtd, strValor, strValorTotal, strValorTotalPed, vPortaImpressora As String
Dim ArvImpresso, ArvImpresso2  As String
    
    Imprimindo_Compra = False
    ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
    Open ArvImpresso1 For Output As #1
    
        cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
        cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
        cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
        cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
        cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
        
        Print #1, " "
        Print #1, " "
        
        Print #1, cNomeEmpresaAtiva
        Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
        Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
        Print #1, "------------------------------------------------"
        Print #1, UCase(vNomeDocumento)
        Print #1, "------------------------------------------------"
        Print #1, "Compra Registrada Nº " & datPrimaryRs!Codigo & "    " & IIf(IsNull(datPrimaryRs!Data), "", datPrimaryRs!Data) & "   " & IIf(IsNull(datPrimaryRs!Hora), "", datPrimaryRs!Hora)
        Print #1, IIf(IsNull(datPrimaryRs!CodCliente), "", datPrimaryRs!CodCliente) & " - " & IIf(IsNull(datPrimaryRs!cliente), "** Consumidor **", datPrimaryRs!cliente)
        
        If IsNull(datPrimaryRs!cliente) = False Or Trim(datPrimaryRs!cliente) <> "** Fornecedor **" Or datPrimaryRs!CodCliente <> Form1.lojaAtual.Recordset!ClientePadrao Then
            DoEvents
            paramentros.RecordSource = "select * from Fornecedores where codigo=" & datPrimaryRs!CodCliente & " and loja=" & RetornaCodigoLojaMatriz
            paramentros.Refresh
            paramentros.Recordset.MoveFirst
            Print #1, "CNPJ/CPF: " & IIf(IsNull(paramentros.Recordset!CPF), "", paramentros.Recordset!CPF) & "    I.E./RG: " & IIf(IsNull(paramentros.Recordset!RG), "", paramentros.Recordset!RG)
            Print #1, "Endereço: " & IIf(IsNull(paramentros.Recordset!Endereco), "", paramentros.Recordset!Endereco)
            Print #1, "Bairro: " & IIf(IsNull(paramentros.Recordset!Bairro), "", paramentros.Recordset!Bairro) & "    Cidade: " & IIf(IsNull(paramentros.Recordset!Cidade), "", paramentros.Recordset!Cidade) & "   FONE:" & IIf(IsNull(paramentros.Recordset!fone1), "", paramentros.Recordset!fone1)
        End If
        
        Print #1, "------------------------------------------------"
        Print #1, "Responsavel: " & IIf(IsNull(datPrimaryRs!CODVENDEDOR), "", datPrimaryRs!CODVENDEDOR) & "  " & IIf(IsNull(datPrimaryRs!Vendedor), "", datPrimaryRs!Vendedor)
        
        Print #1, "------------------------------------------------"
        Print #1, "Ref.  Descrição      Qt.     Preco         Total"
        Print #1, "------------------------------------------------"
        
        itensorc.MoveFirst
        nTotalItens = 0
        With itensorc
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                    cDescricaoItem = ""
                    If IsNull(!Quantidade) = False And !Quantidade > 0 Then
                        DoEvents
                        cDescricaoItem = !descricao
                        If Not IsNull(!Unidade) Then
                            Print #1, Left(cDescricaoItem, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                        Else
                            Print #1, Left(cDescricaoItem, 40)
                        End If
                        strImpresso = ""
                        strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                        strQtd = Padr(IIf(IsNull(!Quantidade), " ", !Quantidade), 3, " ")
                        nTotalItens = nTotalItens + !Quantidade
                        strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                        strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                        strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                        strImpresso = strImpresso & strQtd
                        strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                        strImpresso = strImpresso & strValor
                        strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                        strImpresso = strImpresso & strValorTotal
                        Print #1, strImpresso
                    End If
                    If IsNull(!qtdevolve) = False And !qtdevolve > 0 Then
                        DoEvents
                        If Len(Trim(cDescricaoItem)) <= 0 Then
                            cDescricaoItem = !descricao
                            If Not IsNull(!Unidade) Then
                                Print #1, Left(cDescricaoItem, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                            Else
                                Print #1, Left(cDescricaoItem, 40)
                            End If
                        End If
                        strImpresso = ""
                        strDetalhes = Padr("Dados do Ped.", 14, " ")
                        strQtd = Padr(IIf(IsNull(!qtdevolve), " ", !qtdevolve), 3, " ")
                        strValor = Padl(IIf(IsNull(!precoped), 0, Format(!precoped, "###,##0.00")), 0)
                        strValorTotalPed = Padl(IIf(IsNull(!totalped), 0, Format(!totalped, "###,##0.00")), 0)
                        strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                        strImpresso = strImpresso & strQtd
                        strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                        strImpresso = strImpresso & strValor
                        strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                        strImpresso = strImpresso & strValorTotal
                        Print #1, strImpresso
                    End If
                    .MoveNext
                Wend
            End If
        End With
        itensorc.MoveFirst
        'While Not itensorc.EOF
        '    DoEvents
        '    vTotalBurto = vTotalBurto + itensorc!Total
        '    itensorc.MoveNext
        'Wend
        'vTotalDesconto = IIf(IsNull(datPrimaryrs!DESCONTO), "", datPrimaryrs!DESCONTO)
        'vTotalnota = Round2(vTotalBurto - vTotalDesconto)
         
        Print #1, "------------------------------------------------"
        Print #1, "             TOTAL BRUTO R$ " & IIf(Val(vTotalBurto) > 0, Format(vTotalBurto, "##,###.00"), "0")
        Print #1, "               TOTAL IPI R$ " & IIf(Val(vTotalIPI) > 0, Format(vTotalIPI, "##,###.00"), "0")
        Print #1, "         DESCONTO PEDIDO R$ " & IIf(Val(vTotalDescontoPed) > 0, Format(vTotalDescontoPed, "##,###.00"), "0")
        Print #1, "           DESCONTO NOTA R$ " & IIf(Val(vTotalDesconto) > 0, Format(vTotalDesconto, "##,###.00"), "0")
        Print #1, "           TOTAL PEDIDO. R$ " & IIf(Val(vTotalped) > 0, Format(vTotalped, "##,###.00"), "0")
        Print #1, "              TOTAL NOTA R$ " & IIf(Val(vTotalnota) > 0, Format(vTotalnota, "##,###.00"), "0")
        Print #1, "             TOTAL DE ITENS " & nTotalItens
        Print #1, "------------------------------------------------"

        If vNomeDocumento = "Registrar Compra" Then
            Print #1, "Duplicatas"
            Print #1, "------------------------------------------------"
            DoEvents
            With Pagtoorc
                 .MoveFirst
                 While Not .EOF
                      DoEvents
                      Print #1, !CodForma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
            End With
            Print #1, "------------------------------------------------"
            
            Dim vDateparcela As String
            vDateparcela = datPrimaryRs!Data
            DoEvents
            With Parcorc
                 If .RecordCount >= 1 And !Data <> date Then
                    .MoveFirst
                    Print #1, "Detalhes da Duplicata"
                    Print #1, "------------------------------------------------"
                    While Not .EOF
                        DoEvents
                        If !Data <> vDateparcela Then
                            Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                        End If
                        .MoveNext
                    Wend
                    Print #1, ""
                    Print #1, "------------------------------------------------"
                 End If
            End With
            Print #1, "------------------------------------------------"
        
        End If
        Print #1, "------------------------------------------------"
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
    
    Close #1

    Dim Submit As String
    Dim NomeImpressora As String
    Dim portaImpressora As String
    Dim prn As Printer
    
    Submit = UCase(Trim(ArvImpresso1))
    If Not IsFile(Submit) Then
       Exit Function
    End If
    
    If vNomeDocumento = "Registrar Compra" Then
        NomeImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impOrcamento")
        portaImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento")
    Else
        NomeImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCotacao")
        portaImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao")
    End If

    If IsNull(NomeImpressora) = True Or IsNull(portaImpressora) = True Or Len(Trim(NomeImpressora)) <= 0 Or Len(Trim(portaImpressora)) <= 0 Then
        If Len(ArvImpresso1) > 0 Then
            Open ArvImpresso1 For Input As #1
                 ArvImpresso2 = Input(LOF(1), #1)
            Close
            Printer.Print ArvImpresso2
            Printer.EndDoc
        End If
    Else
        For Each prn In Printers
           If Trim(NomeImpressora) = prn.DeviceName And Trim(portaImpressora) = prn.port Then
                 Call SpoolFile(Submit, prn.DeviceName)
                 Exit For
           End If
        Next prn
        Kill ArvImpresso1
    End If

    Imprimindo_Compra = True
    
Exit Function
eorjkrj:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Imprimindo_Compra = False
Resume Next
End Function


Private Function Imprimindo_Venda() As Boolean
On Error GoTo eorjkrj
Dim strImpresso, strDetalhes, strQtd, strValor, strValorTotal, vPortaImpressora As String
Dim ArvImpresso As String
    
    Imprimindo_Venda = True
    ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
    Open ArvImpresso1 For Output As #1
    
        cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
        cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
        cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
        cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
        cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
        
        Print #1, " "
        Print #1, " "
        
        If Form1.lojaAtual.Recordset!imprimirdadosdalojanota Then
           Print #1, cNomeEmpresaAtiva
           Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
           Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
        End If
        Print #1, "------------------------------------------------"
        Print #1, UCase(vNomeDocumento)
        Print #1, "------------------------------------------------"
        Print #1, "Doc Nº " & datPrimaryRs!Codigo & "    " & IIf(IsNull(datPrimaryRs!Data), "", datPrimaryRs!Data) & "   " & IIf(IsNull(datPrimaryRs!Hora), "", datPrimaryRs!Hora)
        Print #1, IIf(IsNull(datPrimaryRs!CodCliente), "", datPrimaryRs!CodCliente) & " - " & IIf(IsNull(datPrimaryRs!cliente), "** Consumidor **", datPrimaryRs!cliente)
        
        If IsNull(datPrimaryRs!cliente) = False Or Trim(datPrimaryRs!cliente) <> "** Consumidor **" Or datPrimaryRs!CodCliente <> Form1.lojaAtual.Recordset!ClientePadrao Then
            DoEvents
            paramentros.RecordSource = "select * from clientes where codigo=" & datPrimaryRs!CodCliente & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            paramentros.Refresh
            paramentros.Recordset.MoveFirst
            
            Print #1, "CNPJ/CPF: " & paramentros.Recordset!CPF & "    I.E./RG: " & paramentros.Recordset!RG
            Print #1, "Endereço: " & paramentros.Recordset!Endereco
            Print #1, "Bairro: " & paramentros.Recordset!Bairro & "    Cidade: " & paramentros.Recordset!Cidade & "   FONE:" & paramentros.Recordset!fone1
        End If
        
        Print #1, "------------------------------------------------"

        paramentros.RecordSource = "SELECT usuario.codigo AS CodigoUsuario, usuario.nome AS NomeUsuario, caixas.codigo AS CodigoCaixa, caixas.nome AS NomeCaixa " & _
            "FROM caixas INNER JOIN usuario ON caixas.OperadorCX = usuario.codigo " & _
            "Where (usuario.Codigo = " & IIf(IsNull(datPrimaryRs!CODCAIXA), "", datPrimaryRs!CODCAIXA) & ") " & _
            "And (caixas.Codigo = " & IIf(IsNull(datPrimaryRs!ObjetoCaixa), "", datPrimaryRs!ObjetoCaixa) & ")"
        paramentros.Refresh
        DoEvents
        With paramentros.Recordset
             .MoveFirst
             If .RecordCount = 1 Then
                  Print #1, "Caixa: " & IIf(IsNull(!CodigoCaixa), "", CStr(!CodigoCaixa)) & " - " & IIf(IsNull(!NomeCaixa), "", !NomeCaixa)
                  Print #1, "Operador: " & IIf(IsNull(!NomeUsuario), "", !NomeUsuario)
             Else
                  Print #1, "Caixa:"
                  Print #1, "Operador:"
             End If
        End With
                
        Print #1, "Vendedor " & IIf(IsNull(datPrimaryRs!CODVENDEDOR), "", datPrimaryRs!CODVENDEDOR) & "  " & IIf(IsNull(datPrimaryRs!Vendedor), "", datPrimaryRs!Vendedor)
        If ItensADevolver.RecordCount > 0 Then
            Print #1, "------------------------------------------------"
            Print #1, "ITENS DEVOLVIDOS--------------------------------"
            Print #1, "Ref.  Descrição      Qt.     Preco         Total"
            Print #1, "------------------------------------------------"
            ItensADevolver.MoveFirst
            DoEvents
            nTotalItens = 0
            vTotalDevolvido = 0
            With ItensADevolver
                If RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                        DoEvents
                        If Not IsNull(!Unidade) Then
                           Print #1, Left(!descricao, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                        Else
                           Print #1, Left(!descricao, 40)
                        End If
                        strImpresso = ""
                        strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                        strQtd = Padr(IIf(IsNull(!Quantidade), " ", !Quantidade), 3, " ")
                        nTotalItens = nTotalItens + !Quantidade
                        strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                        strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                        vTotalDevolvido = vTotalDevolvido + CCur(strValorTotal)
                        strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                        strImpresso = strImpresso & strQtd
                        strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                        strImpresso = strImpresso & strValor
                        strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                        strImpresso = strImpresso & strValorTotal
                        Print #1, strImpresso
                        .MoveNext
                    Wend
                End If
            End With
            Print #1, "------------------------------------------------"
            Print #1, "             TOTAL BRUTO R$ " & Format(vTotalDevolvido, "##,###.00")
        End If
        
        Print #1, "------------------------------------------------"
        Print #1, "Ref.  Descrição      Qt.     Preco         Total"
        Print #1, "------------------------------------------------"
        
        itensorc.MoveFirst
        nTotalItens = 0
         
        With itensorc
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                    DoEvents
                    cDescricaoItem = !descricao
                    If Not IsNull(!nome_impresso) Then
                       If Len(Trim(!nome_impresso)) > 0 Then
                          cDescricaoItem = !nome_impresso
                       End If
                    End If
                    If Not IsNull(!Unidade) Then
                     Print #1, Left(cDescricaoItem, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                    Else
                     Print #1, Left(cDescricaoItem, 40)
                    End If
                    strImpresso = ""
                    strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                    strQtd = Padr(IIf(IsNull(!Quantidade), " ", !Quantidade), 3, " ")
                    nTotalItens = nTotalItens + !Quantidade
                    strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                    strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                    strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                    strImpresso = strImpresso & strQtd
                    strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                    strImpresso = strImpresso & strValor
                    strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                    strImpresso = strImpresso & strValorTotal
                    Print #1, strImpresso
                    .MoveNext
                Wend
            End If
        End With
        itensorc.MoveFirst
        While Not itensorc.EOF
            DoEvents
            vTotalBurto = vTotalBurto + itensorc!Total
            itensorc.MoveNext
        Wend
        vTotalDesconto = IIf(IsNull(datPrimaryRs!Desconto), "", datPrimaryRs!Desconto)
        vTotalnota = Round2(vTotalBurto - vTotalDesconto, 2)
         
        Print #1, "------------------------------------------------"
        Print #1, "             TOTAL BRUTO R$ " & IIf(Val(vTotalBurto) > 0, Format(vTotalBurto, "##,###.00"), "0")
        Print #1, "                DESCONTO R$ " & IIf(Val(vTotalDesconto) > 0, Format(vTotalDesconto, "##,###.00"), "0")
        Print #1, "              TOTAL LIQ. R$ " & IIf(Val(vTotalnota) > 0, Format(vTotalnota, "##,###.00"), "0")
        Print #1, "             TOTAL DE ITENS " & nTotalItens
        Print #1, "------------------------------------------------"

        If vNomeDocumento = "Orçamento" Or vNomeDocumento = "Venda" Then
            Print #1, "Forma de Pagamento"
            Print #1, "------------------------------------------------"
            DoEvents
            With Pagtoorc
                 .MoveFirst
                 While Not .EOF
                      DoEvents
                      Print #1, !CodForma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
            End With
            Print #1, "------------------------------------------------"
            
            Dim vDateparcela As String
            vDateparcela = datPrimaryRs!Data
            DoEvents
            With Parcorc
                 If .RecordCount >= 1 And !Data <> date Then
                    .MoveFirst
                    Print #1, "Detalhes do Pagamento"
                    Print #1, "------------------------------------------------"
                    While Not .EOF
                        DoEvents
                        If !Data <> vDateparcela Then
                            Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                        End If
                        .MoveNext
                    Wend
                    Print #1, ""
                    Print #1, "------------------------------------------------"
                    Print #1, "RECONHECO E PAGAREI A QUANTIA ACIMA"
                 End If
            End With
            Print #1, "------------------------------------------------"
             
            If IsNull(datPrimaryRs!entrega) = False Then
                Print #1, "End. de Entrega"
                Print #1, datPrimaryRs!entrega
            End If
        End If
        Print #1, "------------------------------------------------"
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
        Print #1, " "
    
    Close #1

    Dim Submit As String
    Dim NomeImpressora As String
    Dim portaImpressora As String
    Dim prn As Printer
    
    Submit = UCase(Trim(ArvImpresso1))
    If Not IsFile(Submit) Then
       Exit Function
    End If
    
    If vNomeDocumento = "Orçamento" Or vNomeDocumento = "Venda" Then
        NomeImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impOrcamento")
        portaImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portOrcamento")
    Else
        NomeImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "impCotacao")
        portaImpressora = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "portCotacao")
    End If

    For Each prn In Printers
       If Trim(NomeImpressora) = prn.DeviceName And Trim(portaImpressora) = prn.port Then
             Call SpoolFile(Submit, prn.DeviceName)
             Exit For
       End If
    Next prn

    Kill ArvImpresso1
    
    Imprimindo_Venda = True
    
Exit Function
eorjkrj:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description & " - " & Err.Number, "")
Imprimindo_Venda = False
Resume Next
End Function
Public Function Imprimindo() As Boolean
On Error GoTo eorjkrj
Dim pImpressoraSelecionada As Printer
Dim nPosicaoFimDoc As Double
Dim cDadosCompl As String
Dim cDadosCompl2 As String
Dim ArvImpresso2 As String
Dim vOperador As String
Dim cNomeImpressoraNFiscal As String
With Orcamento
    If UCase(.tipodocumento) <> "COTAÇÃO" Then
        .adoConsultas.RecordSource = "SELECT * FROM Caixas WHERE Codigo=" & cCodCaixa & " and loja=" & RetornaCodigoLojaMatriz
        .adoConsultas.Refresh
        vOperador = .dbcombo3.Text
        With .adoConsultas.Recordset
             .MoveFirst
             If .RecordCount = 1 Then
                  cDadosCompl = "Caixa: " & IIf(Len(Trim(CStr(!Codigo))) > 0, CStr(!Codigo), "") & " - " & IIf(Len(Trim(!nome)) > 0, !nome, "")
             End If
        End With
        cDadosCompl2 = "Operador: " & IIf(Len(Trim(vOperador)) > 0, vOperador, "")
        
    End If
    bIgnoraFormActive = True
    Set pImpressoraSelecionada = pImpressoras.ImpressorasDisponiveis.Item(1)
    
    If Not pImpressoraSelecionada Is Nothing Then
         
           
         Set Printer = pImpressoraSelecionada
         If UCase(Printer.DeviceName) Like "*DATAREGIS*" Then
           cNomeImpressoraNFiscal = "Dataregis"
         End If
         
         RelOrcamento.Destination = crptToFile
         RelOrcamento.PrintFileName = "nota.txt"
         RelOrcamento.PrintFileType = crptText
         RelOrcamento.ProgressDialog = False
         If UCase(.tipodocumento) = "COTAÇÃO" Then
            RelOrcamento.ReportFileName = IIf(IsNull(Form1.lojaAtual.Recordset!ArquivoComprovanteCotacao), "OrcamentoModoTexto.rpt", Form1.lojaAtual.Recordset!ArquivoComprovanteCotacao)
         ElseIf UCase(.tipodocumento) = "ORÇAMENTO" Then
                 RelOrcamento.ReportFileName = IIf(IsNull(Form1.lojaAtual.Recordset!ArquivoComprovanteOrcamento), "OrcamentoModoTexto.rpt", Form1.lojaAtual.Recordset!ArquivoComprovanteOrcamento)
         ElseIf UCase(.tipodocumento) = "VENDA" Then
                 RelOrcamento.ReportFileName = IIf(IsNull(Form1.lojaAtual.Recordset!ArquivoComprovanteVenda), "OrcamentoModoTexto.rpt", Form1.lojaAtual.Recordset!ArquivoComprovanteVenda)
         Else
            RelOrcamento.ReportFileName = "OrcamentoModoTexto.rpt"
         End If
        If IIf(IsNull(.datPrimaryRs.Recordset!codigocartaofidelidade), "0", .datPrimaryRs.Recordset!codigocartaofidelidade) <> "0" Then
           If .datPrimaryRs.Recordset!codigocartaofidelidade <> "" Then
           Dim nValorDaVenda As Currency, nSaldoAtual As Currency, nPontuacaoAcumulada As Currency, nValorResgate As Currency
           nValorDaVenda = .dDaoDinnamus.GerarResultSet("select sum(valor) ValorVenda from pagtoorc where codigo=" & .datPrimaryRs.Recordset.Fields("codigo")).Fields("ValorVenda").Value
           nPontuacaoAcumulada = IIf(IsNull(.datPrimaryRs.Recordset.Fields("pontuacaovenda").Value), 0, .datPrimaryRs.Recordset.Fields("pontuacaovenda").Value)
           nSaldoAtual = IIf(IsNull(.datPrimaryRs.Recordset.Fields("pontuacaoatual").Value), 0, .datPrimaryRs.Recordset.Fields("pontuacaoatual").Value)
           nValorResgate = IIf(IsNull(.datPrimaryRs.Recordset.Fields("pontuacaoresgate").Value), 0, .datPrimaryRs.Recordset.Fields("pontuacaoresgate").Value)
           cDadosCompl2 = .TextoCartaoFidelidade(.datPrimaryRs.Recordset.Fields("CodigoCartaoFidelidade").Value, .datPrimaryRs.Recordset!cliente, .datPrimaryRs.Recordset!Codigo, nValorDaVenda, nSaldoAtual, nPontuacaoAcumulada, nValorResgate)
           End If
        End If

        RelOrcamento.ParameterFields(0) = "DadosComplementares;" & cDadosCompl & ";true"
        RelOrcamento.ParameterFields(1) = "NomeComprovante;" & UCase(.tipodocumento) & ";true"
        RelOrcamento.ParameterFields(2) = "CodigoOrcamento;" & UCase(.txtFields(0)) & ";true"
        RelOrcamento.ParameterFields(3) = "DadosComplementares2;" & cDadosCompl2 & ";true"
        'RelOrcamento.PrinterSelect
         
         
        
         LogarRelatorio RelOrcamento
        
         RelOrcamento.Action = 1
         
         Dim cConteudoDoArquivo As String
         Open RelOrcamento.PrintFileName For Input As #1
              ArvImpresso2 = Input(LOF(1), #1)
         Close #1
         
         'Remove os caracteres especiais inseridos pelo crystal
         nPosicaoFimDoc = InStr(ArvImpresso2, "@@**dinnamus**@@")
         
         If nPosicaoFimDoc > 0 Then
            ArvImpresso2 = Mid(ArvImpresso2, 1, nPosicaoFimDoc - 1)
         End If
         
         Printer.Print ArvImpresso2
         
         For i = 1 To 5
             Printer.Print "" & vbCrLf
         Next
         'Printer.Print cDadosCompl2
         Printer.EndDoc
         
        troconota.AcionaGuilhotinaLPT1 cNomeImpressoraNFiscal
         
         Imprimindo = True
         
         
    End If

End With
Exit Function
eorjkrj:
If Err.Number <> 32755 Then 'Impressao cancela pelo operador
    If Err.Number <> 484 Then
       MsgBox Err.Description & " - " & Err.Number
    Else
       MsgBox "O Sistema não pode detectar uma impressora. Esta nota de venda não sera impressa", vbInformation, "Impressora não detectada"
    End If
    Resume Next
    
End If

End Function

Public Sub Imprimindo2()
On Error GoTo eorjkrj
        
        With Orcamento
        Dim strImpresso, strDetalhes, strQtd, strValor, strValorTotal, vPortaImpressora As String
        Dim ArvImpresso1, ArvImpresso2 As String
        If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
           
           ArvImpresso1 = ""
           'If Orcamento.tipodocumento = "Cotação" Then
           '     vPortaImpressora = GetImpressoraCotacao()
           'Else
           vPortaImpressora = GetImpressoraOrcamento()
           'End If
           If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") Then
               Open Trim(vPortaImpressora) For Output As #1
           Else
               Open "DinArquivImpresso.dai" For Output As #1
               ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
           End If
                
                  If Form1.lojaAtual.Recordset!imprimirnotaordemalfa Then
                     .data1.RecordSource = "select * from itensorc where codigo=" & .txtFields(0) & " order by descricao"
                     .data1.Refresh
                  End If
                
                 nRet = Printer.DeviceName
                 
                    cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
                    cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
                    cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
                    cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
                    cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
                 
                 If Form1.lojaAtual.Recordset!imprimirdadosdalojanota Then
                    Print #1, cNomeEmpresaAtiva
                    Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
                    Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
                 End If
                 Print #1, "------------------------------------------------"
                 Print #1, UCase(.tipodocumento)
                 Print #1, "------------------------------------------------"
                 Print #1, "Doc Nº " & .datPrimaryRs.Recordset!Codigo & "    " & .MaskEdBox1 & "   " & .MaskEdBox2
                 Print #1, .txtFields(2) & " - " & .dbcombo1
                 If .dbcombo1 <> "** Consumidor **" Then
                    
                    .data4.RecordSource = "select * from clientes where " & IIf(IsNumeric(.txtFields(2)), "codigo=" & .txtFields(2), "cartaofidelidade='" & .txtFields(2) & "'") & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
                    .data4.Refresh
                    .data4.Recordset.MoveFirst
                    
                    Print #1, "CNPJ/CPF: " & .data4.Recordset!CPF & "    I.E./RG: " & .data4.Recordset!RG
                    Print #1, "Endereço: " & .data4.Recordset!Endereco
                    Print #1, "Bairro: " & .data4.Recordset!Bairro & "    Cidade: " & .data4.Recordset!Cidade & "   FONE:" & .data4.Recordset!fone1
                    
                 End If
                 Print #1, "------------------------------------------------"
                 Print #1, "Vendedor " & .txtFields(3) & "  " & .dbcombo3
                 
                 If .ItensADevolver.Recordset.RecordCount > 0 Then
                    Print #1, "------------------------------------------------"
                    Print #1, "ITENS DEVOLVIDOS--------------------------------"
                    Print #1, "Ref.  Descrição      Qt.     Preco         Total"
                    Print #1, "------------------------------------------------"
                    .ItensADevolver.Recordset.MoveFirst
                    nTotalItens = 0
                    With .ItensADevolver.Recordset
                        If .RecordCount > 0 Then
                           .MoveFirst
                           While Not .EOF
                                    
                                    If Not IsNull(!Unidade) Then
                                       Print #1, Left(!descricao, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                                    Else
                                       Print #1, Left(!descricao, 40)
                                    End If
                                
                                    strImpresso = ""
                                    strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                                    strQtd = Padr(IIf(IsNull(!Quantidade), " ", !Quantidade), 3, " ")
                                    nTotalItens = nTotalItens + !Quantidade
                                    strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                                    strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                                    strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                                    strImpresso = strImpresso & strQtd
                                    strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                                    strImpresso = strImpresso & strValor
                                    strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                                    strImpresso = strImpresso & strValorTotal
                                    Print #1, strImpresso
                                    .MoveNext
                           Wend
                        End If
                    End With
                    Print #1, "------------------------------------------------"
                    Print #1, "             TOTAL BRUTO R$ " & Format(.totalbruto2, "##,###.00")
                 End If
                 
                Print #1, "------------------------------------------------"
                Print #1, "Ref.  Descrição      Qt.     Preco         Total"
                Print #1, "------------------------------------------------"
                
                .data1.Recordset.MoveFirst
                nTotalItens = 0
                 
                With .data1.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                                cDescricaoItem = !descricao
                                If Not IsNull(!nome_impresso) Then
                                   If Len(Trim(!nome_impresso)) > 0 Then
                                      cDescricaoItem = !nome_impresso
                                   End If
                                End If
                                If Not IsNull(!Unidade) Then
                                 Print #1, Left(cDescricaoItem, 35) & "-" & Padr(Left(!Unidade, 4), 4, " ")
                                Else
                                 Print #1, Left(cDescricaoItem, 40)
                                End If
                                
                                strImpresso = ""
                                strDetalhes = Padr(IIf(IsNull(!ref), " ", !ref), 14, " ")
                                strQtd = Padr(IIf(IsNull(!Quantidade), " ", !Quantidade), 3, " ")
                                nTotalItens = nTotalItens + !Quantidade
                                strValor = Padl(IIf(IsNull(!Preco), 0, Format(!Preco, "###,##0.00")), 0)
                                strValorTotal = Padl(IIf(IsNull(!Total), 0, Format(!Total, "###,##0.00")), 0)
                                strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                                strImpresso = strImpresso & strQtd
                                strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                                strImpresso = strImpresso & strValor
                                strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                                strImpresso = strImpresso & strValorTotal
                                Print #1, strImpresso
                                .MoveNext
                       Wend
                    End If
                End With
                 
                 Print #1, "------------------------------------------------"
                 Print #1, "             TOTAL BRUTO R$ " & Format(.totalbruto, "##,###.00")
                 Print #1, "                DESCONTO R$ " & Format(.DescNota, "##,###.00")
                 Print #1, "              TOTAL LIQ. R$ " & Format(.totalmov, "##,###.00")
                 Print #1, "             TOTAL DE ITENS " & nTotalItens
                 Print #1, "------------------------------------------------"
                 
                 
                 If .tipodocumento = "Orçamento" Then
                 Print #1, "Forma de Pagamento"
                 Print #1, "------------------------------------------------"
                 
                 .adoConsultas.RecordSource = "SELECT * FROM Caixas WHERE Codigo=" & cCodCaixa & " and loja=" & RetornaCodigoLojaMatriz
                 .adoConsultas.Refresh
                 Dim vOperador As String
                 vOperador = .dbcombo3.Text
                 With .adoConsultas.Recordset
                      .MoveFirst
                      If .RecordCount = 1 Then
                           Print #1, "Caixa: " & IIf(Len(Trim(CStr(!Codigo))) > 0, CStr(!Codigo), "") & " - " & IIf(Len(Trim(!nome)) > 0, !nome, "")
                           Print #1, "Operador: " & IIf(Len(Trim(vOperador)) > 0, vOperador, "")
                      Else
                           Print #1, "Caixa:"
                           Print #1, "Operador:"
                      End If
                 End With
                 
                 With .data5.Recordset
                      .MoveFirst
                      While Not .EOF
                           Print #1, !CodForma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                           .MoveNext
                      Wend
                 End With
                 Print #1, "------------------------------------------------"
                 
                 Dim vDateparcela As String
                 vDateparcela = .MaskEdBox1
                 .data7.Refresh
                 With .data7.Recordset
                      .MoveLast
                      If .RecordCount >= 1 And !Data <> date Then
                         .MoveFirst
                         Print #1, "Detalhes do Pagamento"
                         Print #1, "------------------------------------------------"
                         
                         While Not .EOF
                               If !Data <> vDateparcela Then
                                  Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                               End If
                              .MoveNext
                         Wend
                         Print #1, ""
                         Print #1, ""
                         Print #1, "------------------------------------------------"
                         Print #1, "RECONHECO E PAGAREI A QUANTIA ACIMA"
                      End If
                 End With
                 Print #1, "------------------------------------------------"
                 
                 If IsNull(.datPrimaryRs.Recordset!entrega) = False Then
                    Print #1, "End. de Entrega"
                    Print #1, .datPrimaryRs.Recordset!entrega
                 End If
                 End If
                 Print #1, "------------------------------------------------"
  
                 If Not IsNull(.datPrimaryRs.Recordset!obs) Then
                    Dim clMensagem As New Collection
                    Set clMensagem = QuebraMensagem(.datPrimaryRs.Recordset!obs, 45)
                    Print #1, "OBS : "
                    For i = 1 To clMensagem.Count
                        Print #1, clMensagem(i)
                    Next
                 End If
                 
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
           Close #1
           
           If Len(ArvImpresso1) > 0 Then
                 Open ArvImpresso1 For Input As #1
                      ArvImpresso2 = Input(LOF(1), #1)
                 Close
                 impressora.ShowPrinter
                 Printer.Print " "
                 Printer.Print " "
                 Printer.Print ArvImpresso2
                 Printer.EndDoc
           End If
        End If
    End With
Exit Sub
eorjkrj:
If Err.Number <> 484 Then
MsgBox Err.Description & " - " & Err.Number
Resume Next
Else
    MsgBox "O Sistema não consigui detectar uma impressora. Esta nota de venda não sera impressa", vbInformation, "Impressora não detectada"
End If
End Sub

Public Sub Parametros_da_Venda(CodigoOrcamento As Double, TipodaVenda As String)
On Error GoTo eorjkrj
            
            Dim cmd As New Command
            
            cmd.ActiveConnection = paramentros.ConnectionString
            cmd.CommandText = "select * from dadosorc where codigo=" & CodigoOrcamento & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
            datPrimaryRs.Open cmd, , adOpenStatic, adLockReadOnly
            If datPrimaryRs.RecordCount <= 0 Then
                MsgBox "Venda não encontrada.", vbInformation, "Reimpressão"
                Unload Me
            End If
            
            If Form1.lojaAtual.Recordset!imprimirnotaordemalfa Then
               cmd.CommandText = "select * from itensorc where codigo=" & CodigoOrcamento & " order by descricao"
            Else
               cmd.CommandText = "select * from itensorc where codigo=" & CodigoOrcamento
            End If
            
            cmd.CommandText = "select * from itensorc where codigo=" & CodigoOrcamento
            itensorc.Open cmd, , adOpenStatic, adLockReadOnly
            If itensorc.RecordCount < 0 Then
                MsgBox "Itens da Venda não encontrados.", vbInformation, "Reimpressão"
                Unload Me
            End If
            
            cmd.CommandText = "select * from pagtoorc where codigo=" & CodigoOrcamento
            Pagtoorc.Open cmd, , adOpenStatic, adLockReadOnly
            If Pagtoorc.RecordCount < 0 Then
                MsgBox "Formas de Pagamentos da Venda não encontradas.", vbInformation, "Reimpressão"
                Unload Me
            End If
            
            cmd.CommandText = "select * from parcorc where codigo=" & CodigoOrcamento
            Parcorc.Open cmd, , adOpenStatic, adLockReadOnly
            If Parcorc.RecordCount < 0 Then
                MsgBox "Parcelas da Venda não encontradas.", vbInformation, "Reimpressão"
                Unload Me
            End If
            
            cmd.CommandText = "select * from itensdevolvidos where codigo=" & CodigoOrcamento
            ItensADevolver.Open cmd, , adOpenStatic, adLockReadOnly

            vCodigoOrcamento = CodigoOrcamento
            vTipoVenda = TipodaVenda
            vTotalBurto = datPrimaryRs!totalbruto
            vTotalDesconto = datPrimaryRs!Desconto
            vTotalnota = datPrimaryRs!valor
    
Exit Sub
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Sub

