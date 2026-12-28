VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form troconota 
   Appearance      =   0  'Flat
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "O"
   ClientHeight    =   5085
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7320
   DrawStyle       =   5  'Transparent
   FillColor       =   &H000000FF&
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   ScaleHeight     =   5085
   ScaleWidth      =   7320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Sair (ESC)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   5760
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4320
      Width           =   1100
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Receber"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   4560
      MaskColor       =   &H00E2EBED&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4320
      Width           =   1100
   End
   Begin MSMask.MaskEdBox dinheiro 
      Height          =   615
      Left            =   2430
      TabIndex        =   0
      Top             =   1575
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   1085
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dinheirotroco 
      Height          =   615
      Left            =   2430
      TabIndex        =   3
      Top             =   3120
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   1085
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   2520
      TabIndex        =   10
      Top             =   3120
      Width           =   255
   End
   Begin MSAdodcLib.Adodc AdoCaixas 
      Height          =   345
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from dadosrelatorio"
      Caption         =   "adoCaixa"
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
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   4920
      Left            =   6930
      TabIndex        =   9
      Top             =   -30
      Width           =   555
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   4635
      Left            =   -270
      TabIndex        =   8
      Top             =   255
      Width           =   555
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   285
      Left            =   0
      TabIndex        =   7
      Top             =   4800
      Width           =   7335
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      Caption         =   "RECEBIMENTO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   435
      Left            =   -15
      TabIndex        =   6
      Top             =   -15
      Width           =   7290
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TROCO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   840
      Left            =   2415
      TabIndex        =   5
      Top             =   2280
      Width           =   2610
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DINHEIRO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   1125
      Left            =   1380
      TabIndex        =   4
      Top             =   480
      Width           =   4695
   End
End
Attribute VB_Name = "troconota"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nValorEmDinheiro As Currency
Public vTotal As String
Public vFormulario As String
Public vTipoDocumento As String

Private Sub Command1_Click()
On Error GoTo eoror
    Text1.SetFocus
    AcionaGavetaDinheiro
    troconota.Enabled = False
    If vFormulario = "Orçamento" Then
       Orcamento.nValorDinheiro = CCur(dinheiro)
       Orcamento.nValorTroco = CCur(dinheirotroco)
       Orcamento.data5.Refresh
       If Orcamento.data5.Recordset.RecordCount = 0 Then
       With Orcamento.data5.Recordset
            With Orcamento.data11.Recordset
                .MoveFirst
                .Find "grupoforma='1.1'"
                nCodigoFormaXX = IIf(IsNull(!ChaveUnica) Or Len(Trim(!ChaveUnica)) <= 0, "1.1", !ChaveUnica)
                cNomeForma = IIf(IsNull(!descricao) Or Len(Trim(!descricao)) <= 0, "1.1", !descricao)
                cLetraForma = IIf(IsNull(!letra) Or Len(Trim(!letra)) <= 0, "A", !letra)
            End With
            .AddNew
            !Codigo = Orcamento.datPrimaryRs.Recordset!Codigo
            !idunico = GerarNovoCodigoTabela(Orcamento.dDaoDinnamus.GetObjetoConexao.ConnectionString, "pagtoorc")
            !CodForma = "1"
            !Forma = "1.1"
            !LOJA = Form1.lojaAtual.Recordset!Codigo
            !GRUPOFORMA = "Avista"
            !letra = cLetraForma
            !datafat = date
            !valor = Orcamento.totalmov
            !controle = 1
            !idforma = nCodigoFormaXX
            !dias = 0
            !destino = "Caixa"
            Orcamento.data5.Recordset.Update
        End With
        With Orcamento.data7.Recordset
            .AddNew
            !Codigo = Orcamento.datPrimaryRs.Recordset!Codigo
            !idunico = GerarNovoCodigoTabela(Orcamento.dDaoDinnamus.GetObjetoConexao.ConnectionString, "parcorc")
            !LOJA = Form1.lojaAtual.Recordset!Codigo
            !parcela = 1
            !Data = date
            !valor = Orcamento.totalmov
            !destino = "Caixa"
            !tipodoc = "Cupom Fiscal"
            !controle = 1
            Orcamento.data7.Recordset.Update
        End With
        End If
    ElseIf vFormulario = "NovaUnificacao" Then
        frmNovaUnificacao.nValorDinheiro = CCur(dinheiro)
        frmNovaUnificacao.nValorTroco = CCur(dinheirotroco)
    End If
    DoEvents
    bCancelouTrocoNota = False
    Unload Me

Exit Sub
eoror:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
    DoEvents
    bCancelouTrocoNota = True
    vTotal = ""
    Unload Me
End Sub

Private Sub dinheiro_GotFocus()
dinheiro.SelStart = 0
dinheiro.SelLength = Len(dinheiro)

End Sub

Private Sub dinheiro_KeyPress(KeyAscii As Integer)
On Error GoTo eoror

If KeyAscii = 13 Then
   SendKeys "{tab}"
End If

Exit Sub
eoror:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdksjdkj
    
    If KeyCode = vbKeyEscape Then
       Command2_Click
    End If

Exit Sub
sdksjdkj:
MsgBox Err.Description
End Sub

Private Sub dinheiro_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdksjdkj
    
    If KeyCode = vbKeyEscape Then
       Command2_Click
    End If

Exit Sub
sdksjdkj:
MsgBox Err.Description
End Sub

Private Sub dinheiro_LostFocus()
On Error GoTo SDJSKJK

If Len(Trim(vTotal)) = 0 Then
    If IsNumeric(dinheiro) Then
       If CCur(dinheiro) >= Abs(CCur(IIf(vFormulario = "Orçamento", Orcamento.totalmov, nValorEmDinheiro))) Then
          dinheirotroco = CCur(dinheiro) - Abs(CCur(IIf(vFormulario = "Orçamento", Orcamento.totalmov, nValorEmDinheiro)))
          Command1.SetFocus
       Else
          MsgBox "O Valor precisa ser igual ou maior que o total da Nota", vbInformation
          dinheiro = Abs(CCur(IIf(vFormulario = "Orçamento", Orcamento.totalmov, nValorEmDinheiro)))
          dinheirotroco = "0"
          dinheiro.SetFocus
          
       End If
    Else
        MsgBox "Valor inválido", vbInformation
        dinheiro = Abs(CCur(IIf(vFormulario = "Orçamento", Orcamento.totalmov, nValorEmDinheiro)))
    End If
Else
    dinheirotroco = CCur(dinheiro) - CCur(vTotal)
    Command1.SetFocus
End If

Exit Sub
SDJSKJK:
MsgBox Err.Description

End Sub

Private Sub dinheirotroco_GotFocus()
        Command1.SetFocus
End Sub

Private Sub dinheirotroco_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdksjdkj
    
    If KeyCode = vbKeyEscape Then
       Command2_Click
    End If

Exit Sub
sdksjdkj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdksjdkj
        
        dinheiro.SetFocus
        dinheiro.SelStart = 0
        dinheiro.SelLength = Len(dinheiro)

Exit Sub
sdksjdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo sdksjdkj

    vTotal = ""
    dinheirotroco = ""
    dinheirotroco = ""
    
Exit Sub
sdksjdkj:
MsgBox Err.Description
Resume Next
End Sub

Sub AcionaGuilhotinaLPT1(cImpressoraNaoFiscal As String)
    On Error GoTo dsjdksjk
    
                    Open GetImpressoraOrcamento For Output As #1
                    If cImpressoraNaoFiscal = "Dataregis" Then
                           Print #1, Chr(27) & Chr(119)
                    End If
                    Print #1, "" ' Salta uma linha
                    Close #1
Exit Sub
dsjdksjk:
MsgBox Err.Description

End Sub


Sub AcionaGavetaLPT1(cImpressoraNaoFiscal As String)
    On Error GoTo dsjdksjk
    
                    Open GetImpressoraOrcamento For Output As #1
                    If cImpressoraNaoFiscal = "Daruma" Then
                        Print #1, Chr(27) & "p" ' Muda o passo p/ 8 LPP
                    ElseIf cImpressoraNaoFiscal = "Bematech" Then
                        Print #1, Chr(27) & Chr(118) & Chr(140)
                    ElseIf cImpressoraNaoFiscal = "Sweda" Then
                        Print #1, Chr(27) & "&01248"
                    ElseIf cImpressoraNaoFiscal = "Dataregis" Then
                           Print #1, Chr(27) & Chr(38) & Chr(48) & Chr(12) & Chr(48)
                    End If
                    Print #1, "" ' Salta uma linha
                    Close #1
Exit Sub
dsjdksjk:
MsgBox Err.Description
Resume Next
End Sub
Sub AcionaGavetaECF(cTipoECF As String)
On Error GoTo fkdjfkd

            If cTipoECF = "Bematech MP20 FII" Or cTipoECF = "Bematech MP20 FI" Then
                RetornoBematech = Bematech_FI_AcionaGaveta()
                vRetorno = VerificaRetornoImpressora("", "", "Abertura de Gaveta", False)
                If vRetorno < 1 Then
                  MsgBox "Não foi possivel ABRIR a gaveta de dinheiro. Favor verificar a impressora."
                End If
            ElseIf cTipoECF = "Daruma" Then
                If VerSeAImpressoraEstaLigada() Then
                   nRet = Daruma_FI_AbrePortaSerial()
                Else
                   MsgBox "Impressora fiscal não responde", vbInformation, "DinnamuS"
                End If
                iRetorno = Daruma_FI_AcionaGaveta()
                i1Retorno = Daruma_FI_FechaPortaSerial()
            ElseIf cTipoECF = "SWEDA MFD STxxxx" Then
                     ECF_AcionaGaveta
            ElseIf cTipoECF = "Corisco" Then
            
            End If
            
Exit Sub
fkdjfkd:
MsgBox Err.Description
Resume Next
End Sub

Public Sub AcionaGavetaDinheiro()
On Error GoTo dfdkjkd
        AdoCaixas.RecordSource = "SELECT * FROM caixas WHERE codigo = " & cCodCaixa & "AND Loja=" & RetornaCodigoLojaMatriz & " AND isnull(Status,'A')='A' and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
        AdoCaixas.Refresh
        
        With AdoCaixas.Recordset
            If .RecordCount > 0 Then
                If IsNull(!gaveta) Then Exit Sub
                If !gaveta Then
                    If vTipoDocumento = "Orçamento" Then
                        AcionaGavetaLPT1 !ImpressoraNaoFiscal
                    ElseIf vTipoDocumento = "Venda" Then
                        AcionaGavetaECF vECF
                    End If
                End If
            End If
        End With
        
Exit Sub
dfdkjkd:
MsgBox Err.Description
Resume Next
 
End Sub

