VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form PagamentoRec 
   BackColor       =   &H00404040&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagamentos"
   ClientHeight    =   4920
   ClientLeft      =   4680
   ClientTop       =   435
   ClientWidth     =   7275
   Icon            =   "PagamentoRec.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   7275
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   4560
      Picture         =   "PagamentoRec.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   4005
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Confirma "
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1440
      Picture         =   "PagamentoRec.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   4005
      Width           =   1095
   End
   Begin VB.Frame dfdd 
      BackColor       =   &H00404040&
      Caption         =   "Pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   1170
      Left            =   3315
      TabIndex        =   17
      Top             =   990
      Width           =   3765
      Begin MSMask.MaskEdBox valorpago 
         Height          =   300
         Left            =   1515
         TabIndex        =   18
         Top             =   450
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   12648447
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Pago"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   210
         TabIndex        =   19
         Top             =   465
         Width           =   1305
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00404040&
      Caption         =   "Pagamento Em Dia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   1170
      Left            =   135
      TabIndex        =   14
      Top             =   990
      Width           =   3090
      Begin MSMask.MaskEdBox valorsemjuros 
         Height          =   300
         Left            =   1530
         TabIndex        =   15
         Top             =   465
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   12648447
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Sem Juros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   285
         Left            =   60
         TabIndex        =   16
         Top             =   480
         Width           =   1455
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00404040&
      Caption         =   "Pagamento em Atraso"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   1290
      Left            =   135
      TabIndex        =   9
      Top             =   2430
      Width           =   3120
      Begin MSMask.MaskEdBox juros 
         Height          =   300
         Left            =   1515
         TabIndex        =   10
         Top             =   585
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox valorcomjuros 
         Height          =   300
         Left            =   60
         TabIndex        =   11
         Top             =   585
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Juros de Atraso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   285
         Left            =   1560
         TabIndex        =   13
         Top             =   390
         Width           =   1425
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Com Juros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   285
         Left            =   45
         TabIndex        =   12
         Top             =   390
         Width           =   1470
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00404040&
      Caption         =   "Em Caso de Amortização"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   1305
      Left            =   3315
      TabIndex        =   4
      Top             =   2415
      Width           =   3780
      Begin MSMask.MaskEdBox saldorestante 
         Height          =   300
         Left            =   105
         TabIndex        =   5
         Top             =   615
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   12648447
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox datapgrestante 
         Height          =   300
         Left            =   1560
         TabIndex        =   6
         Top             =   615
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   12648447
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Saldo Restante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   105
         TabIndex        =   8
         Top             =   405
         Width           =   1320
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data do Pagto Restante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   1545
         TabIndex        =   7
         Top             =   405
         Width           =   2085
      End
   End
   Begin MSMask.MaskEdBox datapagamento 
      Height          =   300
      Left            =   1920
      TabIndex        =   1
      Top             =   315
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   529
      _Version        =   393216
      BackColor       =   12648447
      ForeColor       =   0
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox situacaotitulo 
      Height          =   300
      Left            =   5100
      TabIndex        =   3
      Top             =   315
      Width           =   1875
      _ExtentX        =   3307
      _ExtentY        =   529
      _Version        =   393216
      BackColor       =   -2147483639
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   330
      Left            =   5040
      Top             =   1680
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin VB.Label Label9 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   120
      TabIndex        =   21
      Top             =   3960
      Width           =   6975
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Situação do Titulo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   3360
      TabIndex        =   2
      Top             =   368
      Width           =   1605
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data do Pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   135
      TabIndex        =   0
      Top             =   368
      Width           =   1695
   End
End
Attribute VB_Name = "PagamentoRec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cCodLancCAixa As String
Public Processo_Concluido As Boolean

Private Sub cmdClose_Click()
            Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub Command1_Click()
On Error GoTo errocommand1

Dim cSequencia As String
Dim vAmortizacao As Boolean
              
              
    If CCur(valorpago) < (CCur(valorsemjuros) + CCur(juros)) Then
        If Len(Trim(datapgrestante.Text)) > 0 And IsNumeric(saldorestante.Text) And Val(saldorestante.Text) > 0 Then
            If MsgBox("Confirma AMORTIZAÇÃO DO TÍTULO", vbYesNo, "Contas a Receber") = vbYes Then
                vAmortizacao = True
                nRet = 6
            Else
                saldorestante.SetFocus
                saldorestante.SelLength = Len(saldorestante.Text)
                Exit Sub
            End If
        Else
            nRet = MsgBox("O valor informado é MENOR do que o valor da parcela." & vbCrLf & "Você desejar << AMORTIZAR >> a conta ?", vbYesNoCancel, "Condições de Baixa")
            If nRet = vbYes Then
                saldorestante.Text = (CCur(valorsemjuros) + CCur(juros)) - CCur(valorpago)
                saldorestante.SetFocus
                saldorestante.SelLength = Len(saldorestante.Text)
                Exit Sub
            ElseIf nRet = vbNo Then
                nRet = 6
            ElseIf nRet = vbCancel Then
                Command1.SetFocus
                Exit Sub
            End If
        End If
    Else
        nRet = MsgBox("Confirma O VALOR DO PAGAMENTO ?", vbYesNo, "Contas a Receber")
    End If
    If nRet = 6 Then
        FormasPG.vCodigoControle = doc
        FormasPG.vValorPG = valorpago
        FormasPG.vDataPG = datapagamento
        FormasPG.vCodCliente = codigocli.Text
        FormasPG.vNomeCliente = DataCombo1.Text
        FormasPG.vFormulario = Me.Name
        FormasPG.Show 1
        If Processo_Concluido = False Then
            Command1.SetFocus
            Exit Sub
        End If
        
        With ConsAreceber.tabela.Recordset
            .AddNew
            ConsAreceber.tabela.Recordset!codigo = Val(ctareceber.txtFields(3))
            ConsAreceber.tabela.Recordset!titulo = ctareceber.txtFields(0)
            ConsAreceber.tabela.Recordset!digito = ctareceber.txtFields(1)
            ConsAreceber.tabela.Recordset!datapagamento = datapagamento
            ConsAreceber.tabela.Recordset!valorpago = valorpago
            ConsAreceber.tabela.Recordset!valorjuros = juros
            ConsAreceber.tabela.Recordset!valorcomjuros = valorcomjuros
            ConsAreceber.tabela.Recordset!valorsemjuros = valorsemjuros
            ConsAreceber.tabela.Recordset!codigocaixa = cCodLancCAixa
            ConsAreceber.tabela.Recordset.Update
        End With
        
        With ctareceber.datPrimaryrs.Recordset
            If vAmortizacao = False Then
                !situacao = "Q"
                !valorrestante = 0
                !dataresto = datapagamento
                .Update
            ElseIf vAmortizacao = True Then
                !situacao = "A"
                !valorrestante = saldorestante
                !dataresto = datapgrestante
                .Update
            End If
        End With
                  
        Unload Me
    End If

Exit Sub
errocommand1:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub Data9_Validate(Action As Integer, Save As Integer)

End Sub

Private Sub datapagamento_GotFocus()
            datapagamento = Date
            datapagamento.Mask = "99/99/99"
            datapagamento.SelLength = 8
End Sub

Private Sub datapagamento_KeyPress(KeyAscii As Integer)
On Error GoTo errodatapagamento
            If KeyAscii = 13 Then
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = ctareceber.datPrimaryrs.Recordset!valorrestante
               dVencimento = ctareceber.MaskEdBox1(1)
               nValorJurosAtraso = 0
                
               If Len(Trim(ctareceber.MaskEdBox1(3))) > 0 Then
                  nJuros = ctareceber.MaskEdBox1(3)
               Else
                  nJuros = 0
               End If
               
               If Len(Trim(ctareceber.MaskEdBox1(4))) > 0 Then
                  nTipoJuros = ctareceber.MaskEdBox1(4)
               Else
                  nTipoJuros = 1
               End If
               
               If Len(Trim(ctareceber.MaskEdBox1(5))) > 0 Then
                  nIncidencia = ctareceber.MaskEdBox1(5)
               Else
                  nIncidencia = 1
               End If
               If ctareceber.datPrimaryrs.Recordset!situacao = "A" Then
                  dVencimento = ctareceber.datPrimaryrs.Recordset!dataresto
               End If
               
               nDiasAtraso = DateDiff("d", dVencimento, datapagamento)
               
               If nDiasAtraso > 0 Then
                
                  situacaotitulo = "Atraso de " & nDiasAtraso & " Dia(s)"
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = (((nValorDoc * nJuros) / 100) / 30) * nDiasAtraso
                     
                  End If
                  valorsemjuros = nValorDoc
                  valorcomjuros = nValorDoc + nValorJuros
                  juros = nValorJuros
                  valorpago = valorcomjuros
                  juros.Visible = True
                  valorcomjuros.Visible = True
                  juros.SetFocus
                  juros.SelLength = Len(juros)
                  
               Else
                  situacaotitulo = "Titulo não Venceu"
                  valorsemjuros = nValorDoc
                  juros = 0
                  valorcomjuros = 0
                  valorpago = nValorDoc
                  valorpago.SelLength = Len(valorpago)
                  valorpago.SetFocus
               End If
            End If
            Exit Sub
            
errodatapagamento:
            MsgBox Err.Description
End Sub

Private Sub datapagamento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub datapagamento_LostFocus()
datapagamento.Mask = ""
End Sub

Private Sub datapgrestante_GotFocus()
            datapgrestante.Mask = "99/99/99"
            datapgrestante.SelLength = Len(datapgrestante)
End Sub

Private Sub datapgrestante_KeyPress(KeyAscii As Integer)
On Error GoTo dtapgrestante
    
    If KeyAscii = 13 Then
        If Not IsDate(datapgrestante) Then
           MsgBox "É Necessário digitar um Data valida", vbInformation
           Exit Sub
        Else
            Command1.SetFocus
            Command1_Click
        End If
    End If

Exit Sub
dtapgrestante:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datapgrestante_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub datapgrestante_LostFocus()
datapgrestante.Mask = ""
End Sub

Private Sub Form_Activate()
            datapagamento.SetFocus
End Sub

 
Private Sub juros_GotFocus()
        If Len(Trim(juros)) = 0 Then
            juros = 0
         End If
End Sub

Private Sub juros_KeyPress(KeyAscii As Integer)
On Error GoTo ERROJUROS
            If KeyAscii = 13 Then
               valorpago = CCur(valorsemjuros) + CCur(juros)
               valorpago.SetFocus
               valorpago.SelLength = Len(valorpago)
            End If
            Exit Sub
ERROJUROS:

            MsgBox Err.Description
End Sub

Private Sub juros_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub Label9_Click()

End Sub

Private Sub saldorestante_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               datapgrestante.SetFocus
            End If
End Sub

Private Sub saldorestante_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub valorcomjuros_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub valorpago_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               
                  Command1.SetFocus
                  Command1_Click
                
            End If
End Sub

Private Sub valorpago_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

