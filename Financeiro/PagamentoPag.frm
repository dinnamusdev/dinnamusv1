VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form PagamentoPag 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pagamentos"
   ClientHeight    =   4995
   ClientLeft      =   4680
   ClientTop       =   4035
   ClientWidth     =   7065
   Icon            =   "PagamentoPag.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   7065
   Begin VB.Frame Frame5 
      BackColor       =   &H00000000&
      Caption         =   "Observações"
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
      Height          =   1350
      Left            =   3210
      TabIndex        =   27
      Top             =   495
      Width           =   3750
      Begin VB.TextBox txtObs 
         Height          =   960
         Left            =   105
         MultiLine       =   -1  'True
         TabIndex        =   28
         Top             =   240
         Width           =   3495
      End
   End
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
      Left            =   4530
      Picture         =   "PagamentoPag.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   4065
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Confirma "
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
      Left            =   1410
      Picture         =   "PagamentoPag.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   4065
      Width           =   1095
   End
   Begin VB.Frame dfdd 
      BackColor       =   &H00000000&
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
      Height          =   825
      Left            =   3225
      TabIndex        =   20
      Top             =   2985
      Width           =   3750
      Begin MSMask.MaskEdBox valorpago 
         Height          =   300
         Left            =   1515
         TabIndex        =   5
         Top             =   390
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
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   375
         TabIndex        =   21
         Top             =   405
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00000000&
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
      Left            =   60
      TabIndex        =   17
      Top             =   495
      Width           =   3090
      Begin MSMask.MaskEdBox valorsemjuros 
         Height          =   300
         Left            =   1500
         TabIndex        =   18
         Top             =   270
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
      Begin MSMask.MaskEdBox mskDesconto 
         Height          =   300
         Left            =   1515
         TabIndex        =   2
         Top             =   690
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
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor do Desc"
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
         TabIndex        =   29
         Top             =   705
         Width           =   1230
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   105
         TabIndex        =   19
         Top             =   300
         Width           =   1380
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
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
      Height          =   2070
      Left            =   75
      TabIndex        =   13
      Top             =   1785
      Width           =   3120
      Begin MSMask.MaskEdBox juros 
         Height          =   300
         Left            =   120
         TabIndex        =   3
         Top             =   540
         Width           =   1320
         _ExtentX        =   2328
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
         Left            =   825
         TabIndex        =   14
         Top             =   1470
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
      Begin MSMask.MaskEdBox multa 
         Height          =   300
         Left            =   1680
         TabIndex        =   4
         Top             =   555
         Width           =   1320
         _ExtentX        =   2328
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
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Multa de Atraso"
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
         Left            =   1680
         TabIndex        =   30
         Top             =   345
         Width           =   1365
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   120
         TabIndex        =   16
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Com Juros e/ou Multa"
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
         Left            =   360
         TabIndex        =   15
         Top             =   1230
         Width           =   2370
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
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
      Height          =   1020
      Left            =   3225
      TabIndex        =   8
      Top             =   1890
      Width           =   3750
      Begin MSMask.MaskEdBox saldorestante 
         Height          =   300
         Left            =   120
         TabIndex        =   9
         Top             =   615
         Width           =   1335
         _ExtentX        =   2355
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
         TabIndex        =   10
         Top             =   615
         Width           =   2055
         _ExtentX        =   3625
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
         Left            =   120
         TabIndex        =   12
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
         TabIndex        =   11
         Top             =   405
         Width           =   2085
      End
   End
   Begin MSMask.MaskEdBox datapagamento 
      Height          =   300
      Left            =   1890
      TabIndex        =   1
      Top             =   150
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
      Left            =   5070
      TabIndex        =   7
      Top             =   150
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   330
      Left            =   90
      Top             =   1005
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
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin VB.TextBox faz 
      Height          =   285
      Left            =   570
      TabIndex        =   23
      Text            =   "S"
      Top             =   1005
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox seqcheque 
      Height          =   285
      Left            =   90
      TabIndex        =   24
      Top             =   1005
      Visible         =   0   'False
      Width           =   375
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   330
      Left            =   4935
      Top             =   1815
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
      Left            =   90
      TabIndex        =   25
      Top             =   4020
      Width           =   6885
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
      Left            =   3330
      TabIndex        =   6
      Top             =   210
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
      Left            =   105
      TabIndex        =   0
      Top             =   210
      Width           =   1695
   End
End
Attribute VB_Name = "PagamentoPag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Adodc1_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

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
              If CCur(valorpago) >= CCur(valorsemjuros) + CCur(juros) Then
               nRet = MsgBox("Confirma O VALOR DO PAGAMENTO ?", vbYesNo, "Contas a Receber")
               If nRet = 6 Then

               
               data5.Refresh
                'With data5.Recordset ' Registro no Caixa
                
                ' nRet = MsgBox("Pagamento será feito em Dinheiro ?", vbYesNo)
                ' If nRet = vbYes Then
                '    aPagar.datPrimaryRs.Recordset.Update
                '    .AddNew
                '    '!Codigo = cCodLancCAixa
                '    !descricao = "Pagamento-Doc.º " & Trim(aPagar.dbcombo1) & " " & aPagar.txtFields(0) & "-" & aPagar.txtFields(1)
                '    !tipo = "Saída"
                '    !Data = datapagamento
                '    !conta = "1.1"
                '    !inicio = "P"
                '    !Loja = Form1.lojaAtual.Recordset!codigo
                '    !VALOR = valorpago
                '    data5.Recordset.Update
                '    cCodLancCAixa = !codigo
                '    cTipoDoc = "Dinheiro"
                '  Else
                '     CadchequesEmi.refaz = aPagar.datPrimaryRs.Recordset!codigo
                '     CadchequesEmi.Show 1
                '     cTipoDoc = "Cheque"
                '     cheques.RecordSource = "SELECT * FROM CHEQUE_EMI WHERE NUMERO='" & aPagar.txtFields(0) & "'"
                '     cheques.Refresh
                '     cCodLancCAixa = ""
                '     With cheques.Recordset
                '          If .RecordCount > 0 Then
                '              .MoveFirst
                '              cCodLancCAixa = !chaveid
                '          End If
                '     End With
                     
                  'End If
                  
                 'End With
                 
                  With ConsAPagar.tabela.Recordset
                      .AddNew
                      ConsAPagar.tabela.Recordset!chaveunica = GerarNovoCodigoTabela(ConsAPagar.tabela.ConnectionString, "baixapag")
                      ConsAPagar.tabela.Recordset!codigo = Val(aPagar.txtfields(3))
                      ConsAPagar.tabela.Recordset!titulo = aPagar.txtfields(0)
                      ConsAPagar.tabela.Recordset!digito = aPagar.txtfields(1)
                      ConsAPagar.tabela.Recordset!datapagamento = datapagamento
                      ConsAPagar.tabela.Recordset!valorpago = valorpago
                      ConsAPagar.tabela.Recordset!valorjuros = juros
                      ConsAPagar.tabela.Recordset!multa = IIf(Not IsNumeric(multa), "0", multa)
                      ConsAPagar.tabela.Recordset!valorcomjuros = valorcomjuros
                      ConsAPagar.tabela.Recordset!valorsemjuros = valorsemjuros
                      ConsAPagar.tabela.Recordset!CodigoCaixa = cCodLancCAixa
                      ConsAPagar.tabela.Recordset!tipopag = cTipoDoc
                      ConsAPagar.tabela.Recordset!Desconto = CCur(IIf(Not IsNumeric(mskDesconto), 0, mskDesconto))
                      ConsAPagar.tabela.Recordset!obs = txtObs
                      
                      ConsAPagar.tabela.Recordset.Update
                      
                  End With
                  With aPagar.datPrimaryRs.Recordset
                       
                       !situacao = "Q"
                       !ValorRestante = 0
                       !dataresto = datapagamento
                       
                       
                       aPagar.datPrimaryRs.Recordset.Update
                  End With
                  
                  Unload Me
               End If
               
               Else
                   nRet2 = MsgBox("Confirma a A BAIXA TOTAL DO TÍTULO?", vbYesNo, "Contas a Receber")
                   If nRet2 = 6 Then ' Quitação da Divida
                                         
              
                      With ConsAPagar.tabela.Recordset
                      .AddNew
                      ConsAPagar.tabela.Recordset!chaveunica = GerarNovoCodigoTabela(ConsAPagar.tabela.ConnectionString, "baixapag")
                      ConsAPagar.tabela.Recordset!codigo = Val(aPagar.txtfields(3))
                      ConsAPagar.tabela.Recordset!titulo = aPagar.txtfields(0)
                      ConsAPagar.tabela.Recordset!digito = aPagar.txtfields(1)
                      ConsAPagar.tabela.Recordset!datapagamento = datapagamento
                      ConsAPagar.tabela.Recordset!valorpago = valorpago
                      ConsAPagar.tabela.Recordset!valorjuros = juros
                      ConsAPagar.tabela.Recordset!valorcomjuros = valorcomjuros
                      ConsAPagar.tabela.Recordset!valorsemjuros = valorsemjuros
                      ConsAPagar.tabela.Recordset!CodigoCaixa = cCodLancCAixa
                      ConsAPagar.tabela.Recordset!tipopag = cTipoDoc
                      ConsAPagar.tabela.Recordset!Desconto = CCur(IIf(Not IsNumeric(mskDesconto), 0, mskDesconto))
                      ConsAPagar.tabela.Recordset!obs = txtObs
                      ConsAPagar.tabela.Recordset.Update
                      
                  End With
                  With aPagar.datPrimaryRs.Recordset
                     
                       !situacao = "Q"
                       !ValorRestante = 0
                       !dataresto = datapagamento
                       
                       aPagar.datPrimaryRs.Recordset.Update
                  End With
                  
                  Unload Me
                   Else ' Amortização
                        saldorestante.SetFocus
                        saldorestante.SelLength = Len(datapgrestante)
                        saldorestante = CCur(valorsemjuros) + CCur(juros) - CCur(valorpago)
                        
                   End If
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

Private Sub datapagamento_KeyPress(KeyAscii As Integer)
On Error GoTo errodatapagamento
            If KeyAscii = 13 Then
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = aPagar.datPrimaryRs.Recordset!ValorRestante
               dVencimento = aPagar.MaskEdBox1(1)
               nValorJurosAtraso = 0
                
               If Len(Trim(aPagar.MaskEdBox1(3))) > 0 Then
                  nJuros = aPagar.MaskEdBox1(3)
               Else
                  nJuros = 0
               End If
               
               If Len(Trim(aPagar.MaskEdBox1(4))) > 0 Then
                  nTipoJuros = aPagar.MaskEdBox1(4)
               Else
                  nTipoJuros = 1
               End If
               
               If Len(Trim(aPagar.MaskEdBox1(5))) > 0 Then
                  nIncidencia = aPagar.MaskEdBox1(5)
               Else
                  nIncidencia = 1
               End If
               If aPagar.datPrimaryRs.Recordset!situacao = "A" Then
                  dVencimento = aPagar.datPrimaryRs.Recordset!dataresto
               End If
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, datapagamento)
               Else
                  nDiasAtraso = DateDiff("m", dVencimento, datapagamento)
               End If
               If nDiasAtraso > 0 Then
                
                  situacaotitulo = "Atraso de " & nDiasAtraso & IIf(nIncidencia = 1, " Dia(s)", " Mês(es)")
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = ((nValorDoc * nJuros) / 100) * nDiasAtraso
                     
                  End If
                  
                  Dim nMulta As Currency
                  Dim TipoMulta As String
                  TipoMulta = IIf(IsNull(aPagar.datPrimaryRs.Recordset.Fields("emiterecibo").Value), "%", aPagar.datPrimaryRs.Recordset.Fields("emiterecibo").Value)
                  nPercMulta = IIf(IsNull(aPagar.datPrimaryRs.Recordset.Fields("multa").Value), 0, aPagar.datPrimaryRs.Recordset.Fields("multa").Value)
                  If TipoMulta = "%" Then
                      nMulta = Round(nValorDoc * (nPercMulta / 100), 2)
                  Else
                      nMulta = nPercMulta
                  End If
                  multa = nMulta
                  valorsemjuros = nValorDoc
                  valorcomjuros = nValorDoc + nValorJuros + nMulta
                  juros = nValorJuros
                  valorpago = valorcomjuros
                  juros.Visible = True
                  valorcomjuros.Visible = True
                  juros.SetFocus
                  juros.SelLength = Len(juros)
                  mskDesconto.Enabled = False
                  
                   
                  
               Else
                  situacaotitulo = "Titulo não Venceu"
                  mskDesconto.Enabled = True
                  valorsemjuros = nValorDoc
                  juros = 0
                  valorcomjuros = 0
                  valorpago = nValorDoc
                  mskDesconto = 0
                  mskDesconto.SetFocus
                  mskDesconto.SelLength = Len(mskDesconto)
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
                 End If
                  nRet = MsgBox("Confirma AMORTIZAÇÃO DO TÍTULO", vbYesNo, "Contas a Receber")
                  If nRet = 6 Then
                  With ConsAPagar.tabela.Recordset
                      .AddNew
                      ConsAPagar.tabela.Recordset!chaveunica = GerarNovoCodigoTabela(ConsAPagar.tabela.ConnectionString, "baixapag")
                      ConsAPagar.tabela.Recordset!codigo = Val(aPagar.txtfields(3))
                      ConsAPagar.tabela.Recordset!titulo = aPagar.txtfields(0)
                      ConsAPagar.tabela.Recordset!digito = aPagar.txtfields(1)
                      ConsAPagar.tabela.Recordset!datapagamento = datapagamento
                      ConsAPagar.tabela.Recordset!valorpago = valorpago
                      ConsAPagar.tabela.Recordset!valorjuros = juros
                      ConsAPagar.tabela.Recordset!valorcomjuros = valorcomjuros
                      ConsAPagar.tabela.Recordset!valorsemjuros = valorsemjuros
                      ConsAPagar.tabela.Recordset!tipopag = cTipoDoc
                      ConsAPagar.tabela.Recordset!CodigoCaixa = cCodLancCAixa
                      ConsAPagar.tabela.Recordset!Desconto = CCur(IIf(Not IsNumeric(mskDesconto), 0, mskDesconto))
                      ConsAPagar.tabela.Recordset!obs = txtObs
                      ConsAPagar.tabela.Recordset.Update
                      
                  End With
                  With aPagar.datPrimaryRs.Recordset
                       
                       !situacao = "A"
                       !ValorRestante = saldorestante
                       !dataresto = datapgrestante
                       aPagar.datPrimaryRs.Recordset.Update
                  End With
                   
     
                  Unload Me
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
            If FAZ = "S" Then
            datapagamento = Date
            datapagamento.Mask = "99/99/99"
            datapagamento.SelLength = 8
            datapagamento.SetFocus
            Else
               FAZ = "S"
            End If
End Sub

 
Private Sub Frame4_DragDrop(Source As Control, X As Single, y As Single)

End Sub

Private Sub juros_GotFocus()
        If Len(Trim(juros)) = 0 Then
            juros = 0
         End If
End Sub

Private Sub juros_KeyPress(KeyAscii As Integer)
On Error GoTo ERROJUROS
            If KeyAscii = 13 Then
               valorpago = CCur(valorsemjuros) + CCur(juros) + CCur(multa)
               valorcomjuros = valorpago
               multa.SetFocus
               '' valorpago.SelLength = Len(valorpago)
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

Private Sub mskDesconto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtObs.SetFocus
End Sub

Private Sub mskDesconto_LostFocus()
On Error GoTo skfjskdj

If Not IsNumeric(mskDesconto) Then
   MsgBox "Informe um valor valido !!!!", vbInformation
   Exit Sub
End If

valorpago = CCur(valorsemjuros) - CCur(mskDesconto)


Exit Sub
skfjskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub multa_KeyPress(KeyAscii As Integer)
On Error GoTo ERROJUROS
            If KeyAscii = 13 Then
               valorpago = CCur(valorsemjuros) + CCur(juros) + CCur(multa)
               valorcomjuros = valorpago
               txtObs.SetFocus
               '' valorpago.SelLength = Len(valorpago)
            End If
            Exit Sub
ERROJUROS:

            MsgBox Err.Description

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

Private Sub txtObs_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   
   valorpago.SetFocus
   valorpago.SelLength = Len(valorpago)
   
End If
End Sub

Private Sub valorcomjuros_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub valorpago_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               
                  command1.SetFocus
                  Command1_Click
                
            End If
End Sub

Private Sub valorpago_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

