VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Reprocessar 
   Caption         =   "Reprocessar Estoque"
   ClientHeight    =   2250
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4650
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2250
   ScaleWidth      =   4650
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox codigosinventario 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   3180
      TabIndex        =   7
      Text            =   "7|8"
      Top             =   510
      Width           =   1080
   End
   Begin MSMask.MaskEdBox data1 
      Height          =   315
      Left            =   555
      TabIndex        =   0
      Top             =   60
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSComctlLib.ProgressBar progresso 
      Height          =   450
      Left            =   120
      TabIndex        =   3
      Top             =   975
      Width           =   4380
      _ExtentX        =   7726
      _ExtentY        =   794
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Iniciar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   1590
      TabIndex        =   2
      Top             =   1575
      Width           =   1620
   End
   Begin MSAdodcLib.Adodc movimento 
      Height          =   330
      Left            =   1725
      Top             =   1650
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select *  from cadproduto where 1>1"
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
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   1860
      Top             =   1620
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select *  from cadproduto where 1>1"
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
   Begin MSMask.MaskEdBox data2 
      Height          =   315
      Left            =   2445
      TabIndex        =   1
      Top             =   30
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      Caption         =   "Codigos de Movimentação do Inventario"
      Height          =   330
      Left            =   225
      TabIndex        =   6
      Top             =   540
      Width           =   3735
   End
   Begin VB.Label Label2 
      Caption         =   "A :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   2160
      TabIndex        =   5
      Top             =   75
      Width           =   1230
   End
   Begin VB.Label Label1 
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   225
      TabIndex        =   4
      Top             =   105
      Width           =   1230
   End
End
Attribute VB_Name = "Reprocessar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()

On Error GoTo sdkfjdkfj
If MsgBox("Confirma o inicio do Re-processamento.  Favor fazer backup ANTES de iniciar este procedimento.", vbInformation + vbYesNo) = vbNo Then
    Exit Sub
End If

grade.RecordSource = "select itensgradeproduto.chaveunica, itensgradeproduto.estoqueinicial from itensgradeproduto"
grade.Refresh
Me.Enabled = False
aCodigoI = Split(codigosinventario, "|")

With grade.Recordset
     If .RecordCount > 0 Then
        .MoveLast
        progresso.Max = .RecordCount
        .MoveFirst
        While Not .EOF
                  movimento.RecordSource = " SELECT     ItensMovEstoque.codprod, DadosMoviEstoque.tipomov, SUM(ItensMovEstoque.quantidade) AS saldo " & _
                                           " FROM         DadosMoviEstoque INNER JOIN " & _
                                           " ItensMovEstoque ON DadosMoviEstoque.codigo = ItensMovEstoque.codigo " & _
                                           " where DadosMoviEstoque.data >='" & Format(data1, "mm/dd/yy") & "' and DadosMoviEstoque.data <='" & Format(data2, "mm/dd/yy") & "' and DadosMoviEstoque.feito='S' and DadosMoviEstoque.codmov<>'" & aCodigoI(0) & "' and DadosMoviEstoque.codmov<>'" & aCodigoI(1) & "' and ItensMovEstoque.codprod=" & grade.Recordset!CHAVEUNICA & _
                                           " GROUP BY ItensMovEstoque.codprod, DadosMoviEstoque.tipomov " & _
                                           " ORDER BY ItensMovEstoque.codprod "
                  movimento.Refresh
                  With movimento.Recordset
                       If .RecordCount > 0 Then
                          .MoveFirst
                          nQtEntrada = 0
                          nQtSaida = 0
                          While Not .EOF
                                    If !TipoMov = "E" Then
                                       nQtEntrada = !saldo
                                    ElseIf !TipoMov = "S" Then
                                           nQtSaida = !saldo
                                    End If
                                    .MoveNext
                          Wend
     
                          nSaldoMovimentacao = 0
                          If nQtEntrada > 0 Or nQtSaida > 0 Then
                             grade.Recordset!estoqueinicial = grade.Recordset!estoqueinicial + nQtEntrada - nQtSaida
                             grade.Recordset.Update
                          End If
                       End If
                  End With
 
                  progresso.Value = progresso.Value + 1
                 .MoveNext
        Wend
        Me.Enabled = True
        MsgBox "Reprocessamento Concluido"
    End If
End With

Exit Sub
sdkfjdkfj:
MsgBox Err.Description
Resume Next

End Sub

 
