VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form LucratividadeCondRec 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lucratividade por Condição de Recebimento"
   ClientHeight    =   2625
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5415
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "LucratividadeRecebimento.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   5415
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   3000
      Picture         =   "LucratividadeRecebimento.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   1060
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   1200
      Picture         =   "LucratividadeRecebimento.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1680
      Width           =   1060
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período"
      Height          =   670
      Left            =   780
      TabIndex        =   4
      Top             =   315
      Width           =   3735
      Begin MSMask.MaskEdBox datai 
         Height          =   300
         Left            =   555
         TabIndex        =   0
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   300
         Left            =   2295
         TabIndex        =   1
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   6
         Top             =   293
         Width           =   315
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Até:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   1860
         TabIndex        =   5
         Top             =   293
         Width           =   360
      End
   End
   Begin MSAdodcLib.Adodc parametros 
      Height          =   330
      Left            =   3345
      Top             =   1950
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from parRelatorios"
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
   Begin Crystal.CrystalReport visao 
      Left            =   3555
      Top             =   1950
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "LucroPorCondicaoDeRecebimento.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   5175
   End
End
Attribute VB_Name = "LucratividadeCondRec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cNomeRel As String




Private Sub Command1_Click()
On Error GoTo dfkjgfkj

parametros.Refresh
  With parametros.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
                    .Delete
                    .MoveNext
          Wend
        End If
       .AddNew
       !codigo = Form1.lojaAtual.Recordset!codigo
       If IsDate(datai) Then
         !dataf = dataf
         !datai = datai
       End If
    
       .Update
        
  End With



 
   ret = visao.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
     
      
   visao.SelectionFormula = "{WV_LUCRATIVIDADE_CUSTO_VENDA_OS.DATA}>=#" & Format(datai, "mm/dd/yy") & "# and {WV_LUCRATIVIDADE_CUSTO_VENDA_OS.DATA}<=#" & Format(dataf, "mm/dd/yy") & "# and {WV_LUCRATIVIDADE_CUSTO_VENDA_OS.loja}=" & Form1.lojaAtual.Recordset!codigo
    visao.ReportFileName = cNomeRel
    visao.WindowShowPrintSetupBtn = True
    visao.WindowState = crptMaximized
    visao.Action = 1
    visao.RetrieveDataFiles
     

     Exit Sub
dfkjgfkj:
    MsgBox Err.Description
    Resume Next
End Sub


Private Sub Command2_Click()
Unload Me
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dataf.SetFocus
    End If
End Sub

Private Sub Form_Activate()
On Error GoTo djkdfkj

    nRet = VerificaAcesso("RelCurvaABC")
                If nRet = 0 Then
                    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                    Unload Me
                    Exit Sub
                End If
 
Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
cRefaz = "S"
End Sub


Private Sub Text1_GotFocus()
Text1.SelStart = 0
Text1.SelLength = Len(Text1)
End Sub


