VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpRelCaixa 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Caixa"
   ClientHeight    =   3210
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   Icon            =   "ImpRelCaixa.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3210
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox codconta 
      Height          =   285
      Left            =   4005
      TabIndex        =   11
      Top             =   1425
      Visible         =   0   'False
      Width           =   585
   End
   Begin MSDataListLib.DataCombo ContaSelecionada 
      Bindings        =   "ImpRelCaixa.frx":1CFA
      Height          =   315
      Left            =   945
      TabIndex        =   10
      Top             =   825
      Width           =   3120
      _ExtentX        =   5503
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Fechar"
      Height          =   540
      Left            =   2655
      TabIndex        =   8
      Top             =   2505
      Width           =   1545
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Imprime"
      Height          =   540
      Left            =   495
      TabIndex        =   7
      Top             =   2520
      Width           =   1545
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Destino"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   975
      TabIndex        =   4
      Top             =   1440
      Width           =   2445
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Impressora"
         Height          =   270
         Left            =   1005
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Tela"
         Height          =   270
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   600
      TabIndex        =   1
      Top             =   255
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   2550
      TabIndex        =   2
      Top             =   270
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   435
      Left            =   2925
      Top             =   2550
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   767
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   1035
      Top             =   2640
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "Caixa.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc contas 
      Height          =   330
      Left            =   690
      Top             =   2700
      Visible         =   0   'False
      Width           =   1275
      _ExtentX        =   2249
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
      RecordSource    =   "select * from planodecontas where codigo=null"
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
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Contas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   210
      TabIndex        =   9
      Top             =   855
      Width           =   600
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "Até"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   1980
      TabIndex        =   3
      Top             =   315
      Width           =   285
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   240
      TabIndex        =   0
      Top             =   315
      Width           =   225
   End
End
Attribute VB_Name = "ImpRelCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If
End Sub

Private Sub Command1_Click()
             Data1.Refresh
            With Data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                    .Delete
                    .MoveNext
               Wend
               .AddNew
               
               !datai = MaskEdBox1
               !dataf = MaskEdBox2
               !Codigo = Form1.lojaAtual.Recordset!Codigo
               .Update
            End If
            
            End With
            CrystalReport1.Reset
            ret = CrystalReport1.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            CrystalReport1.WindowState = crptMaximized
    
            CrystalReport1.ReportFileName = "caixa.rpt"
            
            
            CrystalReport1.SelectionFormula = "{caixa.data}>=#" & Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1) & "# and {caixa.data}<=#" & Month(MaskEdBox2) & "/" & Day(MaskEdBox2) & "/" & Year(MaskEdBox2) & "# and {caixa.conta}" & IIf(Trim(ContaSelecionada) = "TODAS", "<>''", "='" & Trim(codconta) & "'")
            CrystalReport1.WindowShowPrintSetupBtn = True
            CrystalReport1.WindowState = crptMaximized
            CrystalReport1.RetrieveDataFiles
            CrystalReport1.Action = 1
            codconta = 0
            ContaSelecionada = ""
            
End Sub


Private Sub Command2_Click()
Unload Me
End Sub

Private Sub ContaSelecionada_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If
End Sub

Private Sub ContaSelecionada_LostFocus()
On Error GoTo DKJFJK
If Len(Trim(ContaSelecionada)) = 0 Or Trim(ContaSelecionada) = "TODAS" Then
   ContaSelecionada = "TODAS"
    Command1.SetFocus
Else
    With contas.Recordset
         
         .MoveFirst
         .Find ("DESCRICAO='" & Trim(ContaSelecionada) & "'")
         If .EOF Then
            MsgBox "Conta não localizada", vbInformation, "Contas do Caixa"
            ContaSelecionada = ""
            ContaSelecionada.SetFocus
         Else
            codconta = !conta
           Command1.SetFocus
            
         End If
         
         
    End With
End If
Exit Sub
DKJFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
contas.RecordSource = "select * from PlanoDeContas where origem='A' and  not conta like '1%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
contas.Refresh

MaskEdBox1.SetFocus
MaskEdBox1 = Date
MaskEdBox2 = Date
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelLength = 8
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_Change()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_GotFocus()
 MaskEdBox2.Mask = "99/99/99"
 MaskEdBox2.SelLength = 8
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               ContaSelecionada.SetFocus
            End If
End Sub

