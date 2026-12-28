VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form ImpRelCaixa 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Caixa"
   ClientHeight    =   4140
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   Icon            =   "ImpRelCaixa.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4140
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Somente Contas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1200
      Left            =   120
      TabIndex        =   17
      Top             =   2100
      Width           =   2445
      Begin VB.OptionButton opTodasAsContas 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Todas"
         Height          =   270
         Left            =   135
         TabIndex        =   20
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton opContaEntrada 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Entradas"
         Height          =   270
         Left            =   135
         TabIndex        =   19
         Top             =   360
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton opContaSaida 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Saidas"
         Height          =   270
         Left            =   1305
         TabIndex        =   18
         Top             =   360
         Width           =   1095
      End
   End
   Begin TabDlg.SSTab tabRel 
      Height          =   1560
      Left            =   60
      TabIndex        =   7
      Top             =   75
      Width           =   4590
      _ExtentX        =   8096
      _ExtentY        =   2752
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Por Período"
      TabPicture(0)   =   "ImpRelCaixa.frx":1CFA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "MaskEdBox2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "MaskEdBox1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Por Movimento de Caixa"
      TabPicture(1)   =   "ImpRelCaixa.frx":1D16
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cbAbertura"
      Tab(1).Control(1)=   "dtMovimento"
      Tab(1).Control(2)=   "Label5"
      Tab(1).Control(3)=   "Label4"
      Tab(1).ControlCount=   4
      Begin VB.ComboBox cbAbertura 
         Height          =   315
         Left            =   -74805
         TabIndex        =   13
         Top             =   1095
         Width           =   4110
      End
      Begin MSComCtl2.DTPicker dtMovimento 
         Height          =   315
         Left            =   -73110
         TabIndex        =   12
         Top             =   510
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80609281
         CurrentDate     =   38912
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   615
         TabIndex        =   8
         Top             =   600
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
         Left            =   2565
         TabIndex        =   9
         Top             =   615
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Abertura do Dia       "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -74805
         TabIndex        =   15
         Top             =   855
         Width           =   1695
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Data do Movimento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -74790
         TabIndex        =   14
         Top             =   510
         Width           =   1680
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         BackStyle       =   0  'Transparent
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
         Left            =   255
         TabIndex        =   11
         Top             =   660
         Width           =   225
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         BackStyle       =   0  'Transparent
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
         Left            =   1995
         TabIndex        =   10
         Top             =   660
         Width           =   285
      End
   End
   Begin VB.TextBox codconta 
      Height          =   285
      Left            =   2130
      TabIndex        =   6
      Top             =   3615
      Visible         =   0   'False
      Width           =   585
   End
   Begin MSDataListLib.DataCombo ContaSelecionada 
      Bindings        =   "ImpRelCaixa.frx":1D32
      Height          =   315
      Left            =   1215
      TabIndex        =   16
      Top             =   1680
      Width           =   3330
      _ExtentX        =   5874
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Fechar"
      Height          =   540
      Left            =   2715
      TabIndex        =   4
      Top             =   3465
      Width           =   1545
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Imprime"
      Height          =   540
      Left            =   555
      TabIndex        =   3
      Top             =   3480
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
      Height          =   1170
      Left            =   2610
      TabIndex        =   0
      Top             =   2115
      Width           =   2010
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Impressora"
         Height          =   270
         Left            =   285
         TabIndex        =   2
         Top             =   750
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "&Tela"
         Height          =   270
         Left            =   300
         TabIndex        =   1
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   435
      Left            =   2985
      Top             =   3510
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   1095
      Top             =   3600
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
      Left            =   750
      Top             =   3660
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
      Caption         =   "Filtrar Conta"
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
      Left            =   120
      TabIndex        =   5
      Top             =   1710
      Width           =   1035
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

Private Sub cbAbertura_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Command1_Click()
On Error GoTo akjdksjdk
            If tabRel.Tab = 1 Then
                If Len(Trim(cbAbertura)) = 0 Then
                   MsgBox "Informe uma abertura valida !!!!", vbInformation
                   Exit Sub
                Else
                   Dim cControleCX As String
                   Dim vrList As Variant
                   vrList = Split(cbAbertura, "id:")
                   cControleCX = Trim(vrList(1))
                End If
            End If
             data1.Refresh
            With data1.Recordset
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
            
            Dim cStringComplementar As String
            
            If Not opTodasAsContas.Value Then
               cStringComplementar = "and " & IIf(opContaEntrada.Value, "trim({caixa.tipo})='Entrada'", IIf(opContaSaida.Value, "trim({caixa.tipo})='Saída'", "")) & " and trim({caixa.Inicio})='P'"
            End If
            
            AbrirConexaoUniversal
            
            cnConexaoUniversal.Execute "AtualizaSaldoCaixa('" & Format(MaskEdBox1, "mm/dd/yy") & "','" & Format(MaskEdBox2, "mm/dd/yy") & "'," & Form1.lojaAtual.Recordset!Codigo & ",'" & cControleCX & "')"
            
            FechaConexaoUniversal True
            
            
            
             
            If tabRel.Tab = 0 Then
               CrystalReport1.SelectionFormula = "{caixa.data}>=#" & Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1) & "# and {caixa.data}<=#" & Month(MaskEdBox2) & "/" & Day(MaskEdBox2) & "/" & Year(MaskEdBox2) & "# and {caixa.conta}" & IIf(Trim(ContaSelecionada) = "TODAS", "<>''", "='" & Trim(codconta) & "'")
            Else
            
                CrystalReport1.SelectionFormula = "{caixa.controlecx}='" & cControleCX & "' and {caixa.conta}" & IIf(Trim(ContaSelecionada) = "TODAS", "<>''", "='" & Trim(codconta) & "'")
            End If
            
            CrystalReport1.SelectionFormula = CrystalReport1.SelectionFormula & cStringComplementar
            
            CrystalReport1.WindowShowPrintSetupBtn = True
            LogarRelatorio CrystalReport1
            CrystalReport1.Action = 1
  
 
Exit Sub
akjdksjdk:
MsgBox Err.Description
Resume Next

            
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

Private Sub DTPicker1_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

Function PreencheComboAberturas(dDataMov As Date)
On Error GoTo kjsjdksj
Dim tmpCaixa As New ADODB.Recordset

AbrirConexaoUniversal True
Set tmpCaixa = cnConexaoUniversal.Execute("select distinct controlecx,hora from abrircaixa where TipoOperacao='A' and data='" & Format(dDataMov, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo)
cbAbertura.Clear
With tmpCaixa
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  cbAbertura.AddItem "Caixa Aberto às " & !Hora & " - id:" & !controlecx
                  .MoveNext
        Wend
        cbAbertura.ListIndex = 0
     End If
End With

FechaConexaoUniversal , True

Exit Function
kjsjdksj:
MsgBox Err.Description
Resume Next
End Function

Private Sub dtMovimento_Change()
PreencheComboAberturas dtMovimento.Value
 
End Sub

Private Sub dtMovimento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Activate()
contas.RecordSource = "select * from PlanoDeContas where origem='A' and  not conta like '1%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by descricao"
contas.Refresh
dtMovimento.Value = date
PreencheComboAberturas dtMovimento.Value
MaskEdBox1.SetFocus
MaskEdBox1 = date
MaskEdBox2 = date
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

