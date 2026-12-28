VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpRelOrc 
   Caption         =   "Relatorio de Orçamentos "
   ClientHeight    =   3120
   ClientLeft      =   4965
   ClientTop       =   3210
   ClientWidth     =   5805
   Icon            =   "ImpRelOrc.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   5805
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Height          =   975
      Left            =   120
      TabIndex        =   9
      Top             =   2040
      Width           =   5535
      Begin VB.CommandButton Command1 
         Caption         =   "&Imprime"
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
         Left            =   960
         Picture         =   "ImpRelOrc.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton Command2 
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
         Left            =   3480
         Picture         =   "ImpRelOrc.frx":298E
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   10
         Top             =   120
         Width           =   5460
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período da consulta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   5505
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   930
         TabIndex        =   5
         Top             =   345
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
         Left            =   3660
         TabIndex        =   6
         Top             =   345
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "De"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   195
         TabIndex        =   8
         Top             =   405
         Width           =   255
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Até"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2880
         TabIndex        =   7
         Top             =   405
         Width           =   300
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Tipo de Orçamentos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   5505
      Begin VB.OptionButton TODOS 
         Caption         =   "&Todos"
         Height          =   225
         Left            =   240
         TabIndex        =   3
         Top             =   480
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton aprazo 
         Caption         =   "A&prazo"
         Height          =   225
         Left            =   4095
         TabIndex        =   2
         Top             =   480
         Width           =   1035
      End
      Begin VB.OptionButton avista 
         Caption         =   "&Avista (Consumidor)"
         Height          =   225
         Left            =   1635
         TabIndex        =   1
         Top             =   480
         Width           =   2100
      End
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   435
      Left            =   3285
      Top             =   1455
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
      Left            =   3840
      Top             =   1320
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "relOrcamentos.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
End
Attribute VB_Name = "ImpRelOrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub aprazo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
 
End If

End Sub

Private Sub avista_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
 
End If

End Sub

Private Sub Command1_Click()
On Error GoTo skjfjd
             Data1.Refresh
            With Data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                    .Delete
                    .MoveNext
               Wend
               .AddNew
               !codigo = Form1.lojaAtual.Recordset!codigo
               !datai = MaskEdBox1
               !dataf = MaskEdBox2
               !PARTEXTO1 = IIf(TODOS.Value = True, "TODOS", IIf(avista.Value = True, "AVISTA", "APRAZO"))
               !partexto2 = Form1.CodOperadorCaixa
               .Update
            End If
            
            End With
            'rystalReport1.Reset'
            ret = CrystalReport1.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            CrystalReport1.WindowState = crptMaximized
    
            CrystalReport1.ReportFileName = "relOrcamentos.rpt"
            If TODOS.Value = True Then
                   CrystalReport1.SelectionFormula = "{dadosorc.data}>=#" & Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1) & "# and {dadosorc.data}<=#" & Month(MaskEdBox2) & "/" & Day(MaskEdBox2) & "/" & Year(MaskEdBox2) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {dadosorc.codcaixa}=" & Form1.CodOperadorCaixa
            ElseIf avista.Value = True Then
                   CrystalReport1.SelectionFormula = "{dadosorc.data}>=#" & Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1) & "# and {dadosorc.data}<=#" & Month(MaskEdBox2) & "/" & Day(MaskEdBox2) & "/" & Year(MaskEdBox2) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {pagtoorc.CODFORMA}='1'" & " and {dadosorc.codcaixa}=" & Form1.CodOperadorCaixa
            ElseIf aprazo.Value = True Then
                   CrystalReport1.SelectionFormula = "{dadosorc.data}>=#" & Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1) & "# and {dadosorc.data}<=#" & Month(MaskEdBox2) & "/" & Day(MaskEdBox2) & "/" & Year(MaskEdBox2) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!codigo & " and {pagtoorc.CODFORMA}<>'1'" & " and {dadosorc.codcaixa}=" & Form1.CodOperadorCaixa
            End If
            CrystalReport1.RetrieveDataFiles
            CrystalReport1.WindowShowPrintSetupBtn = True
            CrystalReport1.WindowState = crptMaximized

            CrystalReport1.Action = 1
            Exit Sub
skjfjd:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Activate()

nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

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
               TODOS.SetFocus
            End If
End Sub

Private Sub OPTION3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
        Option1.SetFocus
 
End If
End Sub

Private Sub TODOS_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Command1.SetFocus
End If
End Sub
