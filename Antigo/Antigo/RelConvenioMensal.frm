VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form relconvenio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorio de Compras de  Associados/Convenio "
   ClientHeight    =   2220
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7215
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   7215
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox codconv 
      Height          =   315
      Left            =   1050
      TabIndex        =   7
      Top             =   240
      Width           =   750
   End
   Begin MSDataListLib.DataCombo convatual 
      Bindings        =   "RelConvenioMensal.frx":0000
      Height          =   315
      Left            =   1830
      TabIndex        =   6
      Top             =   240
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "DESCRICAO"
      Text            =   ""
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprimir"
      Height          =   675
      Left            =   3300
      Picture         =   "RelConvenioMensal.frx":0017
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1410
      Width           =   1545
   End
   Begin Crystal.CrystalReport relconv 
      Left            =   6165
      Top             =   1590
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\saeg\viagem_111002\RelConveio.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   1125
      TabIndex        =   1
      Top             =   765
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   3300
      TabIndex        =   2
      Top             =   795
      Width           =   1380
      _ExtentX        =   2434
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   5460
      Top             =   870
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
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
   Begin MSAdodcLib.Adodc convenio 
      Height          =   330
      Left            =   5760
      Top             =   1470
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from convenio"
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
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Convênio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   240
      Left            =   45
      TabIndex        =   5
      Top             =   270
      Width           =   1245
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   240
      Left            =   615
      TabIndex        =   4
      Top             =   810
      Width           =   1245
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Ate"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   240
      Left            =   2745
      TabIndex        =   3
      Top             =   825
      Width           =   1245
   End
End
Attribute VB_Name = "relconvenio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
      Adodc1.Refresh
           With Adodc1.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                          .Delete
                          .MoveNext
                Wend
            End If
            
            .AddNew
            !codigo = 1
            !datai = datai
            !dataf = dataf
            .Update
            End With
            
            
         
    ret = relconv.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    relconv.WindowState = crptMaximized
    'relconv.ReportFileName = "relconveio.rpt"
    relconv.SelectionFormula = "{parcconvenio.vencimento}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {parcconvenio.vencimento}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {vendaconvenio.convenio} " & IIf(Val(codconv) = 0, "<>0", "=" & Val(codconv))
    relconv.RetrieveDataFiles
    relconv.Action = 1
    
End Sub

Private Sub codconv_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkj

If KeyAscii = 13 Then
   If Len(Trim(codconv)) > 0 Then
      convenio.RecordSource = "select * from convenio where codigo=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      convenio.Refresh
      With convenio.Recordset
           If .RecordCount = 0 Then
              MsgBox "Convenio não encontrado!!!!", vbInformation, "Consulta de Convênio"
              codconv = 0
           Else
              convatual = !descricao
              datai.SetFocus
           End If
       End With
   Else
        convatual.SetFocus
   End If
End If


Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub convAtual_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdfkj

If KeyAscii = 13 Then
   convenio.RecordSource = "select * from convenio where descricao='" & (convatual) & "' and loja=" & Form1.lojaAtual.Recordset!codigo
   convenio.Refresh
   With convenio.Recordset
       If .RecordCount = 0 Then
          MsgBox "Convenio não encontrado!!!!", vbInformation, "Consulta de Convênio"
          codconv = 0
       Else
           
           codconv = !codigo
           Command1.SetFocus
       End If
   End With
End If


Exit Sub
dkjdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub convAtual_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo fkfgjkfg

If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
    convenio.RecordSource = "select * from convenio where descricao like '" & convatual & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
    convenio.Refresh
End If


Exit Sub
fkfgjkfg:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dataf.SetFocus
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

codconv.SetFocus
End Sub

