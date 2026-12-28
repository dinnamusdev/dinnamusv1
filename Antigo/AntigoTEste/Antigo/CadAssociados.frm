VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form CadAssociados 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Associados"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7365
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   7365
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text2 
      DataField       =   "MATRICULA"
      DataSource      =   "associados"
      Height          =   315
      Index           =   2
      Left            =   1305
      TabIndex        =   13
      Top             =   4155
      Width           =   1200
   End
   Begin VB.TextBox Text2 
      DataField       =   "NOME"
      DataSource      =   "associados"
      Height          =   315
      Index           =   1
      Left            =   3045
      TabIndex        =   10
      Top             =   3690
      Width           =   4185
   End
   Begin VB.TextBox Text2 
      DataField       =   "CODIGO"
      DataSource      =   "associados"
      Height          =   315
      Index           =   0
      Left            =   1305
      TabIndex        =   9
      Top             =   3675
      Width           =   795
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "CadAssociados.frx":0000
      Height          =   2790
      Left            =   165
      TabIndex        =   7
      Top             =   510
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   4921
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "CODIGO"
         Caption         =   "CODIGO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NOME"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "MATRICULA"
         Caption         =   "MATRICULA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4350,047
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1049,953
         EndProperty
      EndProperty
   End
   Begin VB.TextBox codconv 
      Height          =   315
      Left            =   1275
      TabIndex        =   6
      Top             =   135
      Width           =   495
   End
   Begin MSDataListLib.DataCombo convAtual 
      Bindings        =   "CadAssociados.frx":0019
      Height          =   315
      Left            =   1770
      TabIndex        =   5
      Top             =   135
      Width           =   5355
      _ExtentX        =   9446
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "DESCRICAO"
      Text            =   ""
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   300
      Picture         =   "CadAssociados.frx":0030
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4740
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   2100
      Picture         =   "CadAssociados.frx":0132
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4740
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   3900
      Picture         =   "CadAssociados.frx":0234
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4740
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   5700
      Picture         =   "CadAssociados.frx":0336
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4740
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc convenio 
      Height          =   330
      Left            =   4785
      Top             =   2640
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
      RecordSource    =   "select * from convenio where codigo=null"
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
   Begin MSAdodcLib.Adodc associados 
      Height          =   330
      Left            =   6015
      Top             =   3330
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
      RecordSource    =   "select * from associado where codigo=null"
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
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "dBASE III;"
      DatabaseName    =   "C:\saeg\viagem_111002\convenio"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5205
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   0  'Table
      RecordSource    =   "Clieconv"
      Top             =   2070
      Width           =   1260
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   345
      Left            =   4080
      TabIndex        =   14
      Top             =   1860
      Width           =   1125
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   900
      Left            =   -435
      Top             =   4575
      Width           =   7980
   End
   Begin VB.Label Label4 
      Caption         =   "Matrícula"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   225
      TabIndex        =   12
      Top             =   4185
      Width           =   1245
   End
   Begin VB.Label Label3 
      Caption         =   "Nome"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2280
      TabIndex        =   11
      Top             =   3720
      Width           =   1245
   End
   Begin VB.Label Label2 
      Caption         =   "Código"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   225
      TabIndex        =   8
      Top             =   3675
      Width           =   1125
   End
   Begin VB.Label Label1 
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
      Height          =   240
      Left            =   195
      TabIndex        =   3
      Top             =   165
      Width           =   1245
   End
End
Attribute VB_Name = "CadAssociados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
On Error GoTo dkdfkjdf
If Len(Trim(codconv)) = 0 Then
   MsgBox "Escolha um convenio Antes", vbInformation, "Inclusão de Associado"
   codconv.SetFocus
   Exit Sub
End If
cAtual = associados.RecordSource
associados.RecordSource = "select max(codigo) AS nCodigoMaior from ASSOCIADO"
associados.Refresh

nCodigo = IIf(IsNull(associados.Recordset!nCodigoMaior), 0, associados.Recordset!nCodigoMaior + 1)
associados.RecordSource = cAtual
associados.Refresh

associados.Recordset.AddNew
associados.Recordset!codigo = nCodigo
associados.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
associados.Recordset!convenio = Val(codconv)
associados.Recordset.Update
 
Text2(1).SetFocus

Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo dkdfkjdf
If Len(Trim(codconv)) = 0 Then
   MsgBox "Escolha um convenio Antes", vbInformation, "Exclusão de Associado"
   codconv.SetFocus
   Exit Sub
End If

 If MsgBox("Deseja excluir do ASSOCIADO ?", vbYesNo, "Exclusão do ASSOCIADO") = vbYes Then
    associados.Recordset.Delete
    associados.Recordset.MoveNext
 End If

Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo dkdfkjdf
If Len(Trim(codconv)) = 0 Then
   MsgBox "Escolha um convenio Antes", vbInformation, "Gravação de Associado"
   codconv.SetFocus
   Exit Sub
End If

associados.Recordset.Update
associados.Recordset.MoveLast


Exit Sub
dkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_Click(Area As Integer)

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
              associados.RecordSource = "select * from associado where convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
              associados.Refresh
              cmdAdd.SetFocus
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

Private Sub Command1_Click()
With DATA1.Recordset
     .MoveFirst
     While Not .EOF
               associados.Recordset.AddNew
               associados.Recordset!codigo = !NRO
               associados.Recordset!nome = !nome
               associados.Recordset!MATRICULA = !MATEMP
               associados.Recordset!convenio = !empresa
               associados.Recordset!Loja = 1
               associados.Recordset.Update
               .MoveNext
               
     Wend
End With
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
           associados.RecordSource = "select * from associado where convenio=" & Val(codconv) & " and loja=" & Form1.lojaAtual.Recordset!codigo
           associados.Refresh
           cmdAdd.SetFocus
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

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

codconv.SetFocus
End Sub

Private Sub Text2_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
   If Index = 0 Or Index = 1 Then
      Text2(Index + 1).SetFocus
   Else
      cmdUpdate.SetFocus
   End If
End If
End Sub
