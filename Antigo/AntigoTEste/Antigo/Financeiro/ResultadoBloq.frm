VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ResultadoBloq 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resultado do Ultimo Bloqueio"
   ClientHeight    =   7050
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6945
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   6945
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox aviso 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   420
      Left            =   210
      TabIndex        =   9
      Text            =   "Montando LISTA DE BLOQUEADOS. Aguarde !!!!!!"
      Top             =   2235
      Visible         =   0   'False
      Width           =   6480
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Consultar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C0C0&
      Height          =   675
      Left            =   135
      TabIndex        =   4
      Top             =   5370
      Width           =   6690
      Begin VB.TextBox nome 
         Height          =   285
         Left            =   2595
         TabIndex        =   6
         Top             =   255
         Width           =   3945
      End
      Begin VB.TextBox codigo 
         Height          =   285
         Left            =   930
         TabIndex        =   5
         Top             =   240
         Width           =   885
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   225
         Left            =   1965
         TabIndex        =   8
         Top             =   285
         Width           =   840
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   225
         Left            =   240
         TabIndex        =   7
         Top             =   270
         Width           =   840
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   840
      Left            =   2535
      Picture         =   "ResultadoBloq.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6180
      Width           =   1470
   End
   Begin VB.TextBox total 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3210
      TabIndex        =   2
      Top             =   4890
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc Bloqueios 
      Height          =   495
      Left            =   2940
      Top             =   1680
      Visible         =   0   'False
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   873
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
      Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM BloqueiosEfetuados"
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
   Begin MSAdodcLib.Adodc CLIENTES 
      Height          =   330
      Left            =   3255
      Top             =   1665
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      RecordSource    =   "SELECT * FROM CLIENTES WHERE CODIGO=NULL"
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
   Begin MSDataGridLib.DataGrid grade 
      Bindings        =   "ResultadoBloq.frx":0442
      Height          =   4755
      Left            =   105
      TabIndex        =   0
      Top             =   45
      Width           =   6690
      _ExtentX        =   11800
      _ExtentY        =   8387
      _Version        =   393216
      AllowUpdate     =   0   'False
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "CODIGO"
         Caption         =   "Codigo"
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
         DataField       =   "nome"
         Caption         =   "Nome"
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
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5309,858
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Nro. de Clientes Bloqueados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   165
      TabIndex        =   1
      Top             =   4920
      Width           =   3120
   End
End
Attribute VB_Name = "ResultadoBloq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()


On Error GoTo DFKJFDKJ
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If




Bloqueios.Refresh
ResultadoBloq.Refresh

If Bloqueios.Recordset.RecordCount = 0 Then
   MsgBox "Nenhum bloqueio foi realizado", vbInformation, "Ultimo Bloqueio"
   Exit Sub
End If
aviso.Visible = True
clientes.RecordSource = "select codigo,nome from clientes where ultimaocorrencia='" & Format(Bloqueios.Recordset!Data, "mm/dd/yy") & "' and codultimaocorrencia=1 order by nome"
clientes.Refresh

aviso.Visible = False
If clientes.Recordset.RecordCount = 0 Then
   MsgBox "Não existem dados do ultimo bloqueio", vbInformation, "Ultimo Bloqueio"
   Exit Sub
Else
   clientes.Recordset.MoveLast
   total = clientes.Recordset.RecordCount
End If
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjdfkj
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If
If KeyCode >= 32 Then
   If Len(Trim(nome)) > 0 Then
      With clientes.Recordset
           .MoveFirst
           .Find ("nome like '" & nome & "*'")  ' and loja=" & Form1.lojaAtual.Recordset!codigo)
           If .EOF Then
              MsgBox "Cliente não localizado", vbInformation, "Consulta o nome do Cliente"
              .MoveFirst
           End If
           
      End With
   End If
End If

Exit Sub
sdkjdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub codigo_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjdskj

If KeyAscii = 13 Then
   If Len(Trim(codigo)) > 0 Then
    With clientes.Recordset
        .MoveFirst
        .Find ("codigo=" & Val(codigo))
        If .EOF Then
            MsgBox "Codigo não localizado !!!", vbInformation, "Procura de Devedor"
            codigo = ""
        End If
    End With
   Else
      nome = ""
      nome.SetFocus
      
   End If

End If

Exit Sub
sdkjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codigo_KeyUp(KeyCode As Integer, Shift As Integer)
 
If KeyCode = vbKeyUp Then
    grade.SetFocus
End If

End Sub

