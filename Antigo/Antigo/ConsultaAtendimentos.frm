VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form ConsultaAtendimento 
   BackColor       =   &H00000000&
   ClientHeight    =   5325
   ClientLeft      =   735
   ClientTop       =   3465
   ClientWidth     =   11190
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   11190
   Begin MSAdodcLib.Adodc atend 
      Height          =   345
      Left            =   6090
      Top             =   4305
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from atendimento where codigo=null"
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
   Begin VB.CommandButton Command2 
      Caption         =   "&Consultar - <Esc>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   7530
      Picture         =   "ConsultaAtendimentos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4365
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Consulta de Atendimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C0C0&
      Height          =   990
      Left            =   135
      TabIndex        =   2
      Top             =   4215
      Width           =   7140
      Begin VB.TextBox cliente 
         Height          =   330
         Left            =   2805
         TabIndex        =   6
         Top             =   480
         Width           =   4215
      End
      Begin VB.TextBox atendimento 
         Height          =   330
         Left            =   600
         TabIndex        =   3
         Top             =   450
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   1980
         TabIndex        =   5
         Top             =   495
         Width           =   855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Nro."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   285
         Left            =   150
         TabIndex        =   4
         Top             =   480
         Width           =   435
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - <Esc>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   9405
      Picture         =   "ConsultaAtendimentos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4365
      Width           =   1695
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaAtendimentos.frx":0884
      Height          =   4110
      Left            =   135
      TabIndex        =   0
      Top             =   105
      Width           =   10905
      _ExtentX        =   19235
      _ExtentY        =   7250
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12910591
      ForeColor       =   -2147483641
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Nro. Atend."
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
         DataField       =   "dataentrada"
         Caption         =   "Data Entrada."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd.MM.yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "horaentrada"
         Caption         =   "Hora Ent."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "previsaoentrega"
         Caption         =   "Prev.Entrega"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd.MM.yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "horaprevista"
         Caption         =   "Hora Entrega"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "HH:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "nomecliente"
         Caption         =   "Cliente"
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
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1305.071
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1530.142
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1275.024
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1425.26
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3225.26
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Situacao 
      Height          =   330
      Left            =   2010
      TabIndex        =   8
      Top             =   315
      Visible         =   0   'False
      Width           =   1215
   End
End
Attribute VB_Name = "ConsultaAtendimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub database_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 27 Then
   Unload Me
End If
If KeyAscii = 13 Then
   atend.RecordSource = "select * from atendimento where PREVISAOENTREGA='" & Format(database, "m/d/yy") & "' AND SITUACAO='Execução'"
   atend.Refresh
   With atend.Recordset
        If .RecordCount > 0 Then
           .MoveLast
           totalprevistos = .RecordCount
        End If
    End With
    DataGrid1.SetFocus
End If

Exit Sub

dkjfdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub atendimento_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfdkj


If KeyAscii = 13 Then
   If Len(Trim(atendimento)) > 0 Then
      atend.RecordSource = "select * from atendimento where codigo=" & Val(atendimento) & " and situacao='" & Situacao & "'"
      atend.Refresh
      If atend.Recordset.RecordCount = 0 Then
         MsgBox "Atendimento não cadastrado", vbInformation, "Atendimento"
         atendimento = ""
      Else
         Command2.SetFocus
      End If
   Else
      cliente.SetFocus
   End If
End If

Exit Sub
dfkjfdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub cliente_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dfkjfdkj

If KeyCode >= 32 Then
      atend.RecordSource = "select * from atendimento where nomecliente like '" & cliente & "%' and situacao='" & Trim(Situacao) & "'order by nomecliente"
      atend.Refresh
End If


 
If KeyCode = 13 Then
    Command2.SetFocus
End If

Exit Sub
dfkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
            On Error GoTo SKJSDKJSD
            
            AtendimentoServicos.datPrimaryRs.RecordSource = "SELECT * FROM ATENDIMENTO WHERE CODIGO=" & atend.Recordset!CODIGO & " and situacao='" & Trim(Situacao) & "'"
            AtendimentoServicos.datPrimaryRs.Refresh
            Unload Me
            
            Exit Sub
SKJSDKJSD:
            MsgBox Err.Description
            Resume Next
            
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   Unload Me
End If
End Sub

Private Sub Form_Activate()
atendimento.SetFocus
ConsultaAtendimento.Caption = "Consulta de Atendimentos - << " & Situacao & " >>"
  End Sub

