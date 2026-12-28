VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Relclientes 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Clientes"
   ClientHeight    =   5040
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4785
   Icon            =   "Relclientes.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   4785
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Relclientes.frx":1CFA
      Height          =   3615
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   6376
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "codigo"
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
         DataField       =   "DESCRICAO"
         Caption         =   "Status"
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
         DataField       =   "selecionado"
         Caption         =   "Selecionado"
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
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   2039,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1124,787
         EndProperty
      EndProperty
   End
   Begin Crystal.CrystalReport relcliente 
      Left            =   4080
      Top             =   4560
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "clientes.rpt"
      WindowBorderStyle=   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   1800
      Picture         =   "Relclientes.frx":1D12
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4200
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc tabstatus 
      Height          =   375
      Left            =   240
      Top             =   4200
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   "Data Source=MATRIZ"
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from tabelastatus"
      Caption         =   ""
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
      BackColor       =   &H0080FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Status dos Clientes para Consulta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3945
   End
End
Attribute VB_Name = "Relclientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo skjdskj

cStringConsulta = ""

With tabstatus.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        cStringConsulta = ""
        i = 0
        nContador = 0
        lExec = 0
        While Not .EOF
              If Not IsNull(!selecionado) Then
                 If UCase(!selecionado) = "S" Then
                    nContador = nContador + 1
                   cStringConsulta = cStringConsulta & "{STATUS.descricao}='" & Trim(!descricao) & "' or "
                   lExec = 1
                 End If
              End If
              .MoveNext
        Wend
        cStringConsulta = Left(Trim(cStringConsulta), Len(Trim(cStringConsulta)) - 3)
     End If
End With
 
 
If Len(Trim(cStringConsulta)) = 0 Then
   MsgBox "Nenhum status selecionado!!!", vbInformation, "Relatorio de clientes -  Status"
   Exit Sub
End If

relcliente.ReportFileName = "Listagem de Clientes.rpt"
relcliente.LogOnServer "pdssql.dll", "MATRIZ", "principal", "sa", "sa"
relcliente.SelectionFormula = cStringConsulta
relcliente.GroupSelectionFormula = "Count ({STATUS.CODSTATUS}, {STATUS.CODIGO})=" & nContador
relcliente.RetrieveDataFiles
relcliente.Action = 1
Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo sdsdjks
With tabstatus.Recordset
If .RecordCount > 0 Then
    .MoveFirst
    While Not .EOF
               !selecionado = Null
               .Update
               .MoveNext
    Wend
    .MoveFirst
End If
End With
Exit Sub
sdsdjks:
MsgBox Err.Description
Resume Next
End Sub

