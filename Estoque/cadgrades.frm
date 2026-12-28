VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form cadgrades 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Tabela de Grades"
   ClientHeight    =   6060
   ClientLeft      =   4410
   ClientTop       =   2370
   ClientWidth     =   5730
   ForeColor       =   &H00C0C0C0&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   5730
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar BARRAPROCESSO 
      Height          =   360
      Left            =   2145
      TabIndex        =   15
      Top             =   4860
      Visible         =   0   'False
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   635
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Apagar Item"
      Height          =   315
      Left            =   2385
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   4440
      Width           =   1320
   End
   Begin VB.TextBox txtFields 
      Height          =   285
      Index           =   2
      Left            =   960
      TabIndex        =   12
      Top             =   4455
      Width           =   1410
   End
   Begin VB.TextBox busca 
      Height          =   285
      Left            =   3315
      TabIndex        =   10
      Top             =   45
      Width           =   2265
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "cadgrades.frx":0000
      Height          =   1845
      Left            =   180
      TabIndex        =   8
      Top             =   420
      Width           =   5430
      _ExtentX        =   9578
      _ExtentY        =   3254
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Código"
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
         DataField       =   "Descricao"
         Caption         =   "Descrição"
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
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   3990,047
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtgrade 
      Height          =   390
      Left            =   195
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from grade WHERE CODIGO=NULL"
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   4275
      Picture         =   "cadgrades.frx":0016
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5385
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   2955
      Picture         =   "cadgrades.frx":0458
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5385
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   1665
      Picture         =   "cadgrades.frx":055A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   5385
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   330
      Picture         =   "cadgrades.frx":065C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5370
      Width           =   1095
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Descricao"
      DataSource      =   "dtgrade"
      Height          =   285
      Index           =   1
      Left            =   3870
      TabIndex        =   3
      Top             =   2385
      Width           =   1830
   End
   Begin VB.TextBox txtFields 
      DataField       =   "Codigo"
      DataSource      =   "dtgrade"
      Height          =   285
      Index           =   0
      Left            =   1530
      TabIndex        =   1
      Top             =   2400
      Width           =   750
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "cadgrades.frx":075E
      Height          =   1665
      Left            =   120
      TabIndex        =   9
      Top             =   2745
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   2937
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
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
      Caption         =   "Itens da GRADE"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "sequencia"
         Caption         =   "Sequencia"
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
         DataField       =   "tamanho"
         Caption         =   "Tamanho e/ou Peso"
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
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1904,882
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtItensGrade 
      Height          =   390
      Left            =   465
      Top             =   3180
      Width           =   3195
      _ExtentX        =   5636
      _ExtentY        =   688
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
      RecordSource    =   "select * from ITENSTABGRADE WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from cadproduto WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc ItensgradeProduto 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc COR 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from COR WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc GradeProdutosNova 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   $"cadgrades.frx":0779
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
   Begin MSAdodcLib.Adodc TABELAPRECO 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from TABELADEPRECO WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc ItensTabelaPreco 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * from iTensTabelapreco WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc gradeAuxiliar 
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   688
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
      RecordSource    =   "select * chaveunica from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin VB.Label STATUS 
      Caption         =   "Atualizando...Aguarde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   285
      Left            =   120
      TabIndex        =   16
      Top             =   4905
      Visible         =   0   'False
      Width           =   1980
   End
   Begin VB.Label lblLabels 
      Caption         =   "Tamanho:"
      Height          =   255
      Index           =   2
      Left            =   165
      TabIndex        =   13
      Top             =   4485
      Width           =   780
   End
   Begin VB.Label Label1 
      Caption         =   "Procurar"
      Height          =   240
      Left            =   2655
      TabIndex        =   11
      Top             =   75
      Width           =   705
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   750
      Left            =   -660
      Top             =   5355
      Width           =   6360
   End
   Begin VB.Label lblLabels 
      Caption         =   "Descrição da Grade:"
      Height          =   255
      Index           =   1
      Left            =   2325
      TabIndex        =   2
      Top             =   2445
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      Caption         =   "Código da Grade :"
      Height          =   255
      Index           =   0
      Left            =   165
      TabIndex        =   0
      Top             =   2430
      Width           =   1815
   End
End
Attribute VB_Name = "cadgrades"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Public cRegistroNovo As String

Private Sub busca_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkdfkjdf

If KeyCode >= 32 Then
    dtgrade.RecordSource = "select * from grade where descricao like '" & busca & "%' and loja=" & Form1.lojaAtual.Recordset!codigo
    dtgrade.Refresh
End If

Exit Sub

dkdfkjdf:
MsgBox Err.Description

End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub Command1_Click()
On Error GoTo sakjsdkj
        If dtItensGrade.Recordset!Feito = "S" Then
           MsgBox "Não pode excluir grade iniciada", vbInformation, "Exclusão da Grade"
        Else
           dtItensGrade.Recordset.Delete
        End If
Exit Sub
sakjsdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sjsdksj
     
 
If KeyCode = 13 Then
   
   If DataGrid2.Col = 1 Then
      SendKeys "{down}" + "{left}"
      dtItensGrade.Recordset!codigo = dtgrade.Recordset!CHAVEUNICA
      'dtItensGrade.Recordset.Update
   End If
End If

Exit Sub
   
sjsdksj:
MsgBox Err.Description

End Sub

Private Sub datPrimaryRS_Error(DataErr As Integer, Response As Integer)
MsgBox "Data error event hit err:" & Description
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_OnAddNew()
 data1.Recordset!codigo = txtFields(0)
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DataGrid2_OnAddNew()
MsgBox "aqui"
End Sub

Private Sub Form_Activate()
     
           On Error GoTo ERROCGABS
           
nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
                      
            
            dtItensGrade.RecordSource = "select * from itenstabgrade where codigo=" & Val(txtFields(0))
            dtItensGrade.Refresh
                    
            cmdAdd.SetFocus
            
            Exit Sub
ERROCGABS:
            MsgBox Err.Description
            
End Sub

Private Sub Form_Load()
            cRegistroNovo = "N"
            
'dDaoDinnamus.AbrirConexaoUniversal True

End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
 ' dDaoDinnamus.FechaConexaoUniversal , True
End Sub

 

Private Sub cmdAdd_Click()
On Error GoTo AddErr
 
   dtgrade.RecordSource = "select max(codigo) as nMax from GRADE where loja=" & Form1.lojaAtual.Recordset!codigo
   dtgrade.Refresh

   If IsNull(dtgrade.Recordset!nMAx) Then
      nCodGRupo = 1
   Else
      nCodGRupo = dtgrade.Recordset!nMAx + 1
   End If
   dtgrade.RecordSource = "select * from grade where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & nCodGRupo
   dtgrade.Refresh
   With dtgrade.Recordset
                 
                 
                 
                 .AddNew
                 !codigo = nCodGRupo
                 !loja = Form1.lojaAtual.Recordset!codigo
                 .Update
                 
                 txtFields(1).SetFocus
                 
            End With
            
          
            
            dtItensGrade.RecordSource = "Select * from ITENSTABGRADE where CODIGO=" & dtgrade.Recordset!CHAVEUNICA
   
            dtItensGrade.Refresh
            
            cRegistroNovo = "S"
            
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
With dtgrade.Recordset
 
 nRet = MsgBox("Confirma exclusão da grade ?", vbYesNo, "Cadastro de Grades")
 If nRet = 6 Then
    If dtItensGrade.Recordset.RecordCount > 0 Then
        With dtItensGrade.Recordset
             .MoveFirst
             .Find ("FEITO='S'")
             If Not .EOF Then
                MsgBox "Você não pode apagar uma grade ja iniciada", vbInformation, "Exclusão de Grade"
                Exit Sub
             End If
        End With
    End If
    .Delete
    dtItensGrade.Refresh
    If .RecordCount > 0 Then
        .MoveLast
    End If
 End If
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdUpdate_Click()
 On Error GoTo UpdateErr
    With dtgrade.Recordset

            AtualizaGrade
         
          .Update
          .MoveLast
          
           cRegistroNovo = "N"
          
End With


dtItensGrade.Refresh

        Exit Sub
UpdateErr:
  MsgBox Err.Description
End Sub
Private Sub AtualizaGrade()
On Error GoTo SDKJDFKJ
            dtItensGrade.RecordSource = "SELECT * FROM ITENSTABGRADE WHERE CODIGO=" & dtgrade.Recordset!CHAVEUNICA & " AND FEITO='N'"
            dtItensGrade.Refresh
            If dtItensGrade.Recordset.RecordCount = 0 Then
               Exit Sub
            End If
            
            
            produtos.RecordSource = "select * from  cadproduto where codgrade='" & txtFields(0) & "' and loja=" & Form1.lojaAtual.Recordset!codigo
            produtos.Refresh
            Dim rstGradeProdutosNova As New ADODB.Recordset
            Set rstGradeProdutosNova = CadastroProdutos.AcessarExternamenteDaoDinnamus().Gerar_ResultSet_Editaval("SELECT CODIGO,CODICORPROD,TAMANHO,COR,LOJA,PRECOCOMPRA,jafeito,PRECOVENDA,ESTOQUEINICIAL,CODBARRAINT,chaveunica FROM ITENSGRADEPRODUTO WHERE CODIGO=NULL ORDER BY CHAVEUNICA", adOpenStatic, adLockOptimistic)
            If produtos.Recordset.RecordCount > 0 Then
                
               
               With produtos.Recordset
                    BARRAPROCESSO.Max = .RecordCount
                    BARRAPROCESSO.Visible = True
                    
                    TABELAPRECO.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
                    TABELAPRECO.Refresh
                    
                    STATUS.Visible = True
                    STATUS.Refresh
                    GradeProdutosNova.Refresh
                    .MoveFirst
                    CadastroProdutos.AcessarExternamenteDaoDinnamus().IniciarTransaction
                    
                    While Not .EOF
                         
                         ItensgradeProduto.RecordSource = "select distinct codicorprod  from itensgradeproduto with(nolock) where codigo=" & !CHAVEUNICA
                         ItensgradeProduto.Refresh
                         
                         With ItensgradeProduto.Recordset
                                
                              If .RecordCount >= 1 And Not IsNull(!codicorprod) Then   ' Trabalha com cores
                                
                                 .MoveFirst
                                 While Not .EOF
                                          'gradeAuxiliar.RecordSource = "select top 1  chaveunica  from itensgradeproduto where codicorprod ='" & ItensgradeProduto.Recordset!codicorprod & "' and codigo=" & PRODUTOS.Recordset!CHAVEUNICA
                                          'gradeAuxiliar.Refresh
                                          
                                          nIndice = 0
                                          nCodSequencia = 1
                                          
                                          dtItensGrade.Recordset.MoveFirst
                                          While Not dtItensGrade.Recordset.EOF
                                                
                                                rstGradeProdutosNova.AddNew
                                                rstGradeProdutosNova!codigo = produtos.Recordset!CHAVEUNICA
                                                rstGradeProdutosNova!codicorprod = !codicorprod
                                                rstGradeProdutosNova!Tamanho = dtItensGrade.Recordset!Tamanho
                                                
                                                rstGradeProdutosNova!COR = RetornaCor(!codicorprod)
                                                rstGradeProdutosNova!loja = Form1.lojaAtual.Recordset!codigo
                                                rstGradeProdutosNova!precocompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                                rstGradeProdutosNova!precovenda = 0
                                                
                                                'GradeProdutosNova.Recordset!jafeito = "S"
                                                
                                                rstGradeProdutosNova!estoqueinicial = 0
                                                rstGradeProdutosNova.Update
                                                rstGradeProdutosNova!codbarraint = ConsultaCores.GerarCodBarraint(rstGradeProdutosNova!CHAVEUNICA)
                                                
                                                'Trim (Str(Form1.lojaAtual.Recordset!codigo)) & Trim(Str(Year(Date))) & Trim(PRODUTOS.Recordset!codigo) & dtItensGrade.Recordset!sequencia & String(4 - Len(Str(!codicorprod)), "0") & Trim(Str(!codicorprod)) & String(2 - Len(nCodSequencia), "0") & nCodSequencia
                                                
                                                nCodSequencia = nCodSequencia + 1
                                                rstGradeProdutosNova.Update
                                                
                                                dtItensGrade.Recordset.MoveNext
                                              
                                                'CadastroProdutos.AcessarExternamenteDaoDinnamus.ExecutaSQL " insert into (codigo,codicorprod,tamanho,cor,loja,precocompra,precovenda,estoqueinicial"
                                                
                                                
                                           Wend
                                           .MoveNext
                                                                           
                                 Wend
                                 
                              Else  ' usa apenas o tamanho
                                          
                                          dtItensGrade.Recordset.MoveFirst
                                          nCodSequencia = 1
                                          While Not dtItensGrade.Recordset.EOF
                                                rstGradeProdutosNova.AddNew
                                                rstGradeProdutosNova!codigo = produtos.Recordset!CHAVEUNICA
                                                
                                                rstGradeProdutosNova!Tamanho = dtItensGrade.Recordset!Tamanho
                                                
                                                rstGradeProdutosNova!loja = Form1.lojaAtual.Recordset!codigo
                                                rstGradeProdutosNova!precocompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                                rstGradeProdutosNova!precovenda = 0
                                                rstGradeProdutosNova!estoqueinicial = 0
                                                
                                                nCodSequencia = nCodSequencia + 1
                                                rstGradeProdutosNova.Update
                                                rstGradeProdutosNova!codbarraint = ConsultaCores.GerarCodBarraint(rstGradeProdutosNova!CHAVEUNICA)
                                                rstGradeProdutosNova.Update
                                                
                                                dtItensGrade.Recordset.MoveNext
                                           Wend
                                 
                                                                           
                                 
                              End If
                         End With
                         If Not CadastroProdutos.GerarPrecosProduto(produtos.Recordset!CHAVEUNICA) Then GoTo ErrorTransacao
                         If BARRAPROCESSO.Value + 1 <= BARRAPROCESSO.Max Then
                            BARRAPROCESSO.Value = BARRAPROCESSO.Value + 1
                         End If
                        .MoveNext
                    Wend
                    If Not CadastroProdutos.AcessarExternamenteDaoDinnamus().ErrosTransacao Then
                        CadastroProdutos.AcessarExternamenteDaoDinnamus().GravarTransacao
                    Else
ErrorTransacao:
                        CadastroProdutos.AcessarExternamenteDaoDinnamus().DefazerTransacao
                    End If
               End With
            End If
            BARRAPROCESSO.Visible = False
            STATUS.Visible = False
            With dtItensGrade.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          !Feito = "S"
                          .Update
                          .MoveNext
                    Wend
                 End If
            End With
            
            
            Exit Sub
SDKJDFKJ:
            MsgBox Err.Description
            Resume Next
End Sub
Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub procurar_KeyUp(KeyCode As Integer, Shift As Integer)

End Sub

Private Sub txtFields_Change(Index As Integer)
            On Error GoTo ERROCGABS
            If Index = 0 Then
            If dtgrade.Recordset.AbsolutePosition > 0 Then
                 If Not IsNull(dtgrade.Recordset!CHAVEUNICA) Then
                    If Len(dtgrade.Recordset!CHAVEUNICA) > 0 Then
                       dtItensGrade.RecordSource = "select * from itenstabgrade where codigo=" & dtgrade.Recordset!CHAVEUNICA & " order by sequencia"
                       dtItensGrade.Refresh
                       cRegistroNovo = "N"
                    End If
                 End If
            
            End If
            End If
            
            
            Exit Sub
ERROCGABS:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            If Index = 0 Then
               txtFields(1).SetFocus
            ElseIf Index = 1 Then
                   'cmdUpdate_Click
                   'dtItensGrade.Recordset.MoveFirst
                   txtFields(2).SetFocus
            ElseIf Index = 2 Then
                  If Len(Trim(txtFields(2))) > 0 Then
                     With dtItensGrade.Recordset
                            
                          If .RecordCount > 0 Then
                          .MoveFirst
                          .Find ("tamanho='" & txtFields(2) & "'")
                          If Not .EOF Then
                             MsgBox "Tamanho ja esta cadastrado na sequencia " & !sequencia, vbInformation, "Cadastro de Tamanho"
                             Exit Sub
                          End If
                          
                          If .RecordCount = 0 Then
                             nSequencia = 1
                          Else
                              .MoveLast
                              nSequencia = !sequencia + 1
                          End If
                          Else
                             nSequencia = 1
                          End If
                          .AddNew
                          !codigo = dtgrade.Recordset!CHAVEUNICA
                          !sequencia = nSequencia
                          !Tamanho = txtFields(2)
                          !Feito = "N"
                          .Update
                          txtFields(2) = ""
                         
                     End With
                   Else
                      KeyAscii = 0
                      cmdUpdate.SetFocus
                   End If
                   
            End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Function RetornaCor(cCodigo As String) As String
         COR.RecordSource = "select * from cores where codigo=" & Val(cCodigo) & " and loja=" & Form1.lojaAtual.Recordset!codigo
         COR.Refresh
         If COR.Recordset.RecordCount = 0 Then
            RetornaCor = ""
         Else
            RetornaCor = IIf(IsNull(COR.Recordset!descricao), "", COR.Recordset!descricao)
         End If
End Function

