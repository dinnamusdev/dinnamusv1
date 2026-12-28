VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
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
            Data1.Caption = "Registro " & Data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub Command1_Click()
On Error GoTo sakjsdkj
        If dtItensGrade.Recordset!feito = "S" Then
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

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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
 Data1.Recordset!codigo = txtFields(0)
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
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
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
                 !Loja = Form1.lojaAtual.Recordset!codigo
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
            
            If produtos.Recordset.RecordCount > 0 Then
                
               
               With produtos.Recordset
                    barraprocesso.Max = .RecordCount
                    barraprocesso.Visible = True
                    
                    TABELAPRECO.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
                    TABELAPRECO.Refresh
                    
                    status.Visible = True
                    status.Refresh
                    GradeProdutosNova.Refresh
                    .MoveFirst
                    While Not .EOF
                         
                         itensgradeproduto.RecordSource = "select distinct codicorprod  from itensgradeproduto where codigo=" & !CHAVEUNICA
                         itensgradeproduto.Refresh
                         
                         With itensgradeproduto.Recordset
                                
                              If .RecordCount >= 1 And Not IsNull(!codicorprod) Then   ' Trabalha com cores
                                
                                 .MoveFirst
                                 While Not .EOF
                                          gradeAuxiliar.RecordSource = "select top 1  chaveunica  from itensgradeproduto where codicorprod ='" & itensgradeproduto.Recordset!codicorprod & "' and codigo=" & produtos.Recordset!CHAVEUNICA
                                          gradeAuxiliar.Refresh
                                          
                                          nIndice = 0
                                          nCodSequencia = 1
                                          
                                          dtItensGrade.Recordset.MoveFirst
                                          While Not dtItensGrade.Recordset.EOF
                                                GradeProdutosNova.Recordset.AddNew
                                                GradeProdutosNova.Recordset!codigo = produtos.Recordset!CHAVEUNICA
                                                GradeProdutosNova.Recordset!codicorprod = !codicorprod
                                                GradeProdutosNova.Recordset!tamanho = dtItensGrade.Recordset!tamanho
                                                
                                                GradeProdutosNova.Recordset!COR = RetornaCor(!codicorprod)
                                                GradeProdutosNova.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                                                GradeProdutosNova.Recordset!precocompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                                GradeProdutosNova.Recordset!precovenda = 0
                                                GradeProdutosNova.Recordset!jafeito = "S"
                                                GradeProdutosNova.Recordset!estoqueinicial = 0
                                                GradeProdutosNova.Recordset!codbarraint = Trim(str(Form1.lojaAtual.Recordset!codigo)) & Trim(str(Year(Date))) & Trim(produtos.Recordset!codigo) & dtItensGrade.Recordset!sequencia & String(4 - Len(str(!codicorprod)), "0") & Trim(str(!codicorprod)) & String(2 - Len(nCodSequencia), "0") & nCodSequencia
                                                nCodSequencia = nCodSequencia + 1
                                                GradeProdutosNova.Recordset.Update
                                                
                                                dtItensGrade.Recordset.MoveNext
                                                With TABELAPRECO.Recordset
                                                    .MoveFirst
                                                     While Not .EOF
                                                              If gradeAuxiliar.Recordset.RecordCount > 0 Then
                                                                 itenstabelapreco.RecordSource = "select codigo,codigoproduto,precovenda from itenstabelapreco  where codigoproduto=" & gradeAuxiliar.Recordset!CHAVEUNICA & " and codigo=" & !CHAVEUNICA
                                                                 itenstabelapreco.Refresh
                                                                 nPrecoVendaProduto = 0
                                                                 If itenstabelapreco.Recordset.RecordCount > 0 Then
                                                                    nPrecoVendaProduto = itenstabelapreco.Recordset!precovenda
                                                                 End If
                                                              End If
                                                              itenstabelapreco.Recordset.AddNew
                                                              itenstabelapreco.Recordset!codigo = !CHAVEUNICA
                                                              itenstabelapreco.Recordset!CodigoProduto = GradeProdutosNova.Recordset!CHAVEUNICA
                                                              itenstabelapreco.Recordset!precovenda = nPrecoVendaProduto
                                                              itenstabelapreco.Recordset.Update
                                                              
                                                              .MoveNext
                                                      Wend
                                                End With
                                                
                                                
                                           Wend
                                           .MoveNext
                                                                           
                                 Wend
                                 
                              Else  ' usa apenas o tamanho
                                     
                                          dtItensGrade.Recordset.MoveFirst
                                          nCodSequencia = 1
                                          While Not dtItensGrade.Recordset.EOF
                                                GradeProdutosNova.Recordset.AddNew
                                                GradeProdutosNova.Recordset!codigo = produtos.Recordset!CHAVEUNICA
                                                
                                                GradeProdutosNova.Recordset!tamanho = dtItensGrade.Recordset!tamanho
                                                
                                                GradeProdutosNova.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                                                GradeProdutosNova.Recordset!precocompra = IIf(IsNull(produtos.Recordset!ultimopreco), 0, produtos.Recordset!ultimopreco)
                                                GradeProdutosNova.Recordset!precovenda = 0
                                                GradeProdutosNova.Recordset!estoqueinicial = 0
                                                GradeProdutosNova.Recordset!jafeito = "S"
                                                GradeProdutosNova.Recordset!codbarraint = Trim(str(Form1.lojaAtual.Recordset!codigo)) & Trim(str(Year(Date))) & Trim(produtos.Recordset!codigo) & dtItensGrade.Recordset!sequencia & String(2 - Len(nCodSequencia), "0") & nCodSequencia
                                                nCodSequencia = nCodSequencia + 1
                                                GradeProdutosNova.Recordset.Update
                                                dtItensGrade.Recordset.MoveNext
                                           Wend
                                 
                                                                           
                                 
                              End If
                         End With
                         If barraprocesso.Value + 1 <= barraprocesso.Max Then
                            barraprocesso.Value = barraprocesso.Value + 1
                         End If
                        .MoveNext
                    Wend
                    
               End With
            End If
            barraprocesso.Visible = False
            status.Visible = False
            With dtItensGrade.Recordset
                  .MoveFirst
                  While Not .EOF
                            !feito = "S"
                            .Update
                            .MoveNext
                  Wend
            End With
            dtItensGrade.RecordSource = "select * from itenstabgrade where codigo=" & dtgrade.Recordset!CHAVEUNICA
            dtItensGrade.Refresh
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
                          !tamanho = txtFields(2)
                          !feito = "N"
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
            RetornaCor = IIf(IsNull(COR.Recordset!Descricao), "", COR.Recordset!Descricao)
         End If
End Function

