VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "dblist32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Form2 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Formas de Pagamentos"
   ClientHeight    =   6480
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9885
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FormasdePagamentos.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   6480
   ScaleWidth      =   9885
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo"
      Height          =   765
      Left            =   285
      Picture         =   "FormasdePagamentos.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   5490
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar"
      Height          =   765
      Left            =   1725
      Picture         =   "FormasdePagamentos.frx":2A19
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   5490
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar"
      Height          =   765
      Left            =   3165
      Picture         =   "FormasdePagamentos.frx":348D
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   5490
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   8400
      Picture         =   "FormasdePagamentos.frx":4103
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   5520
      Width           =   1095
   End
   Begin MSDataGridLib.DataGrid dgFormas 
      Bindings        =   "FormasdePagamentos.frx":4D05
      Height          =   2895
      Left            =   120
      TabIndex        =   1
      Top             =   435
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   5106
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14810879
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "Codigo"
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
         DataField       =   "Descricao"
         Caption         =   "Descricao"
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
         DataField       =   "grupoforma"
         Caption         =   "Conta"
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
      BeginProperty Column03 
         DataField       =   "DESTINO"
         Caption         =   "Destino"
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
      BeginProperty Column04 
         DataField       =   "nomecartao"
         Caption         =   "Cartao"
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
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3630,047
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1904,882
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1980,284
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   0
      Top             =   600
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from tiposdepagamentos where codigo=null order by codigo"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Height          =   1935
      Left            =   120
      TabIndex        =   10
      Top             =   3360
      Width           =   9615
      Begin VB.ComboBox cbDocEmitido 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         ItemData        =   "FormasdePagamentos.frx":4D20
         Left            =   7440
         List            =   "FormasdePagamentos.frx":4D33
         TabIndex        =   6
         Top             =   1020
         Visible         =   0   'False
         Width           =   1485
      End
      Begin VB.ComboBox cbTEF 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         ItemData        =   "FormasdePagamentos.frx":4D73
         Left            =   7440
         List            =   "FormasdePagamentos.frx":4D7D
         TabIndex        =   9
         Top             =   1440
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox cbAv 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         ItemData        =   "FormasdePagamentos.frx":4D8B
         Left            =   4320
         List            =   "FormasdePagamentos.frx":4D95
         TabIndex        =   8
         Top             =   1440
         Visible         =   0   'False
         Width           =   1215
      End
      Begin MSDBCtls.DBCombo dcConta 
         Height          =   330
         Left            =   720
         TabIndex        =   5
         Top             =   1020
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   582
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.ComboBox cbDestino 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         ItemData        =   "FormasdePagamentos.frx":4DA3
         Left            =   7440
         List            =   "FormasdePagamentos.frx":4DBF
         TabIndex        =   4
         Top             =   540
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.TextBox txDescricao 
         Height          =   315
         Left            =   2760
         TabIndex        =   3
         Top             =   548
         Width           =   3855
      End
      Begin VB.TextBox txCodigo 
         Height          =   315
         Left            =   720
         TabIndex        =   2
         Top             =   548
         Width           =   855
      End
      Begin MSDBCtls.DBCombo dcCartao 
         Height          =   330
         Left            =   720
         TabIndex        =   7
         Top             =   1440
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   582
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Documento Emitido:"
         Height          =   210
         Left            =   5880
         TabIndex        =   21
         Top             =   1080
         Width           =   1395
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Incuir no Módulo TEF:"
         Height          =   210
         Left            =   5760
         TabIndex        =   20
         Top             =   1500
         Width           =   1530
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Av(s/n):"
         Height          =   210
         Left            =   3600
         TabIndex        =   19
         Top             =   1500
         Width           =   600
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão:"
         Height          =   210
         Left            =   120
         TabIndex        =   18
         Top             =   1500
         Width           =   525
      End
      Begin VB.Label lbCodConta 
         BackColor       =   &H00D7EBF0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4680
         TabIndex        =   17
         Top             =   1020
         Width           =   825
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código Conta:"
         Height          =   210
         Left            =   3600
         TabIndex        =   16
         Top             =   1080
         Width           =   1005
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conta:"
         Height          =   210
         Left            =   120
         TabIndex        =   15
         Top             =   1080
         Width           =   465
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Destino:"
         Height          =   210
         Left            =   6800
         TabIndex        =   14
         Top             =   600
         Width           =   585
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
         Height          =   210
         Left            =   1920
         TabIndex        =   13
         Top             =   600
         Width           =   780
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   540
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C4D7DF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Detlhes da Forma de Pagamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   320
         Left            =   10
         TabIndex        =   11
         Top             =   120
         Width           =   9570
      End
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   26
      Top             =   5400
      Width           =   9615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C4D7DF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Formas de Pagamentos do Sistema"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9645
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
