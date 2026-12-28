VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form VendasCartao 
   Caption         =   "Vendas de Cartão"
   ClientHeight    =   8595
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11790
   Icon            =   "VendasCartao.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   11790
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command4 
      Caption         =   "&Relatórios-F5"
      Height          =   645
      Left            =   4305
      Picture         =   "VendasCartao.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   7830
      Width           =   1095
   End
   Begin VB.CommandButton Command3 
      Caption         =   "+"
      Height          =   525
      Left            =   11265
      TabIndex        =   44
      Top             =   90
      Width           =   270
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H80000012&
      Caption         =   "Procurar - < F6 >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   990
      Left            =   3120
      TabIndex        =   33
      Top             =   3225
      Width           =   8715
      Begin MSMask.MaskEdBox datai 
         Height          =   315
         Left            =   3930
         TabIndex        =   41
         Top             =   555
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.TextBox Buscar 
         Height          =   345
         Left            =   885
         TabIndex        =   36
         Top             =   570
         Width           =   1740
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "VendasCartao.frx":1DFC
         Left            =   900
         List            =   "VendasCartao.frx":1E0C
         TabIndex        =   34
         Top             =   225
         Width           =   1725
      End
      Begin MSDataListLib.DataCombo FiltroCartao 
         Bindings        =   "VendasCartao.frx":1E37
         Height          =   315
         Left            =   3915
         TabIndex        =   39
         Top             =   210
         Width           =   3600
         _ExtentX        =   6350
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   315
         Left            =   5640
         TabIndex        =   43
         Top             =   570
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label15 
         BackColor       =   &H80000012&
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   5355
         TabIndex        =   42
         Top             =   615
         Width           =   1035
      End
      Begin VB.Label Label14 
         BackColor       =   &H80000012&
         Caption         =   "Emitidos de"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2775
         TabIndex        =   40
         Top             =   585
         Width           =   1035
      End
      Begin VB.Label Label13 
         BackColor       =   &H80000012&
         Caption         =   "Filtrar Cartão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   330
         Left            =   2760
         TabIndex        =   38
         Top             =   240
         Width           =   1290
      End
      Begin VB.Label Label12 
         BackColor       =   &H80000012&
         Caption         =   "="
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   360
         TabIndex        =   37
         Top             =   540
         Width           =   420
      End
      Begin VB.Label Label11 
         BackColor       =   &H80000012&
         Caption         =   "Campo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   165
         TabIndex        =   35
         Top             =   255
         Width           =   795
      End
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "VendasCartao.frx":1E4D
      Height          =   555
      Left            =   4365
      TabIndex        =   24
      Top             =   75
      Width           =   6900
      _ExtentX        =   12171
      _ExtentY        =   979
      _Version        =   393216
      Appearance      =   0
      BackColor       =   -2147483642
      ForeColor       =   -2147483643
      ListField       =   "Nome"
      BoundColumn     =   "codigo"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "VendasCartao.frx":1E63
      Height          =   3450
      Left            =   7230
      TabIndex        =   21
      Top             =   4995
      Width           =   4545
      _ExtentX        =   8017
      _ExtentY        =   6085
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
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
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Discriminação das Parcelas"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "Parcela"
         Caption         =   "Pc"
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
         DataField       =   "Vencimento"
         Caption         =   "Vencimento"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#####.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Credito"
         Caption         =   "Crédito"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#####.00"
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
            ColumnWidth     =   360
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1349,858
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame2 
      Height          =   2640
      Left            =   60
      TabIndex        =   13
      Top             =   4920
      Width           =   7140
      Begin VB.TextBox perc 
         DataField       =   "Percentual"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Left            =   4755
         Locked          =   -1  'True
         TabIndex        =   31
         Top             =   810
         Width           =   540
      End
      Begin VB.TextBox interv 
         DataField       =   "intervalo"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Left            =   3990
         Locked          =   -1  'True
         TabIndex        =   30
         Top             =   825
         Width           =   540
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Avista"
         DataField       =   "Avista"
         DataSource      =   "dtVenCartao"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4590
         TabIndex        =   20
         Top             =   225
         Value           =   1  'Checked
         Width           =   870
      End
      Begin VB.TextBox txtfields 
         DataField       =   "NumeroDeParcelas"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Index           =   1
         Left            =   3990
         TabIndex        =   18
         Top             =   225
         Width           =   540
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "ValorNominal"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Left            =   1395
         TabIndex        =   14
         Top             =   195
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   582
         _Version        =   393216
         Format          =   "$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo DataCombo3 
         Bindings        =   "VendasCartao.frx":1E7C
         DataField       =   "NomeCliente"
         DataSource      =   "dtVenCartao"
         Height          =   315
         Left            =   1470
         TabIndex        =   16
         Top             =   1590
         Width           =   2820
         _ExtentX        =   4974
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin VB.Label Label10 
         Caption         =   "Intervalo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3105
         TabIndex        =   29
         Top             =   840
         Width           =   870
      End
      Begin VB.Label Label9 
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4560
         TabIndex        =   28
         Top             =   855
         Width           =   255
      End
      Begin VB.Label Label7 
         Caption         =   "No. de Parcelas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2520
         TabIndex        =   19
         Top             =   270
         Width           =   1815
      End
      Begin VB.Label Label6 
         Caption         =   "Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   180
         TabIndex        =   17
         Top             =   1650
         Width           =   2535
      End
      Begin VB.Label Label5 
         Caption         =   "Valor Nominal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   135
         TabIndex        =   15
         Top             =   270
         Width           =   1275
      End
   End
   Begin VB.Frame Frame1 
      Height          =   690
      Left            =   90
      TabIndex        =   7
      Top             =   4200
      Width           =   11730
      Begin VB.CommandButton Command1 
         Caption         =   "+"
         Height          =   360
         Left            =   11160
         TabIndex        =   32
         Top             =   195
         Width           =   435
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "Emissao"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Left            =   2955
         TabIndex        =   22
         Top             =   225
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   582
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtfields 
         DataField       =   "Resumo"
         DataSource      =   "dtVenCartao"
         Height          =   330
         Index           =   0
         Left            =   930
         TabIndex        =   8
         Top             =   195
         Width           =   1110
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "VendasCartao.frx":1E94
         DataField       =   "NomeCartao"
         DataSource      =   "dtVenCartao"
         Height          =   315
         Left            =   6780
         TabIndex        =   11
         Top             =   255
         Width           =   4365
         _ExtentX        =   7699
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Nome"
         Text            =   ""
      End
      Begin VB.Label cod 
         Caption         =   "Nome do Cartão de Credito"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4395
         TabIndex        =   12
         Top             =   285
         Width           =   2535
      End
      Begin VB.Label Label3 
         Caption         =   "Emissão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2160
         TabIndex        =   10
         Top             =   285
         Width           =   1275
      End
      Begin VB.Label Label2 
         Caption         =   "Resumo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   165
         TabIndex        =   9
         Top             =   270
         Width           =   1275
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      Height          =   645
      Left            =   1020
      Picture         =   "VendasCartao.frx":1EAA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7830
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   2115
      Picture         =   "VendasCartao.frx":1FAC
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7830
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   645
      Left            =   3210
      Picture         =   "VendasCartao.frx":20AE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7830
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   6000
      Picture         =   "VendasCartao.frx":21B0
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7830
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc dtVenCartao 
      Height          =   840
      Left            =   120
      Top             =   3360
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   1482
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
      RecordSource    =   "select * from VendasCartao where idunico=null"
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
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "VendasCartao.frx":25F2
      Height          =   2385
      Left            =   120
      TabIndex        =   4
      Top             =   870
      Width           =   11460
      _ExtentX        =   20214
      _ExtentY        =   4207
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Vendas da Loja"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "CodigoVenda"
         Caption         =   "Venda"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Resumo"
         Caption         =   "Resumo"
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
         DataField       =   "Emissao"
         Caption         =   "Emissao"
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
         DataField       =   "ValorNominal"
         Caption         =   "ValorNominal"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "NumeroDeParcelas"
         Caption         =   "Parc."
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
      BeginProperty Column05 
         DataField       =   "doc"
         Caption         =   "Doc"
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
      BeginProperty Column06 
         DataField       =   "NomeCliente"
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
         EndProperty
         BeginProperty Column01 
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            Alignment       =   1
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
         EndProperty
         BeginProperty Column05 
         EndProperty
         BeginProperty Column06 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   390
      Left            =   5730
      Top             =   3360
      Visible         =   0   'False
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
      RecordSource    =   "select * from ParcVendaCartao where codigoid=null"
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
   Begin MSAdodcLib.Adodc dtLojas 
      Height          =   780
      Left            =   5220
      Top             =   3090
      Visible         =   0   'False
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   1376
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
      RecordSource    =   "select * from Lojas"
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   570
      Left            =   5805
      Top             =   3240
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
      _ExtentY        =   1005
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
      RecordSource    =   "select * from cartoes"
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
   Begin VB.TextBox codvenda 
      DataField       =   "CodigoVenda"
      DataSource      =   "dtVenCartao"
      Height          =   225
      Left            =   2055
      TabIndex        =   23
      Top             =   2760
      Visible         =   0   'False
      Width           =   150
   End
   Begin VB.TextBox codcartao 
      DataField       =   "CodigoCartao"
      DataSource      =   "dtVenCartao"
      Height          =   330
      Left            =   3930
      TabIndex        =   27
      Top             =   2475
      Visible         =   0   'False
      Width           =   1110
   End
   Begin MSAdodcLib.Adodc dtCliente 
      Height          =   780
      Left            =   1905
      Top             =   2145
      Visible         =   0   'False
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   1376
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
      RecordSource    =   "select * from Clientes  where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc Feriados 
      Height          =   780
      Left            =   -60
      Top             =   0
      Visible         =   0   'False
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   1376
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
      RecordSource    =   "select * from Feriado"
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
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "< F9 > - Selecionar Conta"
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   330
      TabIndex        =   26
      Top             =   525
      Width           =   2340
   End
   Begin VB.Label Label4 
      BackColor       =   &H80000007&
      Caption         =   "Vendas do Resumo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   495
      Left            =   690
      TabIndex        =   25
      Top             =   120
      Width           =   3825
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000007&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   720
      Left            =   -285
      TabIndex        =   5
      Top             =   15
      Width           =   12075
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   930
      Left            =   5925
      Top             =   7695
      Width           =   1245
   End
   Begin VB.Label CODIGOLOJA 
      Caption         =   "Label2"
      DataField       =   "codigo"
      DataSource      =   "dtLojas"
      Height          =   345
      Left            =   4200
      TabIndex        =   6
      Top             =   345
      Width           =   1365
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   945
      Left            =   0
      Top             =   7680
      Width           =   7155
   End
End
Attribute VB_Name = "VendasCartao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Buscar_GotFocus()
Buscar.SelStart = 0
Buscar.SelLength = Len(Buscar)
End Sub

Private Sub Buscar_KeyPress(KeyAscii As Integer)
On errror GoTo ERRORO

If KeyAscii = 13 Then
   If Len(Trim(Buscar)) = 0 Then
      FiltroCartao.SetFocus
   End If
End If

Exit Sub
ERRORO:
MsgBox Err.Description

End Sub

Private Sub Buscar_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo SKSJKSDKJ
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
                    
            End If
            If KeyCode >= 32 Then
               With dtVenCartao.Recordset
                    dtVenCartao.RecordSource = "SELECT * FROM VENDASCARTAO WHERE " & Combo1 & " LIKE '" & Buscar & "%' AND LOJA=" & Val(CODIGOLOJA)
                    dtVenCartao.Refresh
                    
                End With
            End If
            Exit Sub
            
SKSJKSDKJ:
            MsgBox Err.Description
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    DataCombo3.SetFocus
    GerarParcelas
End If

End Sub
Private Sub GerarParcelas()
On Error GoTo sksjsk
        dtVenCartao.Recordset.Update
        feriados.Refresh
         With dtParcelas.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                           .Delete
                           .MoveNext
                 Wend
              End If
         End With
         With Cartoes.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 .Find ("codigocartao=" & Val(codcartao))
                 
                 If .EOF Then
                    Exit Sub
                 Else
                    
                    If Check1.Value = 1 Then
                       nPerc = !PercAvista
                    Else
                       nPerc = !PercAprazo
                    End If
                    perc = nPerc
                    interv = !intervalo
                    nTotPar = Val(txtFields(1))
                    nParcela = 1
                    nParcelaNominal = CCur(MaskEdBox2) / nTotPar
                    dDataBase = MaskEdBox1
                    nDiasInt = Cartoes.Recordset!intervalo
                    
                    
                    While nTotPar > 0
                          With dtParcelas.Recordset
                                 
                                .AddNew
                                !codigovenda = Val(codvenda)
                                !parcela = nParcela
                                dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                                DiaUtil = "N"
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                                While DiaUtil = "N"
                                       
                                           feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "dd/mm/yy") & "'"
                                           feriados.Refresh
                                           With feriados.Recordset
                                           If .RecordCount > 0 Then
                                              .MoveFirst
                                           End If
                                                                                      
                                         
                                           
                                           
                                           If .RecordCount > 0 Then
                                              EFeriado = "S"
                                              dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                           Else
                                              EFeriado = "N"
                                           End If
                                           
                                       End With
                                       If Weekday(dDiaVencimento) = 7 Then
                                          dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                          ESabado = "S"
                                       Else
                                          ESabado = "N"
                                       End If
                                       If Weekday(dDiaVencimento) = 1 Then
                                          dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                          EDomingo = "S"
                                       Else
                                          EDomingo = "N"
                                       End If
                                       If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                           DiaUtil = "S"
                                        
                                       End If
                                       ESabado = "N"
                                       EDomingo = "N"
                                       EFeriado = "N"
                                Wend
                                
                                
                                !vencimento = dDiaVencimento
                                !valor = nParcelaNominal
                                
                    
                                !credito = nParcelaNominal - nParcelaNominal * Val(nPerc) / 100
                                .Update
                                nDiasInt = nDiasInt + Cartoes.Recordset!intervalo
                          End With
                          nTotPar = nTotPar - 1
                          nParcela = nParcela + 1
                    Wend
                 End If
              End If
         End With
         
         
         Exit Sub
sksjsk:
         MsgBox Err.Description
         Resume Next
            
End Sub

Private Sub Check1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
   dtVenCartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
   dtVenCartao.Refresh
   dtVenCartao.Recordset.MoveFirst
   If IsNull(dtVenCartao.Recordset!EXPR1) Then
      nCodvenda = 1
   Else
      nCodvenda = dtVenCartao.Recordset!EXPR1 + 1
   End If
   dtVenCartao.RecordSource = "select * from vendascartao where codigovenda=null"
   dtVenCartao.Refresh
   With dtVenCartao.Recordset
        
        
            
                    
                 .AddNew
                 !LOJA = CODIGOLOJA
                 !emissao = Date
                 !valornominal = 0
                 !codigovenda = nCodvenda
                 !NumerodeParcelas = 0
                 Check1.Value = 1
                
                txtFields(0).SetFocus
                
                 
            End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            End If
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
With dtVenCartao.Recordset
 
 nRet = MsgBox("Confirma exclusão do Lançamento ?", vbYesNo, "Cadastro de Grades")
 If nRet = 6 Then
    If .RecordCount > 0 Then
    cmdUpdate_Click
      .Delete
       .MoveNext
       dtVenCartao.Refresh
       If .RecordCount > 0 Then
           
        End If
        
      
    End If
 End If
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_Click()
 On Error GoTo UpdateErr
  With dtVenCartao.Recordset
            If .RecordCount = 0 Then
                Exit Sub
            End If
           nTotal = .RecordCount
           nRegistroatual = .AbsolutePosition
          .Update
         
          .Requery
           
End With
        Exit Sub
UpdateErr:
  MsgBox Err.Description
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub CODIGOLOJA_Change()
            On Error GoTo eroror
            
            dtVenCartao.RecordSource = "SELECT * FROM VENDASCARTAO WHERE LOJA=" & Val(CODIGOLOJA)
            dtVenCartao.Refresh
            
            Exit Sub
eroror:
            MsgBox Err.Description
End Sub

Private Sub codvenda_Change()
On Error GoTo eroror
            
            dtParcelas.RecordSource = "SELECT * from ParcVendaCartao where codigovenda=" & Val(codvenda) & " order by parcela"
            dtParcelas.Refresh
            
            
            
            Exit Sub
eroror:
            MsgBox Err.Description
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(Trim(Combo1)) = 0 Then
       FiltroCartao.SetFocus
    Else
        Buscar.SetFocus
    End If
End If
End Sub

Private Sub Combo1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            End If
End Sub

Private Sub Command1_Click()
            Adminstradoras.Show 1
End Sub

Private Sub Command2_Click()
 dtVenCartao.RecordSource = "SELECT * from vendascartao where loja=" & Val(CODIGOLOJA)
            dtVenCartao.Refresh
            dtVenCartao.Recordset.MoveFirst
End Sub

Private Sub Command3_Click()
            cadlojas.Show 1
End Sub

Private Sub Command4_Click()
RelatoriosCartao.Show 1
End Sub

Private Sub DataCombo1_Change()
            On Error GoTo eroror
            
            'dtVenCartao.RecordSource = "SELECT * from vendascartao where loja=" & Val(CODIGOLOJA)
            'dtVenCartao.Refresh
            
            
            
            Exit Sub
eroror:
            MsgBox Err.Description
            
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdAdd.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo rkrkjd
If Len(Trim(DataCombo1)) > 0 Then
   With dtLojas.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          .Find ("NOME='" & Trim(DataCombo1) & "'")
          If Not .EOF Then
             CODIGOLOJA = !codigo
          Else
              MsgBox "Nao achei a Loja", vbCritical
              DataCombo1.SetFocus
          End If
       End If
       
   End With
Else
    MsgBox "É necessário escolher a Loja ", vbCritical
    DataCombo1.SetFocus
End If
Exit Sub
rkrkjd:
MsgBox Err.Description
End Sub

Private Sub DataCombo2_GotFocus()
Cartoes.Refresh
 

End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    MaskEdBox2.SetFocus
End If
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DataCombo2_LostFocus()
             On Error GoTo erorork
             
             With Cartoes.Recordset
                  If .RecordCount > 0 Then
                     .MoveFirst
                     If DataCombo2 Like "*#*" Then
                        ncodigoCartao = DataCombo2
                        .Find ("codigocartao='" & Trim(DataCombo2) & "'")
                        
                     Else
                        .Find ("nome='" & Trim(DataCombo2) & "'")

                     End If
                     
                     If .EOF Then
                        MsgBox "Não achou cartão de crédito"
                        DataCombo2 = ""
                        DataCombo2.SetFocus
                     Else
                         If DataCombo2 Like "*#*" Then
                            DataCombo2 = "!nome"
                            codcartao = ncodigoCartao
                         Else
                            codcartao = !codigocartao
                         End If
                         
                          
                          
                     End If
                  End If
             End With
             'cmdUpdate_Click
             Exit Sub
erorork:
             MsgBox Err.Description
End Sub

Private Sub DataCombo3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdUpdate.SetFocus
End If
End Sub

Private Sub DataCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
On Error GoTo oeooro
If KeyAscii = 13 Then
     
    If Len(Trim(FiltroCartao)) > 0 Then
       dtVenCartao.RecordSource = "select * from VendasCartao where emissao>=" & Format(datai, "dd/nn/yy") & " and emissao <=" & Format(dataf, "dd/mm/yy") & " and nomecartao='" & FiltroCartao & "' and loja=" & Val(CODIGOLOJA)
    Else
       dtVenCartao.RecordSource = "select * from VendasCartao where emissao>=" & Format(datai, "dd/mm/yy") & " and emissao <=" & Format(dataf, "dd/mm/yy") & " and loja=" & Val(CODIGOLOJA)
    End If
    dtVenCartao.Refresh
        
End If
Exit Sub
oeooro:
MsgBox Err.Description
End Sub

Private Sub dataf_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            End If
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo erooroir
If KeyAscii = 13 Then
     
    
    If DataGrid1.Col = 3 Then
        SendKeys "{down}" + "{home}" + "{right}"
    ElseIf DataGrid1.Col < 3 Then
           SendKeys "{right}"
    End If
          
    
       
End If
Exit Sub
erooroir:
MsgBox Err.Description
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sjhdsdj:

If KeyCode = 13 Then
     
       With dtParcelas.Recordset
       
      
            !credito = !valor - (!valor * (Val(perc) / 100))
            
            .Update
            
                           
       End With
       dtParcelas.Refresh
       If dtParcelas.Recordset.RecordCount > 0 Then
         dtParcelas.Recordset.MoveFirst
       End If
        
End If
Exit Sub
sjhdsdj:
MsgBox Err.Description
End Sub

Private Sub DataGrid2_GotFocus()
On Error GoTo sdkjasdks
         
         
         
         Exit Sub
sdkjasdks:
            MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyPress(KeyAscii As Integer)
On Error GoTo erooroir
If KeyAscii = 13 Then
    
    With Cartao.Recordset
         .Update
          
       
    
       
    
    End With
    If DataGrid2.Col = 3 Then
        SendKeys "{down}" + "{home}" + "{right}"
    ElseIf DataGrid2.Col < 3 Then
           
           SendKeys "{right}"
          
    
       
        
       
    End If
End If
Exit Sub
erooroir:
MsgBox Err.Description
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DataGrid2_OnAddNew()
On Error GoTo erroaidasd
            Cartao.Recordset!codigoadm = Val(txtFields(0))
            
            Exit Sub
erroaidasd:
            MsgBox Err.Description
End Sub

Private Sub dtAdm_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
With dtAdm.Recordset
     If .AbsolutePosition > 0 Then
         dtAdm.Caption = "Registro " & dtAdm.Recordset.AbsolutePosition
     End If
End With
End Sub

Private Sub DataList1_Click()

End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
            dataf.SetFocus
        End If
End Sub

Private Sub datai_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            End If
End Sub

Private Sub FiltroCartao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(Trim(FiltroCartao)) > 0 Then
            
         dtVenCartao.RecordSource = "SELECT * from vendascartao where nomecartao='" & FiltroCartao & "' and loja =" & Val(CODIGOLOJA)
          
          dtVenCartao.Refresh
          
    End If
    datai.SetFocus
End If
End Sub

Private Sub FiltroCartao_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            End If
End Sub

Private Sub Form_Activate()
On Error GoTo eroro
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If


            DataCombo1.SetFocus
            With dtLojas.Recordset
                 If .RecordCount > 0 Then
                    '.MoveFirst
                    'DataCombo1 = !Nome
                    'DataCombo1_Change
                    
                 End If
            End With
            feriados.Refresh
            dtVenCartao.RecordSource = "select * from VendasCartao where codigovenda=null"
            dtVenCartao.Refresh
            
            Exit Sub
eroro:
            MsgBox Err.Description
            
End Sub

Private Sub MaskEdBox1_GotFocus()

MaskEdBox1.Mask = "99/99/99"
MaskEdBox1.SelStart = 0
MaskEdBox1.SelLength = Len(MaskEdBox1)

End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    DataCombo2.SetFocus
End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""

End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.SelStart = 0
MaskEdBox2.SelLength = Len(Trim(MaskEdBox2))

End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtFields(1).SetFocus
End If
End Sub

Private Sub MaskEdBox2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF9 Then
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub txtFields_Change(Index As Integer)
            If Index = 0 Then
                
            End If
            
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
If Index = 1 Then
    txtFields(Index).SelStart = 0
    txtFields(Index).SelLength = 8
End If
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eroror
If KeyAscii = 13 Then
    If Index = 0 Then
       MaskEdBox1.SetFocus
    ElseIf Index = 1 Then
            If Val(txtFields(1)) = 0 Then
               With dtParcelas.Recordset
                    If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                             .Delete
                             .MoveNext
                        Wend
                    End If
               End With
            Else
               Check1.SetFocus
            End If
            
       
    End If
End If
Exit Sub
eroror:
MsgBox Err.Description
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Combo1.SetFocus
            ElseIf KeyCode = vbKeyF5 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF9 Then
            
                   DataCombo1.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub
