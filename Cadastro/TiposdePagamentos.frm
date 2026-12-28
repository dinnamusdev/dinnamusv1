VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form TiposdePagamentos 
   BackColor       =   &H00DDEEF2&
   Caption         =   "Tipos de Pagamentos"
   ClientHeight    =   7800
   ClientLeft      =   4170
   ClientTop       =   2745
   ClientWidth     =   8805
   Icon            =   "TiposdePagamentos.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   8805
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      DataField       =   "acrescimo"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Index           =   2
      Left            =   3045
      MaxLength       =   3
      TabIndex        =   10
      Top             =   7095
      Width           =   720
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00DDEEF2&
      Caption         =   "&Usar CNFV no Cupom Fiscal"
      DataField       =   "usarcnfv"
      DataSource      =   "datPrimaryRs"
      Height          =   255
      Left            =   60
      TabIndex        =   9
      Top             =   6705
      Width           =   2535
   End
   Begin VB.Frame DetalheForma 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Detalhes da Forma de Pagto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   3885
      TabIndex        =   26
      Top             =   6045
      Width           =   3420
      Begin VB.TextBox Text3 
         DataField       =   "juros"
         DataSource      =   "datPrimaryRs"
         Height          =   285
         Left            =   2625
         MaxLength       =   2
         TabIndex        =   36
         Top             =   960
         Width           =   435
      End
      Begin VB.TextBox Text4 
         DataField       =   "Intervalo"
         DataSource      =   "datPrimaryRs"
         Height          =   285
         Left            =   2610
         MaxLength       =   2
         TabIndex        =   11
         Top             =   555
         Width           =   435
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDEEF2&
         Caption         =   "Quant. Parcelas Automatica."
         Height          =   195
         Index           =   10
         Left            =   120
         TabIndex        =   37
         Top             =   1005
         Width           =   2025
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDEEF2&
         Caption         =   "Intervalo de dias entre as Parcelas"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   27
         Top             =   600
         Width           =   2445
      End
   End
   Begin VB.ComboBox cbLetra 
      BackColor       =   &H00FFFFFF&
      DataField       =   "letra"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      ItemData        =   "TiposdePagamentos.frx":1CFA
      Left            =   3030
      List            =   "TiposdePagamentos.frx":1D4C
      TabIndex        =   34
      Top             =   5678
      Width           =   765
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo - F2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   7560
      Picture         =   "TiposdePagamentos.frx":1D9E
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   660
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   7575
      Picture         =   "TiposdePagamentos.frx":295D
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   2175
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
      Height          =   765
      Left            =   7560
      Picture         =   "TiposdePagamentos.frx":33D1
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   3690
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   7560
      Picture         =   "TiposdePagamentos.frx":4047
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   5175
      Width           =   1095
   End
   Begin VB.CheckBox ckBloqueado 
      BackColor       =   &H00DDEEF2&
      Caption         =   "&Bloquear Forma de Pagamento"
      DataField       =   "Bloqueado"
      DataSource      =   "datPrimaryRs"
      Height          =   255
      Left            =   4800
      TabIndex        =   28
      Top             =   2858
      Width           =   2535
   End
   Begin VB.TextBox Text1 
      DataField       =   "UtilizaCheque"
      DataSource      =   "datPrimaryRs"
      Height          =   285
      Index           =   4
      Left            =   7725
      MaxLength       =   1
      TabIndex        =   8
      Text            =   "N"
      Top             =   7920
      Width           =   720
   End
   Begin VB.TextBox Text1 
      DataField       =   "tef"
      DataSource      =   "datPrimaryRs"
      Height          =   285
      Index           =   3
      Left            =   3075
      MaxLength       =   1
      TabIndex        =   7
      Top             =   6262
      Width           =   720
   End
   Begin VB.Frame cartaoselecionado 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Informe o Cartao de Credito"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   3840
      TabIndex        =   19
      Top             =   3885
      Width           =   3435
      Begin VB.TextBox Text2 
         DataField       =   "avista"
         DataSource      =   "datPrimaryRs"
         Height          =   285
         Left            =   2895
         MaxLength       =   1
         TabIndex        =   6
         Top             =   600
         Width           =   435
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "TiposdePagamentos.frx":4C49
         DataField       =   "nomecartao"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   45
         TabIndex        =   5
         Top             =   285
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ListField       =   "Nome"
         BoundColumn     =   "Nome"
         Text            =   ""
      End
      Begin VB.Label Label4 
         BackColor       =   &H00DDEEF2&
         Caption         =   "Usa Perc. de Juros Avista (S/N)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   60
         TabIndex        =   20
         Top             =   630
         Width           =   2790
      End
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "TiposdePagamentos.frx":4C5E
      Height          =   315
      Left            =   1125
      TabIndex        =   2
      Top             =   3968
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "descricao"
      Text            =   ""
   End
   Begin VB.TextBox Text1 
      DataField       =   "Descricao"
      DataSource      =   "datPrimaryRs"
      Height          =   285
      Index           =   1
      Left            =   1125
      TabIndex        =   1
      Top             =   3413
      Width           =   6180
   End
   Begin VB.TextBox Text1 
      DataField       =   "Codigo"
      DataSource      =   "datPrimaryRs"
      Height          =   285
      Index           =   0
      Left            =   1125
      TabIndex        =   0
      Top             =   2843
      Width           =   1215
   End
   Begin VB.ComboBox Combo2 
      BackColor       =   &H00FFFFFF&
      DataField       =   "DESTINO"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      ItemData        =   "TiposdePagamentos.frx":4C73
      Left            =   1110
      List            =   "TiposdePagamentos.frx":4CA1
      TabIndex        =   4
      Top             =   5108
      Width           =   2685
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00FFFFFF&
      DataField       =   "tipodoc"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      ItemData        =   "TiposdePagamentos.frx":4D8E
      Left            =   1125
      List            =   "TiposdePagamentos.frx":4DA1
      TabIndex        =   3
      Top             =   4538
      Width           =   2685
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "TiposdePagamentos.frx":4DE1
      Height          =   2670
      Left            =   90
      TabIndex        =   12
      Top             =   105
      Width           =   7300
      _ExtentX        =   12885
      _ExtentY        =   4710
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14286847
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   5685,166
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   1320
      Top             =   1440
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
   Begin MSAdodcLib.Adodc data1 
      Height          =   375
      Left            =   3585
      Top             =   1440
      Width           =   1455
      _ExtentX        =   2566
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
      RecordSource    =   "select * from tabparcpagto"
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
   Begin VB.TextBox codpag 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryRs"
      Height          =   285
      Left            =   3255
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   1920
      Visible         =   0   'False
      Width           =   720
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   4080
      Top             =   1440
      Visible         =   0   'False
      Width           =   2385
      _ExtentX        =   4207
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
      RecordSource    =   "select * from Cartoes order by nome"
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
   Begin MSAdodcLib.Adodc contas 
      Height          =   330
      Left            =   5385
      Top             =   1605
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
      RecordSource    =   "select * from planodecontas where 1>2"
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
   Begin VB.Frame GParcelas 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Gerenciador de Parcelas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2775
      Left            =   3165
      TabIndex        =   24
      Top             =   195
      Visible         =   0   'False
      Width           =   3240
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "TiposdePagamentos.frx":4DFC
         Height          =   2205
         Left            =   120
         TabIndex        =   25
         Top             =   360
         Width           =   3000
         _ExtentX        =   5292
         _ExtentY        =   3889
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   14286847
         HeadLines       =   1
         RowHeight       =   15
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
            DataField       =   "parcela"
            Caption         =   "Parcela"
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
            DataField       =   "percentual"
            Caption         =   "Percentual"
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
            DataField       =   "dias"
            Caption         =   "Dias"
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
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   780,095
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   1035,213
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   585,071
            EndProperty
         EndProperty
      End
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "% Acrescimo na Venda"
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
      Index           =   8
      Left            =   60
      TabIndex        =   35
      Top             =   7155
      Width           =   1725
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   7605
      Left            =   7470
      TabIndex        =   33
      Top             =   120
      Width           =   1260
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Utilizar Gerenciador de Parcelas (S/N)"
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
      Index           =   7
      Left            =   4740
      TabIndex        =   23
      Top             =   7965
      Visible         =   0   'False
      Width           =   2745
   End
   Begin VB.Label Label3 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Forma de Pagto Aciona o Gerenciador Padrão-TEF(S/N)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Index           =   6
      Left            =   75
      TabIndex        =   22
      Top             =   6187
      Width           =   3240
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Identificador do ECF p/ Forma de Pagto"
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
      Index           =   5
      Left            =   75
      TabIndex        =   21
      Top             =   5730
      Width           =   2790
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Destino "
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
      Index           =   4
      Left            =   75
      TabIndex        =   18
      Top             =   5160
      Width           =   585
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Doc. Emitido"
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
      Index           =   3
      Left            =   75
      TabIndex        =   17
      Top             =   4590
      Width           =   870
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Conta Caixa"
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
      Index           =   2
      Left            =   75
      TabIndex        =   16
      Top             =   4020
      Width           =   870
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Descrição"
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
      Index           =   1
      Left            =   75
      TabIndex        =   15
      Top             =   3450
      Width           =   735
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDEEF2&
      Caption         =   "Codigo"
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
      Index           =   0
      Left            =   75
      TabIndex        =   14
      Top             =   2880
      Width           =   495
   End
End
Attribute VB_Name = "TiposdePagamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cNaoFaz As String

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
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

Private Sub cbLetra_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
KeyCode = 0
End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)
If KeyAscii - 13 Then SendKeys "{tab}"
End Sub

Private Sub ckBloqueado_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
  
                 cAtual = datPrimaryRs.RecordSource
                 
                 
                 
                 cNaoFaz = "S"
                 'datPrimaryRs.RecordSource = "select max(codigo) as MaiorCodigo from tiposdepagamentos where loja=" & RetornaCodigoLojaMatriz
                 'datPrimaryRs.Refresh
                 
                 nnovocodigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "tiposdepagamentos")
                 'datPrimaryRs.RecordSource = cAtual
                 'datPrimaryRs.Refresh
                 
            With datPrimaryRs.Recordset
                 .AddNew
                 !Codigo = nnovocodigo
                 !ChaveUnica = !Codigo
                 !loja = RetornaCodigoLojaMatriz
                 !UtilizaCheque = "N"
                 .Update
                 
                 Text1(0).SetFocus
            End With
            Text1_Change 4
            datPrimaryRs.Refresh
            datPrimaryRs.Recordset.MoveLast
            DataCombo2 = ""
  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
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

Private Sub cmdClose_Click()
Unload Me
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

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
   With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    nRet = MsgBox("Confirma exclusão do tipo de Pagamento?", vbYesNo, "Tipos de Pagamento")
                    If nRet = 6 Then
                      If VerificarSePodeExcluirForma(Text1(0)) Then
                        .Delete
                        .MoveNext
                      Else
                          MsgBox "Existem registros de venda realizados nesta forma de pagamento", vbInformation
                      End If
                    End If
                 End If
            End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub
Private Function VerificarSePodeExcluirForma(cCodForma As String) As Boolean
On Error GoTo skdjskjk


If cnConexaoUniversal.Execute("select 1 from dadosorc do inner join pagtoorc po on po.codigo=do.codigo where po.codforma='" & cCodForma & "'").RecordCount = 0 Then
   VerificarSePodeExcluirForma = True
End If

Exit Function
skdjskjk:
MsgBox Err.Description
End Function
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

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    With datPrimaryRs.Recordset
              nTotal = .RecordCount
           nRegistroAtual = .AbsolutePosition
          .Update
         
          .Requery
          If nTotal = nRegistroAtual Then
             .MoveLast
          Else
             
             
             .Move nRegistroAtual - 1, 1
          End If
            End With
           ' Data1.Recordset.Update
            
  Exit Sub
UpdateErr:
  MsgBox Err.Description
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

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               Data1.RecordSource = "select * from  TabparcPagto where codigo='" & datPrimaryRs.Recordset!Codigo & "'"
               Data1.Refresh
            End If
End Sub

Private Sub codpag_Change()
   Data1.RecordSource = "select * from  TabparcPagto where codigo=" & Val(codpag)
            Data1.Refresh
End Sub

Private Sub Combo1_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Combo1_LostFocus()
          ' datPrimaryRs.Recordset!tipodoc = Combo1
End Sub

Sub OcultaCampos_Condicional(bSituacao As Boolean, nTipoForma As Integer)
On Error Resume Next

Label3(6).Visible = bSituacao
'Label3(7).Visible = bSituacao
Text1(3).Visible = bSituacao
'Text1(4).Visible = bSituacao
If nTipoForma = 1 Then
   'DetalheForma.Visible = True
   'GParcelas.Visible = False
ElseIf nTipoForma = 2 Then
   'DetalheForma.Visible = False
   'GParcelas.Visible = True
Else
   'DetalheForma.Visible = bSituacao
   'GParcelas.Visible = bSituacao
End If


End Sub

Private Sub Combo2_Change()
On Error GoTo dkfjdkjk


If Len(Trim(Combo2)) > 0 Then
   If Combo2 = "** CONDICIONAL **" Or Combo2 = "** FATURADA **" Then
       Text1(4) = "S"
       OcultaCampos_Condicional False, 0
   Else
        If Text1(4) = "S" Then
           OcultaCampos_Condicional True, 2
        Else
           OcultaCampos_Condicional True, 1
        End If
        If Trim(Combo2) = "Cartao de Credito" Then
           cartaoselecionado.Visible = True
        Else
           cartaoselecionado.Visible = False
        End If
   End If
Else
    cartaoselecionado.Visible = False
End If


Exit Sub
dkfjdkjk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Combo2_Click()
Combo2_Change
End Sub

Private Sub Combo2_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        If Len(Trim(Combo2)) > 0 Then
           If Trim(Combo2) = "Cartao de Credito" Then
              cartaoselecionado.Visible = True
           Else
              cartaoselecionado.Visible = False
           End If
        Else
            cartaoselecionado.Visible = False
        End If
    End If
    Atalhos KeyCode, Shift
End Sub

Private Sub Combo2_LostFocus()
On Error Resume Next
If datPrimaryRs.Recordset.AbsolutePosition > 0 Then datPrimaryRs.Recordset!destino = Combo2
End Sub

Private Sub DataCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataCombo1_LostFocus()
 On errror GoTo sjsjhs
 
 With Adodc1.Recordset
      .MoveFirst
      .Find ("nome='" & DataCombo1 & "'")
      If .EOF Then
         MsgBox "Não achei o cartao"
         datPrimaryRs.Recordset!Cartao = 0
      Else
         datPrimaryRs.Recordset!Cartao = !codigocartao
         datPrimaryRs.Recordset!nomecartao = DataCombo1
         
      End If
 End With
 
 Exit Sub
 
sjsjhs:
 MsgBox Err.Description
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataCombo2_LostFocus()
On Error GoTo dkjdkj

   With datPrimaryRs.Recordset
        If .AbsolutePosition > 0 Then
           If Len(Trim(DataCombo2)) > 0 Then
              With contas.Recordset
                   If .RecordCount > 0 Then
                      .MoveFirst
                      .Find ("DESCRICAO='" & DataCombo2 & "'")
                      If .EOF Then
                         MsgBox "Conta não cadastrada", vbExclamation
                      Else
                         datPrimaryRs.Recordset!grupoforma = !Conta
                         datPrimaryRs.Recordset.Update
                      End If
                   End If
              End With
           Else
              MsgBox "Informe um conta Caixa", vbExclamation
           End If
        End If
   End With


Exit Sub
dkjdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_GotFocus()
On Error GoTo fsdkjf
           
             Me.KeyPreview = False
            With Data1.Recordset
                 If .RecordCount = 0 Then
                    .AddNew
                    !Codigo = Val(codpag)
                    !idunico = GerarNovoCodigoTabela(Data1.ConnectionString, "TabparcPagto")
                   .Update
                 End If
                 'Data1.Refresh
                 .MoveFirst
            End With
            
            
            
            Exit Sub
fsdkjf:
            MsgBox Err.Description
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If DataGrid1.Col <= 1 Then
       SendKeys "{right}"
    Else
       SendKeys "{down}" + "{home}"
    End If
End If
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid1_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub DataGrid1_OnAddNew()
On Error GoTo jdkdk
            Data1.Recordset!idunico = GerarNovoCodigoTabela(Data1.ConnectionString, "TabparcPagto")
            Data1.Recordset!Codigo = Val(codpag)
            
            Exit Sub
jdkdk:
            MsgBox Err.Description
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       If DBGRID1.Col >= 0 And DBGRID1.Col <= 6 Then
          SendKeys "{right}"
       Else
          DataGrid1.SetFocus
       End If
    End If
    Atalhos KeyCode, Shift
End Sub

Private Sub DBGrid2_OnAddNew()
            Data1.Recordset!Codigo = datPrimaryRs.Recordset!ChaveUnica
End Sub

Private Sub dbgrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Erro

If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    If cNaoFaz <> "S" Then
    If IsNull(datPrimaryRs.Recordset!UtilizaCheque) = True Or datPrimaryRs.Recordset!UtilizaCheque = Empty Then
        Text1(4).Text = "S"
    End If
    Else
        cNaoFaz = ""
    End If
    If ckBloqueado.Value = 2 Then
        ckBloqueado.Value = 0
    End If
End If
Exit Sub
Erro:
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
    DBGRID1.SetFocus
    datPrimaryRs.RecordSource = "select * from tiposdepagamentos where loja=" & RetornaCodigoLojaMatriz
    datPrimaryRs.Refresh
    Data1.RecordSource = "select * from  TabparcPagto where codigo=" & Val(codpag)
    Data1.Refresh
    contas.RecordSource = "select * from planodecontas where loja=" & RetornaCodigoLojaMatriz & " and conta like '1.%'"
    contas.Refresh
    AbrirConexaoUniversal True
            
End Sub


Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
TerminaConexao , True
End Sub

Private Sub Text1_Change(Index As Integer)
On Error GoTo dskjdfdkj
If Index = 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    
      contas.RecordSource = "select * from planodecontas where loja=" & RetornaCodigoLojaMatriz & " and conta like '1.%'"
      contas.Refresh
    
   With contas.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           .Find ("conta='" & datPrimaryRs.Recordset!grupoforma & "'")
           If Not .EOF Then
              DataCombo2 = !descricao
           End If
        End If
   End With
End If
If Len(Trim(Text1(4))) > 0 Then
  ' If UCase(Text1(4)) = "S" Then
  '    GParcelas.Visible = True
  '    DetalheForma.Visible = False
  ' ElseIf UCase(Text1(4)) = "N" Then
  '     GParcelas.Visible = False
  '     DetalheForma.Visible = True
  ' ElseIf Not UCase(Text1(4)) Like "[SN]" Then
  '     MsgBox "Opcao Invalida - Digite (S/N)", vbExclamation
  '     Text1(4) = ""
  ' End If
Else
    'GParcelas.Visible = True
    'DetalheForma.Visible = False
    
End If
If Len(Trim(Text1(3))) > 0 Then
If Not UCase(Text1(3)) Like "[SN]" Then
   MsgBox "Opcao Invalida - Digite (S/N)", vbExclamation
   Text1(3) = ""
End If
End If





Exit Sub
dskjdfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Text2_Change()
If Len(Trim(Text2)) > 0 Then
If Not UCase(Text2) Like "[SN]" Then
   MsgBox "Opcao Invalida - Digite (S/N)", vbExclamation
   Text2 = ""
End If
End If
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub

Private Sub Text4_KeyUp(KeyCode As Integer, Shift As Integer)
Atalhos KeyCode, Shift
End Sub
