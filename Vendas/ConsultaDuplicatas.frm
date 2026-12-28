VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form ConsultaDuplicatas 
   BackColor       =   &H00404040&
   Caption         =   "Ficha Financeira do Cliente"
   ClientHeight    =   8235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7980
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   7980
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   8025
      Left            =   75
      TabIndex        =   0
      Top             =   135
      Width           =   7845
      _ExtentX        =   13838
      _ExtentY        =   14155
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Duplicatas e Carteira"
      TabPicture(0)   =   "ConsultaDuplicatas.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label18"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label15"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label3"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label4"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label5"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label6"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label7"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label8"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label14"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label10"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label9"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label16"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "nome"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label17"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label13"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label19"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label20"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "mskLimiteDisponivel"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "mskLimiteUtlizado"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtfields(2)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Impressora"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "qtavencer"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "MaskEdBox6"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "totalgeral"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "qtvencidos"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "totalavencer"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "previsao"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "totalpagto"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "valorfinal"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "juros"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "ARECEBER"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "DataGrid1"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "dias"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "Command1"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Command2"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "mskLimiteMensal"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).ControlCount=   38
      TabCaption(1)   =   "Cheques"
      TabPicture(1)   =   "ConsultaDuplicatas.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtDadosRecibo"
      Tab(1).Control(1)=   "cmdRecibo"
      Tab(1).Control(2)=   "txtIDCheque"
      Tab(1).Control(3)=   "dbOcorrencias"
      Tab(1).Control(4)=   "dbgCheques"
      Tab(1).Control(5)=   "dbgSituacaoCheques"
      Tab(1).Control(6)=   "AdoCheques"
      Tab(1).Control(7)=   "AdoSituacao"
      Tab(1).Control(8)=   "adoOcorrencias"
      Tab(1).Control(9)=   "Label21"
      Tab(1).Control(10)=   "Label12"
      Tab(1).Control(11)=   "Label11"
      Tab(1).ControlCount=   12
      Begin VB.TextBox txtDadosRecibo 
         Height          =   930
         Left            =   -74970
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   44
         Top             =   7005
         Width           =   5310
      End
      Begin VB.CommandButton cmdRecibo 
         Caption         =   "Recibo de Pagto Cheque."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69600
         TabIndex        =   43
         Top             =   7545
         Width           =   2370
      End
      Begin MSMask.MaskEdBox mskLimiteMensal 
         Height          =   360
         Left            =   2220
         TabIndex        =   38
         Top             =   915
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   635
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   12582912
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtIDCheque 
         DataField       =   "chaveid"
         DataSource      =   "AdoCheques"
         Height          =   285
         Left            =   -70650
         TabIndex        =   35
         Top             =   180
         Visible         =   0   'False
         Width           =   375
      End
      Begin MSDataListLib.DataCombo dbOcorrencias 
         Bindings        =   "ConsultaDuplicatas.frx":0038
         Height          =   315
         Left            =   -70275
         TabIndex        =   34
         Top             =   465
         Width           =   3030
         _ExtentX        =   5345
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         BoundColumn     =   "Codigo"
         Text            =   ""
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Extrato"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   1845
         Picture         =   "ConsultaDuplicatas.frx":0052
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   7050
         Width           =   1455
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Liberar Venda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   135
         Picture         =   "ConsultaDuplicatas.frx":06BC
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   7050
         Width           =   1455
      End
      Begin MSMask.MaskEdBox dias 
         Height          =   375
         Left            =   2340
         TabIndex        =   4
         Top             =   5550
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "ConsultaDuplicatas.frx":0AFE
         Height          =   2265
         Left            =   75
         TabIndex        =   5
         Top             =   1710
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   3995
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "titulo"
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
         BeginProperty Column01 
            DataField       =   "digito"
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
         BeginProperty Column02 
            DataField       =   "valorrestante"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "emissao"
            Caption         =   "Emissão"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "dataresto"
            Caption         =   "Vencimento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "detalhe"
            Caption         =   "Situação"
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
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               ColumnWidth     =   1409,953
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1289,764
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1379,906
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   989,858
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc ARECEBER 
         Height          =   330
         Left            =   4035
         Top             =   3150
         Width           =   1770
         _ExtentX        =   3122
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM ARECEBER WHERE CODIGO = NULL"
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
      Begin MSMask.MaskEdBox juros 
         Height          =   345
         Left            =   3720
         TabIndex        =   6
         Top             =   5565
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox valorfinal 
         Height          =   345
         Left            =   6315
         TabIndex        =   7
         Top             =   5565
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   609
         _Version        =   393216
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalpagto 
         Height          =   495
         Left            =   5325
         TabIndex        =   8
         Top             =   6285
         Width           =   2310
         _ExtentX        =   4075
         _ExtentY        =   873
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox previsao 
         Height          =   345
         Left            =   1890
         TabIndex        =   9
         Top             =   6210
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   609
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalavencer 
         Height          =   495
         Left            =   5460
         TabIndex        =   10
         Top             =   4515
         Width           =   2190
         _ExtentX        =   3863
         _ExtentY        =   873
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox qtvencidos 
         Height          =   375
         Left            =   525
         TabIndex        =   11
         Top             =   5550
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox totalgeral 
         Height          =   495
         Left            =   5445
         TabIndex        =   12
         Top             =   7035
         Width           =   2310
         _ExtentX        =   4075
         _ExtentY        =   873
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;(R$#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox6 
         DataField       =   "CODIGO"
         DataSource      =   "ARECEBER"
         Height          =   375
         Left            =   2175
         TabIndex        =   13
         Top             =   3135
         Visible         =   0   'False
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox qtavencer 
         Height          =   375
         Left            =   705
         TabIndex        =   14
         Top             =   4575
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSComDlg.CommonDialog Impressora 
         Left            =   165
         Top             =   3480
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid dbgCheques 
         Bindings        =   "ConsultaDuplicatas.frx":0B15
         Height          =   3975
         Left            =   -74940
         TabIndex        =   31
         Top             =   855
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   7011
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "Banco"
            Caption         =   "Banco"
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
            DataField       =   "agencia1"
            Caption         =   "Agencia"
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
            DataField       =   "Conta"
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
            DataField       =   "numerocheque"
            Caption         =   "No.Cheque"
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
            DataField       =   "valor"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "emissao"
            Caption         =   "Emissão"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "depositar"
            Caption         =   "Vencimento"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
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
               ColumnWidth     =   629,858
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   840,189
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1260,284
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1170,142
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnWidth     =   1019,906
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1094,74
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1124,787
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgSituacaoCheques 
         Bindings        =   "ConsultaDuplicatas.frx":0B2E
         Height          =   1710
         Left            =   -74970
         TabIndex        =   33
         Top             =   5220
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   3016
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   14810879
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "codsituacao1"
            Caption         =   "Cod. Situação"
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
            DataField       =   "nomesituacao"
            Caption         =   "Situação"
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
            DataField       =   "data"
            Caption         =   "Data"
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
            DataField       =   "obs"
            Caption         =   "Obs"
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
               ColumnWidth     =   480,189
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2729,764
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1154,835
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2715,024
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc AdoCheques 
         Height          =   330
         Left            =   -73185
         Top             =   6150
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM CHEQUES WHERE 1>2"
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
      Begin MSAdodcLib.Adodc AdoSituacao 
         Height          =   330
         Left            =   -73245
         Top             =   4155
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM SITUACAOCH"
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
      Begin VB.TextBox txtfields 
         Height          =   330
         Index           =   2
         Left            =   2205
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   2850
         Visible         =   0   'False
         Width           =   900
      End
      Begin MSMask.MaskEdBox mskLimiteUtlizado 
         Height          =   360
         Left            =   6465
         TabIndex        =   40
         Top             =   915
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   635
         _Version        =   393216
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskLimiteDisponivel 
         Height          =   360
         Left            =   2220
         TabIndex        =   42
         Top             =   1320
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   635
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   12582912
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSAdodcLib.Adodc adoOcorrencias 
         Height          =   330
         Left            =   -73425
         Top             =   6270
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
         Connect         =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM MOVISITUCH WHERE 1>2"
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
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         Caption         =   "<<  Cheques Selecionados [ Enter ] - Seleciona"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   -69570
         TabIndex        =   45
         Top             =   7095
         Width           =   2325
      End
      Begin VB.Label Label20 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Limite Disponível"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   75
         TabIndex        =   41
         Top             =   1320
         Width           =   2130
      End
      Begin VB.Label Label19 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Limite Utilizado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   3585
         TabIndex        =   39
         Top             =   915
         Width           =   2880
      End
      Begin VB.Label Label13 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Limite Mensal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   90
         TabIndex        =   37
         Top             =   915
         Width           =   2130
      End
      Begin VB.Label Label12 
         Caption         =   "HISTORICO DO CHEQUE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   -74925
         TabIndex        =   36
         Top             =   4860
         Width           =   5115
      End
      Begin VB.Label Label11 
         Caption         =   "Relação de Cheques Recebidos do Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   -74910
         TabIndex        =   32
         Top             =   495
         Width           =   7350
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Total Geral"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3930
         TabIndex        =   30
         Top             =   7245
         Width           =   1230
      End
      Begin VB.Label nome 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   405
         Left            =   960
         TabIndex        =   29
         Top             =   435
         Width           =   6780
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "QT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   195
         TabIndex        =   28
         Top             =   5610
         Width           =   330
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Qt."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   270
         TabIndex        =   27
         Top             =   4605
         Width           =   375
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   " Total A Vencer"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   3330
         TabIndex        =   26
         Top             =   4605
         Width           =   1875
      End
      Begin VB.Label Label14 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Cálculos dos Documentos a Vencer"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   1785
         TabIndex        =   25
         Top             =   4065
         Width           =   4350
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Previsão Pgto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   240
         Left            =   210
         TabIndex        =   24
         Top             =   6255
         Width           =   1485
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   " Total em Atraso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   5325
         TabIndex        =   23
         Top             =   5985
         Width           =   1995
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor  Final"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   5115
         TabIndex        =   22
         Top             =   5595
         Width           =   1200
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Juros"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3135
         TabIndex        =   21
         Top             =   5610
         Width           =   585
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         Caption         =   "Atraso/Dias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   1095
         TabIndex        =   20
         Top             =   5610
         Width           =   1245
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Situação dos Documentos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   1785
         TabIndex        =   19
         Top             =   5115
         Width           =   4350
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1455
         Left            =   60
         TabIndex        =   18
         Top             =   5400
         Width           =   7740
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   150
         TabIndex        =   17
         Top             =   435
         Width           =   945
      End
      Begin VB.Label Label15 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   630
         Left            =   90
         TabIndex        =   16
         Top             =   4440
         Width           =   7695
      End
      Begin VB.Label Label18 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   75
         TabIndex        =   15
         Top             =   420
         Width           =   7695
      End
   End
End
Attribute VB_Name = "ConsultaDuplicatas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cForm As String
Public nCodigoClienteLiberar As Double
Public nNumeroVendaLiberar As Double
Public cNumeroCliente As String
Public cCodigoCartao As String
Public nLimiteTotal As Currency
Public bPodeTentarLiberar As Boolean
Public bPodeTentarLiberarVendaCredAtraso As Boolean
Public cNaoFaz As String
Public LiberadoDesconto As String
Public CodigoOperacao As String

Private Sub cmdRecibo_Click()
On Error GoTo skdjskj

frmReciboCheque.txtCheques = txtDadosRecibo
frmReciboCheque.mskData = date
frmReciboCheque.txtCliente = nome
If cForm = "" Then
    frmReciboCheque.txtCodCliente = Orcamento.txtFields(2)
 
End If
frmReciboCheque.Show 1



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
On Error GoTo dksdkjsk

cNaoFaz = "S"
If cForm = "Checkout" Then
            LiberadoDesconto = ""
            LiberarComSenha.dados = "NOTA " & CheckOut.NumeroVenda
            LiberarComSenha.vLiberaVendaAcimaDoLimite = "S"
            LiberarComSenha.vLiberaConsulta = "N"
            LiberarComSenha.Show 1
            If LiberadoDesconto = "S" Then
                FormaPagtoCheckout.nCodigoClienteVendaLiberada = CheckOut.NumeroVenda
                FormaPagtoCheckout.bPodeLiberarVendaAcimaDoLimite = True
                nRet = Auditar("Venda Acima do Limite", "O usuário liberou a venda n. " & CheckOut.NumeroVenda)
                Unload Me
            Else
                FormaPagtoCheckout.bPodeLiberarVendaAcimaDoLimite = False
                FormaPagtoCheckout.nCodigoClienteVendaLiberada = 0
                MsgBox UCase("Usuário não possui permissão") & vbCrLf & vbCrLf & "Para Liberar esta venda. Favor tentar novamente", vbInformation
            End If


ElseIf cForm = "Unificacao" Then
     LiberadoDesconto = ""
     With frmNovaUnificacao
            LiberarComSenha.dados = "NOTA " & .txtCodigoOperacao
            LiberarComSenha.vLiberaVendaAcimaDoLimite = "S"
            LiberarComSenha.vLiberaConsulta = "N"
            LiberarComSenha.Show 1
            .bPodeLiberarVendaAcimaDoLimite = False
            
            If LiberadoDesconto = "S" Then
                 
                nRet = Auditar("Venda Acima do Limite", "O usuário liberou a venda n. " & CodigoOperacao)
                .bPodeLiberarVendaAcimaDoLimite = True
                Unload Me
            Else
               MsgBox UCase("Usuário não possui permissão ") & vbCrLf & vbCrLf & "Para Liberar esta venda. Favor tentar novamente", vbInformation
            End If
            
    End With
Else
    With Orcamento
            LiberarComSenha.dados = "NOTA " & .txtFields(0)
            LiberarComSenha.vLiberaVendaAcimaDoLimite = "S"
            LiberarComSenha.vLiberaConsulta = "N"
            LiberarComSenha.Show 1
            If LiberadoDesconto = "S" Then
                Orcamento.nCodigoClienteVendaLiberada = Orcamento.txtFields(2)
                nRet = Auditar("Venda Acima do Limite", "O usuário liberou a venda n. " & Orcamento.txtFields(0))
                Unload Me
            Else
               MsgBox UCase("Usuário não possui permissão ") & vbCrLf & vbCrLf & "Para Liberar esta venda. Favor tentar novamente", vbInformation
            End If
            
    End With
End If
Exit Sub
dksdkjsk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Command2_Click()
On Error GoTo dkjdfjkdfk
        If MsgBox("Deseja imprimir o extrato do Cliente ?", vbYesNo, "Extrato do Cliente") = vbYes Then
           
           ImprimeExtrato
        End If
Exit Sub
dkjdfjkdfk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub ImprimeExtrato()
On Error GoTo Erro
         
        If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        
            Dim vPortaImpressora As String
            vPortaImpressora = GetImpressoraOrcamento()
            
            'If Len(Trim(vPortaImpressora)) > 0 Then
            '    Open Trim(vPortaImpressora) For Output As #1
            'Else
            '    Open "LPT1" For Output As #1
            'End If
            
            If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") Then
               Open Trim(vPortaImpressora) For Output As #1
            Else
               Open "DinArquivImpresso.dai" For Output As #1
               ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
            End If
           
        
            cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
            cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
            cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
            cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
            cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
            
            Dim tmpConn As New ADODB.Connection
            Dim tmpRst As New ADODB.Recordset
            tmpConn.ConnectionString = ARECEBER.ConnectionString
            
            tmpConn.CursorLocation = adUseClient
            tmpConn.Open
            Set tmpRst = tmpConn.Execute("select cpf, rg, endereco, bairro, cidade from clientes where codigo=" & txtFields(2) & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")")
            Print #1, cNomeEmpresaAtiva
            Print #1, cEndeEmpresaAtiva
            Print #1, "Fone: " & cFoneEmpresaAtiva
            Print #1, cCidadeEmpresaAtiva
            Print #1, "************ EXTRATO DO CREDIARIO **************"
            Print #1, txtFields(2) & " - " & nome
            Print #1, "CPF " & IIf(IsNull(tmpRst!CPF), "", tmpRst!CPF) & " RG " & IIf(IsNull(tmpRst!RG), "", tmpRst!RG)
            Print #1, "ENDERECO:"
            Print #1, IIf(IsNull(tmpRst!Endereco), "", tmpRst!Endereco)
            Print #1, "BAIRRO " & IIf(IsNull(tmpRst!Bairro), "", tmpRst!Bairro) & " CIDADE " & IIf(IsNull(tmpRst!Cidade), "", tmpRst!Cidade)
            Print #1, "------------------------------------------------"
            Print #1, "Doc     Pc     Vlr    C/Juros   Vencto  Situacao"
            Print #1, "------------------------------------------------"
            tmpConn.Close
             
            With ARECEBER.Recordset
                 If .RecordCount > 0 Then .MoveFirst
                 
                 While Not .EOF
                       'nValorDup = CalcJuros(!Valorrestante, !DataResto, previsao)
                       nValorComJuros = IIf(IsNull(!valor_com_juros_duplicata), 0, !valor_com_juros_duplicata)
                       Print #1, NomeComEspacos(!TITULO, 7) & " " & Left(!Digito, 2) & "  " & AlinhaNumero(Format(!Valorrestante, "####.00"), 7) & "   " & AlinhaNumero(Format(nValorComJuros, "####.00"), 7) & " " & Format(!DataResto, "DD/MM/YY") & "  " & IIf(!DataResto < CDate(Format(previsao, "d/m/yy")), "Vencida", "A Vencer")
                       .MoveNext
                 Wend
                 Print #1, "------------------------------------------------"
                 Print #1, "*********** RESUMO DOS DOCUMENTO ***************"
                 Print #1, " QT. DOCUMENTO A VENCER     -> " & qtavencer
                 Print #1, " TOTAL DOCUMENTO A VENCER   -> " & Format(totalavencer, "###0.00")
                 Print #1, " "
                 Print #1, " QT. DOCUMENTO VENCIDOS     -> " & qtvencidos
                 Print #1, " TOTAL DOCUMENTO VENCIDOS   -> " & Format(totalpagto, "###0.00")
                 Print #1, "------------------------------------------------"
                 Print #1, " TOTAL GERAL               -> " & Format(totalgeral, "###0.00")
                 Print #1, "------------------------------------------------"
                 Print #1, "IMPRESSO: " & Format(date, "dd/mm/yyyy") & " AS " & Time
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
                 Print #1, " "
            End With
            Close #1
            
            If Len(ArvImpresso1) > 0 Then
                 Open ArvImpresso1 For Input As #1
                      ArvImpresso2 = Input(LOF(1), #1)
                 Close
                  
                 If Len(Trim(vPortaImpressora)) = 0 Or (Left(Trim(vPortaImpressora), 3) = "LPT") Then
                    impressora.ShowPrinter
                 End If
                    
                 Printer.Print " "
                 Printer.Print " "
                 Printer.Print ArvImpresso2
                 Printer.EndDoc
           End If
            
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub



Private Sub DataGrid2_Click()

End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   Unload Me
End If

End Sub

Private Sub dbgCheques_DblClick()
On Error GoTo ksdjskj

If AdoCheques.Recordset.AbsolutePosition > 0 Then
    Dim cNumeroCheque As String
    cNumeroCheque = IIf(IsNull(AdoCheques.Recordset.Fields("numerocheque").Value), "", AdoCheques.Recordset.Fields("numerocheque").Value)
    If Len(Trim(cNumeroCheque)) = 0 Then
        MsgBox "O numero do cheque não foi preenchido. Procedimento cancelado", vbExclamation
    Else
        If InStr(txtDadosRecibo, cNumeroCheque) > 0 Then
           If MsgBox("Cheque ja incluido na relação. Deseja remove-lo da lista do recibo ?", vbQuestion + vbYesNo) = vbYes Then
              txtDadosRecibo = Replace(txtDadosRecibo, "Cheque : " & cNumeroCheque & vbCrLf, "")
           End If
        Else
            txtDadosRecibo = txtDadosRecibo & "Cheque : " & cNumeroCheque & vbCrLf
        End If
    End If
    

End If


Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgCheques_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
dbgCheques_DblClick
End If
End Sub

Private Sub dbOcorrencias_Change()
On Error GoTo sdskjdksj

If Len(Trim(dbOcorrencias.BoundText)) > 0 Then
    If dbOcorrencias.BoundText = "<< TODAS >>" Then
        AdoCheques.RecordSource = "select * from cheques  where  ISNULL(REGISTRO_EXCLUIDO,0) = 0 and  codcliente='" & txtFields(2) & "' and loja in ( " & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, AdoCheques.ConnectionString) & ") order by depositar"
    Else
       If Not dbOcorrencias.BoundText Like "*#*" Then Exit Sub
        AdoCheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 and codcliente='" & txtFields(2) & "' and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, AdoCheques.ConnectionString) & ")" & _
        " and chaveid in (" & _
        "SELECT     cheques.chaveid FROM cheques INNER JOIN " & _
        " MoviSituCh ON cheques.chaveid = MoviSituCh.num where  ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and cheques.codcliente='" & txtFields(2) & "' and codsituacao1=" & dbOcorrencias.BoundText & ")" & _
        " order by depositar"
    End If
    AdoCheques.Refresh
    If AdoCheques.Recordset.RecordCount > 0 Then
       AdoCheques.Recordset.MoveFirst
       adoOcorrencias.RecordSource = "SELECT * FROM MOVISITUCH WHERE NUM=" & AdoCheques.Recordset!chaveid & " ORDER BY CHAVEUNICA"
       adoOcorrencias.Refresh
       
    Else
       adoOcorrencias.RecordSource = "SELECT * FROM MOVISITUCH WHERE 1>2"
       adoOcorrencias.Refresh
    
    End If
End If
        
Exit Sub
sdskjdksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbOcorrencias_KeyPress(KeyAscii As Integer)
If KeyAscii >= 32 Then
    KeyAscii = 0
End If
If KeyAscii = 13 Then
    If Len(Trim(dbOcorrencias)) = 0 Then
        dbOcorrencias = "<< TODAS >>"
    End If
End If
End Sub

Private Sub Form_Activate()
On Error GoTo sksdkj

        If cNaoFaz = "S" Then Exit Sub
        
 nRet = VerificaAcesso("PagarDoc")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If

        SSTab1.Tab = 0
        Dim nValorMensalEmAberto As Currency
        If Not IsDate(previsao) Then
           previsao = date
        End If
        dbOcorrencias = "<< TODAS >>"
        
        
        AdoCheques.RecordSource = "select * from cheques where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and (codcliente='" & txtFields(2) & "'" & IIf(Len(Trim(cCodigoCartao)) > 0, " or codcliente='" & cCodigoCartao & "'", "") & ") and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, AdoCheques.ConnectionString) & ") order by depositar"
        AdoCheques.Refresh
        
        
        ARECEBER.RecordSource = "select * from vw_contasAreceber  where (codcliente='" & txtFields(2) & "'" & IIf(Len(Trim(cCodigoCartao)) > 0, " or codcliente='" & cCodigoCartao & "'", "") & ") and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, ARECEBER.ConnectionString) & ") and situacao <>'Q' and valorrestante>0"
        ARECEBER.Refresh
        
        
        With ARECEBER.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                nTotalJuros = 0
                nTotalNaoVencidos = 0
                nQtVencidos = 0
                nQtAVencer = 0
                nValor_Juros = 0
                While Not .EOF
                    nValorDup = !Valorrestante 'IIf(IsNull(!valor_com_juros_duplicata), !Valorrestante, !valor_com_juros_duplicata)
                    
                    If !DataResto < CDate(Format(previsao, "d/m/yy")) Then
                       nQtVencidos = nQtVencidos + 1
                       nTotalJuros = nTotalJuros + nValorDup
                       nValor_Juros = nValor_Juros + !valor_juros
                    Else
                        nQtAVencer = nQtAVencer + 1
                        nTotalNaoVencidos = nTotalNaoVencidos + nValorDup
                    End If
                    nValorMensalEmAberto = nValorMensalEmAberto + nValorDup
                    
                    .MoveNext
                Wend
                
                
                .MoveFirst
                qtvencidos = nQtVencidos
                qtavencer = nQtAVencer
                
                totalavencer = nTotalNaoVencidos
                totalpagto = nTotalJuros + IIf(IsNull(nValor_Juros), 0, nValor_Juros)
                totalgeral = nTotalNaoVencidos + nTotalJuros + IIf(IsNull(nValor_Juros), 0, nValor_Juros)
                
            End If
        End With
        mskLimiteUtlizado = nValorMensalEmAberto
        mskLimiteMensal = nLimiteTotal
        mskLimiteDisponivel = nLimiteTotal - nValorMensalEmAberto
        DataGrid1.SetFocus
        Command1.Enabled = bPodeTentarLiberar
         
Exit Sub
sksdkj:
MsgBox Err.Description
Resume Next
End Sub

Function calcDias(dDataPgto As Date, dVencimento As Date) As Integer
On Error GoTo calcDias
    
    nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 2, Form1.lojaAtual.Recordset!Incidencia)
       
    nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
    
    calcDias = nDiasAtraso

Exit Function
calcDias:
MsgBox Err.Description
Resume Next
End Function

Function CalcJuros(nValorDoc As Currency, dVencimento As Date, dDataPg As Date) As Currency
On Error GoTo dfkjdfkj

               nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
               nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 2, Form1.lojaAtual.Recordset!Incidencia)
               nTipoJuros = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 2, Form1.lojaAtual.Recordset!TIPO)
               
               nDiasAtraso = DateDiff("d", dVencimento, dDataPg)
               
               If nDiasAtraso > 0 Then
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = (((nValorDoc * nJuros) / 100) / 30) * nDiasAtraso
                  End If
               Else
                  nValorJuros = 0
               End If
               CalcJuros = nValorJuros

Exit Function
dfkjdfkj:
MsgBox Err.Description
Resume Next
End Function

Private Sub Form_Unload(Cancel As Integer)
cNaoFaz = ""
End Sub

Private Sub MaskEdBox6_Change()
On Error GoTo skjdfks

If ARECEBER.Recordset.AbsolutePosition > 0 Then
With ARECEBER.Recordset
        
        If .RecordCount > 0 Then
            nTotalJuros = 0
            juros = IIf(IsNull(!valor_juros), 0, !valor_juros)
            dias = IIf(IsNull(!atraso), "", !atraso)
            valorfinal = IIf(IsNull(ARECEBER.Recordset!valor_com_juros_duplicata), ARECEBER.Recordset!Valorrestante, ARECEBER.Recordset!valor_com_juros_duplicata)
            DataGrid1.SetFocus
        End If
        
End With
End If

Exit Sub
skjdfks:
MsgBox Err.Description

End Sub

Private Sub previsao_GotFocus()
previsao.SelStart = 0
previsao.SelLength = Len(previsao)
End Sub

Private Sub previsao_KeyPress(KeyAscii As Integer)
On Error GoTo skjdfks

   If KeyAscii = 13 Then
      Form_Activate
   End If

Exit Sub
skjdfks:
MsgBox Err.Description

End Sub

Private Sub Text1_Change()
         
End Sub

Private Sub txtIDCheque_Change()
   On Error GoTo DKSJDSKJK
            
            If Len(Trim(txtIDCheque)) > 0 Then
               adoOcorrencias.RecordSource = "SELECT * FROM MOVISITUCH WHERE NUM=" & txtIDCheque & " ORDER BY CHAVEUNICA"
               adoOcorrencias.Refresh
            End If
            
            
            Exit Sub
DKSJDSKJK:
            MsgBox Err.Description
            Resume Next
End Sub

