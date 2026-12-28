VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form CadchequesEmi 
   BackColor       =   &H00DEEBEF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Cheques Emitidos"
   ClientHeight    =   8520
   ClientLeft      =   45
   ClientTop       =   2100
   ClientWidth     =   9675
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "CadchequesEmi.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   9675
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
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
      Left            =   3240
      Picture         =   "CadchequesEmi.frx":1E5A
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   7635
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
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
      Left            =   4920
      Picture         =   "CadchequesEmi.frx":2A19
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   7653
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar - F4"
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
      Left            =   6600
      Picture         =   "CadchequesEmi.frx":348D
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   7653
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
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
      Left            =   8280
      Picture         =   "CadchequesEmi.frx":4103
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   7653
      Width           =   1095
   End
   Begin VB.CommandButton Command7 
      Caption         =   "&Relatório"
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
      Left            =   255
      Picture         =   "CadchequesEmi.frx":4D05
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   7653
      Width           =   1095
   End
   Begin VB.TextBox txtFields 
      DataField       =   "numerocheque"
      DataSource      =   "cheques"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   4
      Left            =   8055
      TabIndex        =   8
      Top             =   3030
      Width           =   1335
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H00EAFDFD&
      DataField       =   "numero"
      DataSource      =   "cheques"
      Height          =   330
      Index           =   0
      Left            =   1005
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   2640
      Width           =   1260
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "CadchequesEmi.frx":5999
      Height          =   1575
      Left            =   75
      TabIndex        =   3
      Top             =   660
      Width           =   9510
      _ExtentX        =   16775
      _ExtentY        =   2778
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      ForeColor       =   -2147483625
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
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "numero"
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
         DataField       =   "nomecliente"
         Caption         =   "Fornecedor"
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
         DataField       =   "numerocheque"
         Caption         =   "No.Cheque"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "emissao"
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
      BeginProperty Column05 
         DataField       =   "depositar"
         Caption         =   "Dep."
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
            ColumnWidth     =   1275,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2865,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1230,236
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1080
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00E2EBED&
      Caption         =   "Situação do Cheque"
      Height          =   2610
      Left            =   165
      TabIndex        =   30
      Top             =   4800
      Width           =   9345
      Begin VB.CommandButton Command8 
         BackColor       =   &H00C7CDD1&
         Caption         =   "Remover &Ocorrência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6900
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   2160
         Width           =   2295
      End
      Begin VB.TextBox txtFields 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   320
         Index           =   17
         Left            =   1875
         TabIndex        =   15
         Top             =   2190
         Width           =   480
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "CadchequesEmi.frx":59AF
         Height          =   1470
         Left            =   120
         TabIndex        =   14
         Top             =   630
         Width           =   9075
         _ExtentX        =   16007
         _ExtentY        =   2593
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   15400445
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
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
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "Codsituacao1"
            Caption         =   "Cod."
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
            DataField       =   "NomeSituacao"
            Caption         =   "Ocorrencia"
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
            DataField       =   "Data"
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
            DataField       =   "Obs"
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
               ColumnWidth     =   989,858
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1980,284
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1080
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   4470,236
            EndProperty
         EndProperty
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         CausesValidation=   0   'False
         DataField       =   "depositar"
         DataSource      =   "cheques"
         Height          =   315
         Left            =   1410
         TabIndex        =   13
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   15987699
         ForeColor       =   -2147483641
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "CadchequesEmi.frx":59C7
         Height          =   315
         Left            =   2400
         TabIndex        =   16
         Top             =   2190
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação Bancária"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   18
         Left            =   225
         TabIndex        =   32
         Top             =   2253
         Width           =   1575
      End
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "Depositar Dia:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   15
         Left            =   165
         TabIndex        =   31
         Top             =   285
         Width           =   1395
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00E2EBED&
      Caption         =   "Fornecedor"
      Height          =   840
      Left            =   165
      TabIndex        =   26
      Top             =   3840
      Width           =   9345
      Begin MSDataListLib.DataCombo dbcombo5 
         Bindings        =   "CadchequesEmi.frx":59E1
         DataField       =   "nomecliente"
         DataSource      =   "cheques"
         Height          =   315
         Left            =   3030
         TabIndex        =   12
         Top             =   300
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   "DataCombo1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codcliente"
         DataSource      =   "cheques"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   9
         Left            =   1195
         TabIndex        =   11
         Top             =   315
         Width           =   1005
      End
      Begin VB.CommandButton Command4 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8865
         TabIndex        =   27
         Top             =   1410
         Width           =   375
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod.Fornec"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   990
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornec:"
         Height          =   195
         Index           =   11
         Left            =   2285
         TabIndex        =   28
         Top             =   360
         Width           =   660
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00DEEBEF&
      Caption         =   "Consultar - < F6 >"
      ForeColor       =   &H00000000&
      Height          =   600
      Left            =   75
      TabIndex        =   25
      Top             =   15
      Width           =   9540
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7320
         TabIndex        =   2
         Top             =   240
         Width           =   1995
      End
      Begin VB.TextBox conscheque 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4860
         TabIndex        =   1
         Top             =   240
         Width           =   1875
      End
      Begin VB.TextBox Nome 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1185
         TabIndex        =   0
         Top             =   225
         Width           =   2910
      End
      Begin VB.Label procdoc 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         Caption         =   "Doc"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6840
         TabIndex        =   37
         Top             =   255
         Width           =   360
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         Caption         =   "Cheque"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4140
         TabIndex        =   36
         Top             =   240
         Width           =   660
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00DEEBEF&
         Caption         =   "Fornecedor"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   35
         Top             =   255
         Width           =   975
      End
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Histórico - F5"
      Height          =   270
      Left            =   6675
      TabIndex        =   24
      Top             =   6675
      Width           =   1950
   End
   Begin VB.PictureBox AutoOcultar1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   45
      Left            =   0
      ScaleHeight     =   45
      ScaleWidth      =   30
      TabIndex        =   23
      Top             =   2775
      Width           =   30
   End
   Begin MSAdodcLib.Adodc historico 
      Height          =   435
      Left            =   4140
      Top             =   1245
      Visible         =   0   'False
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   767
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
      RecordSource    =   "select * from MoviSituCHe where chaveunica=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc contas 
      Height          =   435
      Left            =   3825
      Top             =   1230
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   767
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
      RecordSource    =   "select * from contacorrente"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc agencias 
      Height          =   435
      Left            =   3900
      Top             =   1380
      Width           =   1740
      _ExtentX        =   3069
      _ExtentY        =   767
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
      RecordSource    =   "select * from agencia"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc bancos 
      Height          =   435
      Left            =   3810
      Top             =   1155
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   767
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
      RecordSource    =   "select * from banco"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc cheques 
      Height          =   330
      Left            =   240
      Top             =   1800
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
      RecordSource    =   "select * from cheque_emi where chaveid=null"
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
   Begin MSAdodcLib.Adodc Forn 
      Height          =   330
      Left            =   765
      Top             =   1230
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
      RecordSource    =   "select * from Fornecedores where codigo=null order by nome "
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc TabSituacao 
      Height          =   330
      Left            =   720
      Top             =   1245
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
      RecordSource    =   "select * from situacaoCH"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox REFAZ 
      BackColor       =   &H0080FFFF&
      Height          =   330
      Left            =   675
      TabIndex        =   34
      Text            =   "S"
      Top             =   135
      Width           =   1260
   End
   Begin VB.TextBox chaveunica 
      BackColor       =   &H0080FFFF&
      DataField       =   "chaveid"
      DataSource      =   "cheques"
      Height          =   330
      Left            =   2025
      TabIndex        =   33
      Top             =   1230
      Visible         =   0   'False
      Width           =   1260
   End
   Begin MSDataListLib.DataCombo dbcombo1 
      Bindings        =   "CadchequesEmi.frx":59F4
      DataField       =   "banco"
      DataSource      =   "cheques"
      Height          =   315
      Left            =   1005
      TabIndex        =   5
      Top             =   3015
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   "DataCombo1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      CausesValidation=   0   'False
      DataField       =   "emissao"
      DataSource      =   "cheques"
      Height          =   300
      Left            =   1005
      TabIndex        =   9
      Top             =   3375
      Width           =   1580
      _ExtentX        =   2778
      _ExtentY        =   529
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      CausesValidation=   0   'False
      DataField       =   "valor"
      DataSource      =   "cheques"
      Height          =   300
      Left            =   3510
      TabIndex        =   10
      Top             =   3375
      Width           =   1080
      _ExtentX        =   1905
      _ExtentY        =   529
      _Version        =   393216
      BackColor       =   15400445
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo dbcombo2 
      Bindings        =   "CadchequesEmi.frx":5A09
      DataField       =   "Agencia1"
      DataSource      =   "cheques"
      Height          =   315
      Left            =   3510
      TabIndex        =   6
      Top             =   3015
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "agencia"
      Text            =   "DataCombo1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataListLib.DataCombo dbcombo3 
      Bindings        =   "CadchequesEmi.frx":5A20
      DataField       =   "conta"
      DataSource      =   "cheques"
      Height          =   315
      Left            =   5640
      TabIndex        =   7
      Top             =   3015
      Width           =   1485
      _ExtentX        =   2619
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Numero1"
      Text            =   "DataCombo1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   870
      Left            =   75
      TabIndex        =   47
      Top             =   7600
      Width           =   9525
   End
   Begin VB.Label lblLabels 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00D1E0E2&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Dados do Cheque"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   0
      Left            =   90
      TabIndex        =   46
      Top             =   2280
      Width           =   9495
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Conta:"
      Height          =   195
      Index           =   3
      Left            =   4980
      TabIndex        =   45
      Top             =   3075
      Width           =   570
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Agencia:"
      Height          =   195
      Index           =   2
      Left            =   2640
      TabIndex        =   44
      Top             =   3075
      Width           =   765
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Banco:"
      Height          =   195
      Index           =   1
      Left            =   240
      TabIndex        =   43
      Top             =   3075
      Width           =   615
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Emissão:"
      Height          =   195
      Index           =   6
      Left            =   240
      TabIndex        =   42
      Top             =   3428
      Width           =   765
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Valor:"
      Height          =   195
      Index           =   5
      Left            =   2910
      TabIndex        =   41
      Top             =   3428
      Width           =   510
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackColor       =   &H00DEEBEF&
      BackStyle       =   0  'Transparent
      Caption         =   "Cheque:"
      Height          =   195
      Index           =   4
      Left            =   7230
      TabIndex        =   40
      Top             =   3075
      Width           =   720
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nr.Doc"
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   17
      Left            =   240
      TabIndex        =   39
      Top             =   2708
      Width           =   615
   End
   Begin VB.Label Label3 
      BackColor       =   &H00E2EBED&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5295
      Left            =   75
      TabIndex        =   38
      Top             =   2280
      Width           =   9525
   End
End
Attribute VB_Name = "CadchequesEmi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

 
         

Private Sub chaveunica_Change()
On Error GoTo eroror
     If cheques.Recordset.AbsolutePosition > 0 Then
 
        historico.RecordSource = "select * from MoviSituCHE where num=" & Val(chaveunica) & " order by chaveunica"
        historico.Refresh
      End If
        Exit Sub
eroror:
        MsgBox Err.Description
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If

End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
            
                   cmdClose_Click
        ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If

End Sub

Private Sub Command1_Click(Index As Integer)
 
            
End Sub

Private Sub Command2_Click()
        cadbancos.Show 1
End Sub

Private Sub Command3_Click()
            'frmMoviSituCh.Show 1
End Sub

Private Sub Command4_Click()
            TabelaSituNova.Show 1
End Sub

Private Sub Compensar_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
               datai.SetFocus
            End If
End Sub

Private Sub Command5_Click()
compdep.Caption = "Compensar Cheques"
compdep.Show 1

End Sub

Private Sub Command6_Click()
compdep.Caption = "Depositar Cheques"
compdep.Show 1

End Sub

Private Sub Command8_Click()
On Error GoTo rkrjkr
        With historico.Recordset
            If .RecordCount >= 0 And .AbsolutePosition > 0 Then
               If MsgBox("Confirma a exclusão do(a) << " & !nomesituacao & " >> ?", vbYesNo, "Exclusão de Ocorrencia") = vbYes Then
                  .Delete
                  .MoveNext
               End If
            End If
        End With
        Exit Sub
rkrjkr:
        MsgBox Err.Description
End Sub

Private Sub Command7_Click()
RelatorioChequeEmitidos.Show 1
End Sub

Private Sub Command9_Click()
 If MsgBox("Deseja consultar o Historico do Cliente?", vbYesNo, "Auditoria dos Cheques") = vbYes Then
    refaz = "N"
    HistoricoCheque.Show 1
End If
End Sub

Private Sub conscheque_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erorork
If KeyCode = 13 Then
If Len(Trim(conscheque)) = 0 Then
    Text1.SetFocus
End If
End If
 If KeyCode >= 32 Then
               With cheques.Recordset
                    
                    
               If Len(conscheque) > 0 Then
                  cheques.RecordSource = "select * from cheque_emi  where numerocheque like '" & conscheque & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " order by nomecliente"
                  cheques.Refresh
            
               End If
            
            
                
               
               End With
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

Exit Sub
erorork:
MsgBox Err.Description
End Sub

Private Sub conscpf_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eorir
If KeyCode = 13 Then
    If Len(Trim(conscpf)) = 0 Then
        conscheque.SetFocus
    End If
End If
 If KeyCode >= 32 Then
               With cheques.Recordset
                    
                    
               If Len(conscpf) > 0 Then
                  cheques.RecordSource = "select * from cheque_emi  where cpfcliente like '" & conscpf & "%' order by cpfcliente"
                  cheques.Refresh
            
               End If
            
            
                
                
               End With
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

Exit Sub

eorir:
MsgBox Err.Description

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
  On Error GoTo eororj
            If KeyAscii = 13 Then
                If Len(Trim(DataCombo1)) > 0 Then
                   If Len(Trim(DataCombo1)) > 0 Then
                    With TabSituacao.Recordset
                         If .RecordCount > 0 Then
                            .MoveFirst
                            .Find ("descricao='" & DataCombo1 & "'")
                            If .EOF Then
                                MsgBox "Não achei situação"
                                DataCombo1 = ""
                                DataCombo1.SetFocus
                            Else
                                txtfields(17) = !codigo
                                 cheques.Recordset.Update
                                 With historico.Recordset
                                     .AddNew
                                     !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "MoviSituCHE")
                                     !Num = Val(chaveunica)
                                     !codsituacao1 = txtfields(17)
                                     !nomesituacao = DataCombo1
                                     !Data = Date
                                     !cliente = dbcombo5
                                     !cheque = txtfields(4)
                                     !valor = MaskEdBox2
                                     .Update
                                     
                                     cheques.Recordset!CODSITUACAO = txtfields(17)
                                     cheques.Recordset!situacao = DataCombo1
                                     cheques.Recordset!DATAMOV = Date
                                     cheques.Recordset.Update
                                     
                                     DataGrid1.SetFocus
                                     .MoveLast
                                     SendKeys "{right}"
                                     DataGrid1.SelStart = 0
                                     DataGrid1.SelLength = 8
                                     
                                
                                End With
                            End If
                         End If
                     End With
                    End If

                    DataGrid1.SetFocus
                Else
                    cmdUpdate.SetFocus
                End If
            End If
            
              Exit Sub
eororj:
  MsgBox Err.Description
  Resume Next
End Sub


Private Sub dataf_GotFocus()
dataf.SetFocus
            dataf.Mask = "99/99/99"
            dataf.SelLength = 8
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)

If KeyAscii = 13 Then
   If Emissao.Value = False And Vencimento.Value = False And Compensar.Value = False Then
      MsgBox "Selecione <Emissão> ou <Vencimento>", vbInformation, "Titulos a Receber"
   ElseIf Trim(datai) = "__/__/__" Or Trim(dataf) = "__/__/__" Then
          MsgBox "Voce precisa preencher os campos de data", vbCritical, "Contas a Receber"
   Else
      
      If Emissao.Value = True Then
         
         'cDataIni = Month(MaskEdBox1) & "/" & Day(MaskEdBox1) & "/" & Year(MaskEdBox1)
        
         
         datPrimaryRs.RecordSource = "select * from cheques where emissao>=datevalue('" & datai & "') and emissao<=datevalue('" & dataf & "')"
         datPrimaryRs.Refresh
         
         

         
      ElseIf Compensar.Value = True Then
         
         datPrimaryRs.RecordSource = "select * from cheques where compensado >=datevalue('" & datai & "') and compensado<=datevalue('" & dataf & "')"
         datPrimaryRs.Refresh
         
      ElseIf Vencimento.Value = True Then
         datPrimaryRs.RecordSource = "select * from cheques where depositar >=datevalue('" & datai & "') and depositar<=datevalue('" & dataf & "')"
         datPrimaryRs.Refresh
      End If
      
   End If
   nome.SetFocus
End If
End Sub

Private Sub dataf_LostFocus()

            datai.Mask = ""

End Sub

Private Sub DataGrid1_GotFocus()
DataGrid1.Col = 0
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    
    
    If DataGrid1.Col <= 3 Then
        SendKeys "{right}"
        
    Else
          SendKeys "{down}" + "{home}"
           
    End If
    
    
    
End If
 
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eorork
If KeyCode = 13 Then
    With historico.Recordset
         If .RecordCount = .AbsolutePosition And DataGrid1.Col = 4 Then
            .Update
            .Requery
            cmdUpdate.SetFocus
         End If
    End With
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Exit Sub
eorork:
MsgBox Err.Description
End Sub

Private Sub datai_GotFocus()
            datai.SetFocus
            datai.Mask = "99/99/99"
            datai.SelLength = 8
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   dataf.SetFocus
End If
End Sub

Private Sub datai_LostFocus()

            datai.Mask = ""
End Sub

Private Sub datPrimaryRs_Reposition()
 datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
 With datPrimaryRs.Recordset
       If .AbsolutePosition + 1 > 0 Then
       'txtFields(0).SetFocus
       End If

 End With
End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            DataGrid2.RecordSelectors = True
            DataGrid2.Columns(0).Button = True
            
            
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        dbcombo2.SetFocus
    End If
End Sub

  
Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
        End Sub

Private Sub DBCombo2_GotFocus()
On Error GoTo erororo
                 With bancos.Recordset
                       .MoveFirst
                      .Find ("nome='" & dbcombo1 & "'")
                      If Not .EOF Then
                        cCodBanco = !codigo
                 
                        agencias.RecordSource = "select * from agencia where codbanco='" & Val(cCodBanco) & "'"
                        agencias.Refresh
                        dbcombo2.Refresh
                      End If
                 End With
                 
                 
                 Exit Sub
erororo:
                 MsgBox Err.Description
                 

End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dbcombo3.SetFocus
            End If
End Sub

Private Sub DBCombo2_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = vbKeyF2 Then
   cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF6 Then
        nome.SetFocus
ElseIf KeyCode = vbKeyF4 Then
       cmdDelete_Click
ElseIf KeyCode = vbKeyF5 Then
       Command3_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
End Sub

Private Sub dbcombo3_GotFocus()
On Error GoTo erorori
            With agencias.Recordset
                  If .AbsolutePosition > 0 Then
                    .MoveFirst
                    .Find ("agencia='" & dbcombo2 & "'")
                    If Not .EOF Then
                    cCodAgencia = !chaveunica
                     
                    If Not .EOF Then
                       contas.RecordSource = "select * from contacorrente where codagencia=" & Val(cCodAgencia)
                       contas.Refresh
                       dbcombo3.Refresh
                       
                    End If
                    End If
                 Else
                       contas.RecordSource = "select * from contacorrente WHERE 1=2 "
                       contas.Refresh
                 
                 End If
            End With
           Exit Sub
erorori:
           MsgBox Err.Description

End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtfields(4).SetFocus
            End If
End Sub


Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub DBCombo4_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           txtfields(17).SetFocus
        End If
End Sub

 

Private Sub DBCombo4_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub DBCombo5_KeyPress(KeyAscii As Integer)
On Error GoTo ERRORO

If KeyAscii = 13 Then
  
   
   With Forn.Recordset
            If .RecordCount > 0 Then
                If Len(Trim(dbcombo5)) > 0 Then
                 .MoveFirst
                 .Find ("nome='" & dbcombo5 & "'")
                 
               If .EOF Then
                  
                  MsgBox "Fornecedor não cadastrado"
                  dbcombo5 = ""
                  Exit Sub
                  
               Else
                 txtfields(9) = !codigo
               End If
               End If
               End If
            End With
     MaskEdBox5.SetFocus
End If
Exit Sub
ERRORO:
MsgBox Err.Description
End Sub

Private Sub DBCombo5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skljskjs
If Len(Trim(dbcombo5)) > 0 Then
   If KeyCode >= 32 And (KeyCode <> vbKeyDown And KeyCode <> vbKeyUp) Then
      Forn.RecordSource = "select * from Fornecedores where nome like '" & dbcombo5 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
      Forn.Refresh
   End If
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
            Exit Sub
skljskjs:
            MsgBox Err.Description
End Sub

Private Sub DBCombo5_LostFocus()
On Error GoTo eroro
 With Forn.Recordset
            If .RecordCount > 0 Then
                If Len(Trim(dbcombo5)) > 0 Then
                .MoveFirst
                 .Find ("nome='" & dbcombo5 & "'")
                If .EOF Then
                    MsgBox "Fornecedor não cadastrado"
                    dbcombo5 = ""
                    dbcombo5.SetFocus
                Else
                   txtfields(9) = !codigo
                End If
                End If
              End If
            End With
            Exit Sub
eroro:
            MsgBox Err.Description
End Sub

Private Sub DBCombo6_KeyPress(KeyAscii As Integer)
On Error GoTo eroror
 
If KeyAscii = 13 Then
   txtfields(12).SetFocus
End If
Exit Sub
eroror:
MsgBox Err.Description
End Sub

Private Sub DBCombo6_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skljskjs
If Len(Trim(dbcombo6)) > 0 Then
   If KeyCode >= 32 And (KeyCode <> vbKeyDown And KeyCode <> vbKeyUp) Then
      clientes.RecordSource = "select * from clientes where nome like '" & dbcombo6 & "%'"
      clientes.Refresh
   End If
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            Exit Sub
skljskjs:
            MsgBox Err.Description
End Sub

Private Sub DBCombo6_LostFocus()
On Error GoTo ERORIRJ
            If Len(Trim(dbcombo6)) > 0 Then
         With clientes.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    .Find ("nome='" & dbcombo6 & "'")
                    If .EOF Then
                        MsgBox "Não achei o cliente"
                        dbcombo6 = ""
                        dbcombo6.SetFocus
                    Else
                        txtfields(13) = IIf(IsNull(!CPF), "", !CPF)
                        txtfields(12) = !codigo
                       
                    End If
                 End If
            End With
            End If
            MaskEdBox5.SetFocus
            Exit Sub
ERORIRJ:
            MsgBox Err.Description
End Sub

Private Sub DBGrid1_HeadClick(ByVal ColIndex As Integer)
  Select Case ColIndex
                   Case 0
                        datPrimaryRs.RecordSource = "select * from cheques order by numero"
                   Case 1
                        datPrimaryRs.RecordSource = "select * from cheques order by emissao"
                   Case 2
                        datPrimaryRs.RecordSource = "select * from cheques order by numerocheque"
                   Case 3
                        datPrimaryRs.RecordSource = "select * from cheques order by nomecliente"
                   Case 4
                        datPrimaryRs.RecordSource = "select * from cheques order by valor"
                   Case 5
                        datPrimaryRs.RecordSource = "select * from cheques order by depositar"
            End Select
            datPrimaryRs.Refresh
            dbgrid1.Refresh
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

Private Sub Emissao_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 13 Then
               datai.SetFocus
            End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
        
        
        If refaz = "S" Then
             cmdAdd.SetFocus
        Else
           cmdAdd_Click
           
        End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

 
 
 

Private Sub cmdAdd_Click()
      
  On Error GoTo AddErr
   'cheques.Refresh
   'With cheques.Recordset
   

        cheques.Recordset.AddNew
        cheques.Recordset!chaveid = GerarNovoCodigoTabela(cheques.ConnectionString, "cheques_emi")
        cheques.Recordset!Emissao = Date
        cheques.Recordset!CODSITUACAO = "0"
        cheques.Recordset!situacao = "A DEPOSITAR"
        cheques.Recordset!LOJA = Form1.lojaAtual.Recordset!codigo
        If refaz <> "S" Then
           cheques.Recordset!Numero = aPagar.txtfields(0)
           cheques.Recordset!CodCliente = aPagar.txtfields(2)
           cheques.Recordset!NomeCliente = aPagar.dbcombo1
           cheques.Recordset!valor = PagamentoPag.valorpago
        End If
   'End With
   cheques.Recordset.UpdateBatch adAffectCurrent
   cheques.Recordset.MoveLast
   dbcombo1.SetFocus
   
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
  'datagrade.Refresh
  
  If MsgBox("Confirma a exclusão do cheques?", vbYesNo) = vbYes Then
  With cheques.Recordset
    .Delete
    .MoveNext
    If .EOF Then .MoveLast
  End With
    cheques.Refresh
    End If
  
  
  
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
  On Error GoTo UpdateErr
  If cheques.Recordset.AbsolutePosition > 0 Then
    With historico.Recordset
         If .RecordCount > 0 Then
            .MoveLast
            dDataMov = !Data
            cSituacao = !codsituacao1
            cNomeSituacao = !nomesituacao
         End If
    End With
    With cheques.Recordset
           nTotal = .RecordCount
           nRegistroatual = .AbsolutePosition
          !DATAMOV = dDataMov
          !CODSITUACAO = cSituacao
          !situacao = cNomeSituacao
    End With
    nIdLinha = cheques.Recordset.AbsolutePosition
    cheques.Recordset.UpdateBatch adAffectCurrent
    cheques.Recordset.MoveLast
    cheques.Recordset.AbsolutePosition = nIdLinha
    
    'cheques.RecordSource = "SELECT * FROM CHEQUES WHERE CHAVEID=NULL"
    'cheques.Refresh
    'historico.RecordSource = "SELECT * FROM MoviSituCH WHERE CHAVEUNICA=NULL"
    'historico.Refresh

    
    
 End If
  Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

 
 
 

Private Sub MaskEdBox1_GotFocus()
MaskEdBox1.Mask = "99/99/99"
MaskEdBox1.SelStart = 0
MaskEdBox1.SelLength = Len(MaskEdBox1)
End Sub


Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           MaskEdBox2.SetFocus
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
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
If Not IsDate(MaskEdBox1) Then
    MaskEdBox1 = Date
End If
End Sub

Private Sub MaskEdBox2_GotFocus()
MaskEdBox2.SelStart = 0
MaskEdBox2.SelLength = Len(MaskEdBox2)
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
              txtfields(9).SetFocus
               
            End If
End Sub

Private Sub MaskEdBox2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
    ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
End Sub

Private Sub MaskEdBox3_GotFocus()
            MaskEdBox3.Mask = "99/99/99"
            MaskEdBox3.SelStart = 0
            MaskEdBox3.SelLength = Len(MaskEdBox3)
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    MaskEdBox4.SetFocus
End If
End Sub

Private Sub MaskEdBox3_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
                   
            End If
End Sub

Private Sub MaskEdBox3_LostFocus()
MaskEdBox3.Mask = ""
End Sub

 
Private Sub MaskEdBox4_GotFocus()
askEdBox4.SelStart = 0
MaskEdBox4.SelLength = Len(MaskEdBox4)

End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdUpdate.SetFocus
End If
End Sub

Private Sub MaskEdBox4_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus

            End If
End Sub

Private Sub MaskEdBox5_GotFocus()
MaskEdBox5.Mask = "99/99/99"
MaskEdBox5.SelStart = 0
MaskEdBox5.SelLength = Len(MaskEdBox5)
End Sub

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Not IsNull(MaskEdBox5) Then
       cmdUpdate.SetFocus
    Else
       dbcombo4.SetFocus
    End If
End If
End Sub

Private Sub MaskEdBox5_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
                   
            End If
End Sub

Private Sub MaskEdBox5_LostFocus()

On Error GoTo cdfsdkfk
    MaskEdBox5.Mask = ""
    If Not IsDate(MaskEdBox5) Then
        cmdUpdate.SetFocus
       'MsgBox "É necessario a digitação de um DATA DE DEPÓSITO o sistema assumira a data do Dia " & Date
       'MaskEdBox5 = Date
       MaskEdBox5 = "01/01/1901"
       Exit Sub
    End If
            cheques.Recordset.Update
            With historico.Recordset
                
              If .RecordCount = 1 Then
                 .MoveFirst
                 If !codsituacao1 = "0" Then
                    .Delete
                 End If
              End If
              
              


                If .RecordCount = 0 Then
                    cheques.Recordset!CODSITUACAO = "0"
                    cheques.Recordset!situacao = "A DEPOSITAR"
                    cheques.Recordset!DATAMOV = MaskEdBox5
                    cheques.Recordset.Update
                    
                    .AddNew
                    !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "MoviSituCHE")
                    !Num = Val(cheques.Recordset!chaveid)
                    !codsituacao1 = "0"
                    !nomesituacao = "A Depositar"
                    !Data = MaskEdBox5
                    !cheque = txtfields(4)
                    !cliente = dbcombo5
                    !valor = MaskEdBox2
                    .Update
                    cheques.Recordset!DATAMOV = MaskEdBox5
                    cheques.Recordset.Update
                End If
            End With
            Exit Sub
            
            
            
            
cdfsdkfk:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Nome_GotFocus()
           '
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo kdjkdjk
If Len(Trim(nome)) = 0 And KeyCode = 13 Then
    conscheque.SetFocus
End If
 If KeyCode >= 32 Then
               With cheques.Recordset
                    
                    
               If Len(nome) > 0 Then
                  cheques.RecordSource = "select * from cheque_emi  where nomecliente like '" & nome & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo & "  order by nomecliente"
                  cheques.Refresh
            
               End If
            
            
                
              
               End With
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
                   
            End If
            
   

 
Exit Sub
kdjkdjk:
MsgBox Err.Description
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erorork
If KeyCode = 13 Then
If Len(Trim(conscheque)) = 0 Then
    DataGrid2.SetFocus
End If
End If
 If KeyCode >= 32 Then
               With cheques.Recordset
                    
                    
               If Len(Text1) > 0 Then
                  cheques.RecordSource = "select * from cheque_emi  where numero like '" & Text1 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " order by numero"
                  cheques.Refresh
            
               End If
            
            
                
               
               End With
End If
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

Exit Sub
erorork:
MsgBox Err.Description

End Sub

Private Sub txtFields_GotFocus(Index As Integer)
txtfields(Index).SelStart = 0
txtfields(Index).SelLength = Len(txtfields(Index))
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo erorosjsd
     If KeyAscii = 13 Then
        Select Case Index
               Case 0
                    dbcombo1.SetFocus
               Case 17
                    If Len(Trim(txtfields(17))) > 0 Then
                       cmdUpdate.SetFocus
                    Else
                        DataCombo1.SetFocus
                    End If
               Case 7, 8, 9, 16
                    
                    If Index = 9 And Len(Trim(txtfields(9))) > 0 And Val(txtfields(9)) > 0 Then
                      
                       Forn.RecordSource = "select * from Fornecedores where codigo=" & Val(txtfields(9))
                       Forn.Refresh
                       With Forn.Recordset
                           
                           If .RecordCount = 0 Then
                                MsgBox "Código não cadastrado!!!", vbInformation, "Consulta de Fornecedores"
                                txtfields(9) = ""
                                Exit Sub
                           Else
                               .MoveFirst
                                
                               dbcombo5 = !nome
                               dbcombo5.SetFocus
                               Exit Sub
                           End If
                          
                      End With
                    End If
                    dbcombo5.SetFocus
                Case 10
                      
               Case 4
                    MaskEdBox1.SetFocus
               Case 14
                    MaskEdBox5.SetFocus
               Case 18
                    MaskEdBox3.SetFocus
        End Select
     End If
     Exit Sub
erorosjsd:
     MsgBox Err.Description
     Resume Next
     
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
                   ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus

            ElseIf KeyCode = vbKeyF5 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF6 Then
                    nome.SetFocus
            End If
            End Sub
Private Sub CadastraCli(cCpf As String)
On Error GoTo eororio
            With cadclientes.dtcli1.Recordset
                 .AddNew
                 !idunico = GerarNovoCodigoTabela(cadclientes.dtcli1.ConnectionString, "clientes")
                 !dataad = Date
                 !NASC = Date
                 !NASCONJUGE = Date
                 !descf1 = 0
                 !descf2 = 0
                 !CPF = cCpf
                 cadclientes.novo = "Não"
                 cadclientes.Show 1
                 
                 
            End With
            Exit Sub
            
eororio:
            MsgBox Err.Description
End Sub
Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo eroriori


            If Index = 17 Then
                If Len(Trim(txtfields(17))) > 0 Then
                    With TabSituacao.Recordset
                         If .RecordCount > 0 Then
                            .MoveFirst
                            .Find ("codigo=" & Val(txtfields(17)))
                            If .EOF Then
                                MsgBox "Não achei situação"
                                txtfields(17) = ""
                                txtfields(17).SetFocus
                            Else
                                DataCombo1 = !descricao
                                cheques.Recordset.Update
                                With historico.Recordset
                                     .AddNew
                                     !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "MoviSituCHE")
                                     !Num = Val(chaveunica)
                                     !codsituacao1 = txtfields(17)
                                     !nomesituacao = DataCombo1
                                     !Data = Date
                                     !cheque = txtfields(4)
                                     !valor = MaskEdBox2
                                     !cliente = dbcombo5
                                     .Update
                                     cheques.Recordset!CODSITUACAO = txtfields(17)
                                     cheques.Recordset!situacao = DataCombo1
                                     cheques.Recordset!DATAMOV = Date
                                     cheques.Recordset.Update
                                     
                                     DataGrid1.SetFocus
                                     .MoveLast
                                     SendKeys "{right}"
                                     DataGrid1.SelStart = 0
                                     DataGrid1.SelLength = 8
                                     
                                End With
                            End If
                         End If
                    End With
                End If
            End If
            
            
            Exit Sub
eroriori:
            MsgBox Err.Description
End Sub

Private Sub vencimento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
               datai.SetFocus
            End If
End Sub
