VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form Cadastrocheques 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8565
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Cadastrocheques.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8565
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtFields 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   17
      Left            =   5565
      TabIndex        =   18
      Top             =   5865
      Width           =   480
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
      Left            =   360
      Picture         =   "Cadastrocheques.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   7568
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
      Left            =   1815
      Picture         =   "Cadastrocheques.frx":28B9
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   7568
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
      Left            =   3270
      Picture         =   "Cadastrocheques.frx":332D
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   7568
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
      Left            =   10560
      Picture         =   "Cadastrocheques.frx":3FA3
      Style           =   1  'Graphical
      TabIndex        =   74
      Top             =   7568
      Width           =   1095
   End
   Begin VB.CommandButton Command9 
      Caption         =   "&Historico"
      DownPicture     =   "Cadastrocheques.frx":4BA5
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   6180
      Picture         =   "Cadastrocheques.frx":4FE7
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   7568
      Width           =   1095
   End
   Begin VB.CommandButton Command7 
      Caption         =   "&Relatorios"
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
      Left            =   4725
      Picture         =   "Cadastrocheques.frx":5D9B
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   7568
      Width           =   1095
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00C8E4EA&
      Caption         =   "&Depositar"
      DownPicture     =   "Cadastrocheques.frx":6C04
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
      Left            =   8600
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   8000
      Width           =   810
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C8E4EA&
      Caption         =   "&Compensar"
      DownPicture     =   "Cadastrocheques.frx":7046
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
      Left            =   9405
      Style           =   1  'Graphical
      TabIndex        =   55
      Top             =   8000
      Width           =   930
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "Cadastrocheques.frx":7488
      Height          =   1605
      Left            =   240
      TabIndex        =   50
      Top             =   1290
      Width           =   11565
      _ExtentX        =   20399
      _ExtentY        =   2831
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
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
      ColumnCount     =   7
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "cpfcliente"
         Caption         =   "CPF"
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
         DataField       =   "numero"
         Caption         =   "Seq."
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
            Format          =   "0"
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
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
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
      BeginProperty Column06 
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2910,047
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1170,142
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1454,74
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame5 
      Height          =   1320
      Left            =   195
      TabIndex        =   37
      Top             =   4500
      Width           =   11610
      Begin VB.CommandButton Command10 
         Caption         =   "&Consultar"
         Height          =   765
         Left            =   10440
         Picture         =   "Cadastrocheques.frx":749E
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   480
         Width           =   975
      End
      Begin MSDataListLib.DataCombo dbcombo5 
         Bindings        =   "Cadastrocheques.frx":7FB8
         DataField       =   "nomecliente"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   6120
         TabIndex        =   12
         Top             =   465
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
         Left            =   1185
         TabIndex        =   10
         Top             =   495
         Width           =   1005
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cpfcliente"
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
         Index           =   10
         Left            =   3420
         TabIndex        =   11
         Top             =   495
         Width           =   1815
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codtitular"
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
         Index           =   12
         Left            =   1185
         TabIndex        =   13
         Top             =   900
         Width           =   990
      End
      Begin VB.TextBox txtFields 
         DataField       =   "cpftitular"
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
         Index           =   13
         Left            =   3420
         TabIndex        =   14
         Top             =   900
         Width           =   1830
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
         TabIndex        =   38
         Top             =   1410
         Width           =   375
      End
      Begin MSDataListLib.DataCombo dbcombo6 
         Bindings        =   "Cadastrocheques.frx":7FCF
         DataField       =   "titular"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   6105
         TabIndex        =   15
         Top             =   870
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Cliente e/ou Titular"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   30
         TabIndex        =   70
         Top             =   120
         Width           =   11555
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cod.Cliente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   9
         Left            =   105
         TabIndex        =   44
         Top             =   525
         Width           =   960
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "CPF Cliente:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   10
         Left            =   2310
         TabIndex        =   43
         Top             =   525
         Width           =   990
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cliente:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   11
         Left            =   5355
         TabIndex        =   42
         Top             =   525
         Width           =   630
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cod. Titular:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   12
         Left            =   105
         TabIndex        =   41
         Top             =   930
         Width           =   990
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "CPF Titular:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   13
         Left            =   2310
         TabIndex        =   40
         Top             =   930
         Width           =   930
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Titular:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   14
         Left            =   5355
         TabIndex        =   39
         Top             =   930
         Width           =   570
      End
   End
   Begin VB.Frame Frame2 
      Height          =   1620
      Left            =   195
      TabIndex        =   34
      Top             =   5820
      Width           =   3840
      Begin VB.TextBox txtFields 
         DataField       =   "servicoconsulta"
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
         Height          =   300
         Index           =   7
         Left            =   2040
         TabIndex        =   16
         Top             =   600
         Width           =   1350
      End
      Begin VB.TextBox txtFields 
         DataField       =   "autorizacao"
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
         Height          =   300
         Index           =   8
         Left            =   2040
         TabIndex        =   17
         Top             =   1125
         Width           =   1110
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Informações sobre Cheque"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   20
         TabIndex        =   68
         Top             =   120
         Width           =   3800
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Autorização:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   8
         Left            =   240
         TabIndex        =   57
         Top             =   1155
         Width           =   1020
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Serviço/Consulta:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   7
         Left            =   240
         TabIndex        =   36
         Top             =   637
         Width           =   1440
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   195
      TabIndex        =   29
      Top             =   2895
      Width           =   6750
      Begin VB.TextBox txtFields 
         BackColor       =   &H00C0FFFF&
         DataField       =   "numero"
         DataSource      =   "cheques"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   915
         Locked          =   -1  'True
         TabIndex        =   58
         Top             =   480
         Width           =   1260
      End
      Begin VB.TextBox txtFields 
         DataField       =   "numerocheque"
         DataSource      =   "cheques"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   4
         Left            =   915
         TabIndex        =   4
         Top             =   1220
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Bancos, Agências e Contas Correntes"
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
         Left            =   3555
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   435
         Width           =   3135
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         CausesValidation=   0   'False
         DataField       =   "emissao"
         DataSource      =   "cheques"
         Height          =   300
         Left            =   3675
         TabIndex        =   5
         Top             =   1215
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   529
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
         Left            =   5445
         TabIndex        =   6
         Top             =   1215
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   12648447
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
         Bindings        =   "Cadastrocheques.frx":7FE6
         DataField       =   "Agencia1"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   3675
         TabIndex        =   2
         Top             =   840
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "agencia"
         BoundColumn     =   "chaveunica"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "Cadastrocheques.frx":7FFD
         DataField       =   "conta"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   5445
         TabIndex        =   3
         Top             =   840
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Numero1"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dbcombo1 
         Bindings        =   "Cadastrocheques.frx":8012
         DataField       =   "banco"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   915
         TabIndex        =   1
         Top             =   840
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "nome"
         BoundColumn     =   "Codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Conta:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   3
         Left            =   4920
         TabIndex        =   67
         Top             =   900
         Width           =   525
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Agencia:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   2
         Left            =   2970
         TabIndex        =   66
         Top             =   900
         Width           =   705
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Banco:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   1
         Left            =   180
         TabIndex        =   65
         Top             =   900
         Width           =   540
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Dados do Cheque"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   30
         TabIndex        =   64
         Top             =   120
         Width           =   6695
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nr.Doc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   210
         Index           =   17
         Left            =   180
         TabIndex        =   59
         Top             =   525
         Width           =   525
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Cheque:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   4
         Left            =   180
         TabIndex        =   33
         Top             =   1265
         Width           =   690
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   5
         Left            =   4920
         TabIndex        =   32
         Top             =   1260
         Width           =   480
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Emissão:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   6
         Left            =   2970
         TabIndex        =   31
         Top             =   1260
         Width           =   750
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00D9EEF2&
      Caption         =   "Consultar - < F6 >"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   945
      Left            =   240
      TabIndex        =   27
      Top             =   345
      Width           =   11580
      Begin VB.OptionButton opBuscaTitular 
         BackColor       =   &H00D9EEF2&
         Caption         =   "Titular"
         Height          =   225
         Left            =   1140
         TabIndex        =   86
         Top             =   270
         Width           =   930
      End
      Begin VB.OptionButton opBuscaCliente 
         BackColor       =   &H00D9EEF2&
         Caption         =   "Cliente"
         Height          =   210
         Left            =   135
         TabIndex        =   85
         Top             =   270
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.TextBox Banco 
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
         Left            =   810
         TabIndex        =   80
         Top             =   570
         Width           =   1395
      End
      Begin VB.TextBox agencia 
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
         Left            =   3045
         TabIndex        =   79
         Top             =   555
         Width           =   1395
      End
      Begin VB.TextBox conta 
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
         Left            =   5235
         TabIndex        =   78
         Top             =   570
         Width           =   1395
      End
      Begin VB.TextBox txtEnvelope 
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
         Left            =   9975
         TabIndex        =   77
         Top             =   525
         Width           =   1395
      End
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
         Left            =   9420
         TabIndex        =   60
         Top             =   225
         Width           =   1395
      End
      Begin VB.TextBox conscpf 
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
         Left            =   7200
         TabIndex        =   53
         Top             =   195
         Width           =   1560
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
         Left            =   7530
         TabIndex        =   51
         Top             =   585
         Width           =   1185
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
         Left            =   2130
         TabIndex        =   28
         Top             =   225
         Width           =   4410
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Banco"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   60
         TabIndex        =   84
         Top             =   600
         Width           =   495
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Agencia"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   2295
         TabIndex        =   83
         Top             =   585
         Width           =   660
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Conta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   4485
         TabIndex        =   82
         Top             =   600
         Width           =   480
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Envelope Dep."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   8790
         TabIndex        =   81
         Top             =   600
         Width           =   1155
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   11040
         Picture         =   "Cadastrocheques.frx":8027
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Nr.Doc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   8775
         TabIndex        =   61
         Top             =   255
         Width           =   525
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "CPF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   6765
         TabIndex        =   54
         Top             =   240
         Width           =   315
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Cheque"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   6765
         TabIndex        =   52
         Top             =   615
         Width           =   645
      End
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Histórico - F5"
      Height          =   270
      Left            =   7440
      TabIndex        =   26
      Top             =   2280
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
      TabIndex        =   24
      Top             =   2775
      Width           =   30
   End
   Begin VB.CommandButton Command1 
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
      Height          =   375
      Index           =   0
      Left            =   10200
      TabIndex        =   0
      Top             =   1920
      Width           =   495
   End
   Begin MSAdodcLib.Adodc historico 
      Height          =   435
      Left            =   4140
      Top             =   1485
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
      RecordSource    =   "select * from MoviSituCH where chaveunica=null"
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
      Top             =   1470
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
      Top             =   1620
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
      Top             =   1395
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
      Height          =   345
      Left            =   10200
      Top             =   2400
      Visible         =   0   'False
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin MSAdodcLib.Adodc clientes 
      Height          =   420
      Left            =   6405
      Top             =   2190
      Visible         =   0   'False
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   741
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
      RecordSource    =   "select * from clientes where codigo=null order by nome "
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
      Height          =   420
      Left            =   6360
      Top             =   2205
      Visible         =   0   'False
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   741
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
      Left            =   10440
      TabIndex        =   49
      Text            =   "S"
      Top             =   2280
      Width           =   1260
   End
   Begin VB.TextBox chaveunica 
      BackColor       =   &H0080FFFF&
      DataField       =   "chaveid"
      DataSource      =   "cheques"
      Height          =   330
      Left            =   7800
      TabIndex        =   48
      Top             =   2400
      Visible         =   0   'False
      Width           =   1260
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Cadastrocheques.frx":9D21
      Height          =   960
      Left            =   4080
      TabIndex        =   20
      Top             =   6465
      Width           =   7710
      _ExtentX        =   13600
      _ExtentY        =   1693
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
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2145,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   959,811
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3539,906
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame6 
      Height          =   1620
      Left            =   6960
      TabIndex        =   45
      Top             =   2895
      Width           =   4890
      Begin VB.TextBox txtFields 
         DataField       =   "envelope"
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
         Height          =   300
         Index           =   1
         Left            =   1260
         TabIndex        =   9
         Top             =   1170
         Width           =   3525
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         CausesValidation=   0   'False
         DataField       =   "depositar"
         DataSource      =   "cheques"
         Height          =   315
         Left            =   1260
         TabIndex        =   7
         Top             =   465
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   12648447
         ForeColor       =   -2147483641
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
      Begin MSDataListLib.DataCombo dbcombo4 
         Bindings        =   "Cadastrocheques.frx":9D39
         DataField       =   "contadeposito"
         DataSource      =   "cheques"
         Height          =   330
         Left            =   1260
         TabIndex        =   8
         Top             =   810
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Numero1"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
         Caption         =   "Envelope"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   0
         Left            =   90
         TabIndex        =   75
         Top             =   1215
         Width           =   750
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Situação do Cheque"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   -105
         TabIndex        =   72
         Top             =   105
         Width           =   4950
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Depositar Dia:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   210
         Index           =   15
         Left            =   90
         TabIndex        =   47
         Top             =   480
         Width           =   1125
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         Caption         =   "Na Conta:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   16
         Left            =   75
         TabIndex        =   46
         Top             =   825
         Width           =   1380
      End
   End
   Begin VB.CommandButton Command8 
      BackColor       =   &H00DDECEE&
      Caption         =   "Remover &Ocorrência"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Left            =   9345
      Picture         =   "Cadastrocheques.frx":9D4E
      TabIndex        =   71
      Top             =   6180
      Width           =   2430
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "Cadastrocheques.frx":A190
      Height          =   330
      Left            =   6060
      TabIndex        =   19
      Top             =   5865
      Width           =   5715
      _ExtentX        =   10081
      _ExtentY        =   582
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
      Caption         =   "Situação Bancária"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   18
      Left            =   4080
      TabIndex        =   76
      Top             =   5925
      Width           =   1425
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   135
      Left            =   0
      Top             =   8460
      Width           =   11925
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   810
      Left            =   7635
      Picture         =   "Cadastrocheques.frx":A1AA
      Top             =   7545
      Width           =   2760
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00C8E4EA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ocorrências do Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   4080
      TabIndex        =   73
      Top             =   6195
      Width           =   5265
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "DinnamuS - Cadastro de Cheques"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DCF9FA&
      Height          =   330
      Left            =   120
      TabIndex        =   63
      Top             =   0
      Width           =   4695
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   930
      Left            =   195
      TabIndex        =   62
      Top             =   7485
      Width           =   11580
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   345
      Left            =   0
      Top             =   0
      Width           =   12090
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8355
      Left            =   0
      Top             =   240
      Width           =   165
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8385
      Left            =   11880
      Top             =   240
      Width           =   210
   End
End
Attribute VB_Name = "Cadastrocheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Banco_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 13 Then
     
        agencia.SetFocus
    
End If
EventosCheques KeyCode

End Sub

Private Sub chaveunica_Change()
On Error GoTo eroror
     If cheques.Recordset.AbsolutePosition > 0 Then
 
        historico.RecordSource = "select * from MoviSituCH where num=" & Val(chaveunica) & " order by chaveunica"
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
 Cadastrocheques.Enabled = True
            cadclientes.Show 1
End Sub

Private Sub Command10_Click()
On Error GoTo skdjsk

If cheques.Recordset.AbsolutePosition > 0 Then
    refaz = "N"
    cadclientes.CODCONSULTA = txtfields(9)
    cadclientes.Show 1
End If
Exit Sub
skdjsk:
MsgBox Err.Description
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
RelatoriosCheque.Show 1
End Sub

Private Sub Command9_Click()
On Error GoTo skdjsk
If cheques.Recordset.AbsolutePosition > 0 Then
     If MsgBox("Deseja consultar o Historico do Cliente?", vbYesNo, "Auditoria dos Cheques") = vbYes Then
        refaz = "N"
        HistoricoCheque.Show 1
    End If
End If
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub conscheque_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erorork
If KeyCode = 13 Then
 
        txtEnvelope.SetFocus
  
End If

EventosCheques KeyCode
Exit Sub
erorork:
MsgBox Err.Description
End Sub
Sub EventosCheques(KeyCode As Integer)
On Error Resume Next
If KeyCode >= 32 Then
   ConsultaCheques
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

End Sub
Function ConsultaCheques()
On Error GoTo sdkjskds
     With cheques.Recordset
           
              Dim cStringSQl1 As String
              Dim cStringSQl2 As String
              Dim cStringSQl3 As String
              Dim cStringSQl4 As String
              Dim cStringSQl5 As String
              Dim cStringSQL As String
               
              cStringSQl1 = IIf(Len(Trim(Banco)) > 0, "banco like '" & Banco & "%'", "")
              cStringSQl2 = IIf(Len(Trim(conscheque)) > 0, "numerocheque like '" & conscheque & "%'", "")
              cStringSQl3 = IIf(Len(Trim(agencia)) > 0, "agencia1 like '" & agencia & "%'", "")
              cStringSQl4 = IIf(Len(Trim(conta)) > 0, "conta like '" & conta & "%'", "")
              cStringSQl6 = " and loja=" & Form1.lojaAtual.Recordset!codigo
              
              cStringSQl5 = IIf(Len(Trim(txtEnvelope)) > 0, "ENVELOPE like '" & txtEnvelope & "%'", "")
              
              cStringSQL = IIf(Len(Trim(cStringSQl1)) > 0, cStringSQl1, " 1=1 ") & " and " & IIf(Len(Trim(cStringSQl2)) > 0, cStringSQl2, " 1=1 ") & " AND " & IIf(Len(Trim(cStringSQl3)) > 0, cStringSQl3, " 1=1 ") & " AND " & IIf(Len(Trim(cStringSQl4)) > 0, cStringSQl4, " 1=1 ") & " AND " & IIf(Len(Trim(cStringSQl5)) > 0, cStringSQl5, " 1=1 ") & cStringSQl6
              If Len(Trim(cStringSQL)) > 0 Then
                 cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  " & cStringSQL
                 cheques.Refresh
              End If
    End With
        
         
        
Exit Function
sdkjskds:
MsgBox Err.Description
Resume Next
End Function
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
                  If opBuscaCliente.Value Then
                    cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  cpfcliente like '" & conscpf & "%' order by cpfcliente"
                  Else
                    cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  cpftitular like '" & conscpf & "%' order by cpftitular"
                  End If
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

Private Sub conta_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
 
        conscheque.SetFocus
  
End If
EventosCheques KeyCode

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
                                     !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "movisituch")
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
        
         
         datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  emissao>=datevalue('" & datai & "') and emissao<=datevalue('" & dataf & "')"
         datPrimaryRs.Refresh
         
         

         
      ElseIf Compensar.Value = True Then
         
         datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  compensado >=datevalue('" & datai & "') and compensado<=datevalue('" & dataf & "')"
         datPrimaryRs.Refresh
         
      ElseIf Vencimento.Value = True Then
         datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND  depositar >=datevalue('" & datai & "') and depositar<=datevalue('" & dataf & "')"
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

Private Sub DBCombo1_LostFocus()
On Error GoTo dkjfkdj
If IsNumeric(dbcombo1.BoundText) Then
  agencias.RecordSource = "select * from agencia where codbanco='" & Val(dbcombo1.BoundText) & "'"
Else
  agencias.RecordSource = "select * from agencia"
End If
agencias.Refresh

Exit Sub
dkjfkdj:
MsgBox Err.Description
End Sub

Private Sub DBCombo2_Click(area As Integer)
On Error GoTo erororo
                
                 
                 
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

Private Sub DBCombo2_LostFocus()
On Error GoTo erorori

If IsNumeric(dbcombo2.BoundText) Then
   contas.RecordSource = "select * from contacorrente where codagencia=" & Val(dbcombo2.BoundText)
Else
    contas.RecordSource = "select * from contacorrente "
End If
contas.Refresh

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
           txtfields(1).SetFocus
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
  
   
   With clientes.Recordset
            If .RecordCount > 0 Then
                If Len(Trim(dbcombo5)) > 0 Then
                 .MoveFirst
                 .Find ("nome='" & dbcombo5 & "'")
                 
               If .EOF Then
                  MsgBox "Cliente não cadastrado"
                  dbcombo5 = ""
                  Exit Sub
                  
               Else
                 txtfields(10) = IIf(IsNull(!CPF), "", !CPF)
                 txtfields(9) = !codigo
               End If
               End If
               End If
            End With
      txtfields(12).SetFocus
End If
Exit Sub
ERRORO:
MsgBox Err.Description
End Sub

Private Sub DBCombo5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skljskjs
If Len(Trim(dbcombo5)) > 0 Then
   If KeyCode >= 32 And (KeyCode <> vbKeyDown And KeyCode <> vbKeyUp) Then
      clientes.RecordSource = "select * from clientes where nome like '" & dbcombo5 & "%'"
      clientes.Refresh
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
 With cadclientes.dtcli1.Recordset
            If .RecordCount > 0 Then
                If Len(Trim(dbcombo5)) > 0 Then
                .MoveFirst
                 .Find ("nome='" & dbcombo5 & "'")
                If .EOF Then
                    MsgBox "Cliente não cadastrado"
                    dbcombo5 = ""
                    dbcombo5.SetFocus
                Else
                   txtfields(10) = IIf(IsNull(!CPF), "", !CPF)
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
   txtfields(7).SetFocus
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
                        
                        txtfields(7).SetFocus
                    Else
                        txtfields(13) = IIf(IsNull(!CPF), "", !CPF)
                        txtfields(12) = !codigo
                       
                    End If
                 End If
            End With
            End If
            txtfields(7).SetFocus
            Exit Sub
ERORIRJ:
            MsgBox Err.Description
End Sub

Private Sub DBGrid1_HeadClick(ByVal ColIndex As Integer)
  Select Case ColIndex
                   Case 0
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by numero"
                   Case 1
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by emissao"
                   Case 2
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by numerocheque"
                   Case 3
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by nomecliente"
                   Case 4
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by valor"
                   Case 5
                        datPrimaryRs.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND order by depositar"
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
           refaz = "S"
        End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

 
 
 

Private Sub cmdAdd_Click()
      
  On Error GoTo AddErr
   
   With cheques.Recordset
   'DatPrimaryRs.RecordSource = "select * from cheques order by val(numero)"
   
   
  .AddNew
  '!numero = nMaior
  !chaveid = GerarNovoCodigoTabela(cheques.ConnectionString, "cheques")
  !Emissao = Date
  !CODSITUACAO = "0"
  !LOJA = Form1.lojaAtual.Recordset!codigo
  !situacao = "A DEPOSITAR"
  !NomeCliente = ""
  !titular = ""
  
  dbcombo1.SetFocus
   End With
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
  'datagrade.Refresh
  If cheques.Recordset.AbsolutePosition > 0 Then
     If MsgBox("Confirma a exclusão do cheques?", vbYesNo) = vbYes Then
        With cheques.Recordset
             .Fields("REGISTRO_EXCLUIDO").Value = 1
             .UpdateBatch adAffectAllChapters
             If .RecordCount > 0 Then
                 If .AbsolutePosition > 0 Then .MoveNext
                 If .EOF Then .MoveLast
             End If
        End With
    End If
    cheques.Refresh
 End If
  
  
  
  Exit Sub
DeleteErr:
  MsgBox Err.Description
  Resume Next
End Sub


Private Sub cmdUpdate_Click()
  On Error GoTo UpdateErr
    With historico.Recordset
         If .RecordCount > 0 Then
            .MoveLast
            dDataMov = !Data
            cSituacao = !codsituacao1
            cNomeSituacao = !nomesituacao
         End If
    End With
    With cheques.Recordset
        If .AbsolutePosition > 0 Then
               nTotal = .RecordCount
               nRegistroatual = .AbsolutePosition
              !DATAMOV = dDataMov
              !CODSITUACAO = cSituacao
              !situacao = cNomeSituacao
              
              .Update
              cheques.RecordSource = "SELECT * FROM CHEQUES  WHERE  ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND CHAVEID=NULL"
              cheques.Refresh
              historico.RecordSource = "SELECT * FROM MoviSituCH WHERE CHAVEUNICA=NULL"
              historico.Refresh
        End If
    End With
Exit Sub
UpdateErr:
MsgBox Err.Description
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
              MaskEdBox5.SetFocus
               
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
     
    dbcombo4.SetFocus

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
       MsgBox "É necessario a digitação de um DATA DE DEPÓSITO o sistema assumira a data do Dia " & Date
       MaskEdBox5 = Date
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
                    !chaveunica = GerarNovoCodigoTabela(historico.ConnectionString, "MoviSituCh")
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
End Sub

Private Sub Nome_GotFocus()
           '
End Sub

Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo kdjkdjk
If Len(Trim(nome)) = 0 And KeyCode = 13 Then
    conscpf.SetFocus
End If
 If KeyCode >= 32 Then
               With cheques.Recordset
                    
                    
               If Len(nome) > 0 Then
                  If opBuscaCliente.Value Then
                    cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND   nomecliente like '" & nome & "%' order by nomecliente"
                  Else
                    cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND   titular like '" & nome & "%' order by titular"
                  End If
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
                  cheques.RecordSource = "select * from cheques where ISNULL(REGISTRO_EXCLUIDO,0) = 0 AND   numero like '" & Text1 & "%' order by numero"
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

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)


End Sub

Private Sub txtEnvelope_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
 
        DataGrid2.SetFocus
  
End If

EventosCheques KeyCode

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
               Case 1
                    txtfields(9).SetFocus
               Case 17
                    If Len(Trim(txtfields(17))) > 0 Then
                       cmdUpdate.SetFocus
                    Else
                        DataCombo1.SetFocus
                    End If
               Case 7, 9, 16
                    
                    If Index = 9 And Len(Trim(txtfields(9))) > 0 Then
                       clientes.RecordSource = "select * from clientes where codigo=" & Val(txtfields(9))
                       clientes.Refresh
                       With clientes.Recordset
                          
                           
                           If .RecordCount = 0 Then
                                MsgBox "Código não cadastrado!!!", vbInformation, "Consulta de Clientes"
                                txtfields(9) = ""
                                Exit Sub
                           Else
                               .MoveFirst
                               txtfields(10) = IIf(IsNull(!CPF), "", !CPF)
                               dbcombo5 = !nome
                               txtfields(10).SetFocus
                               Exit Sub
                           End If
                          
                      End With
                    End If
                    txtfields(Index + 1).SetFocus
                
                Case 8
                   cmdUpdate.SetFocus
                Case 10
                      If Len(Trim(txtfields(10))) > 0 Then
                      clientes.RecordSource = "select * from clientes where cpf ='" & Trim(txtfields(10)) & "'"
                      clientes.Refresh
                      
                      With clientes.Recordset
                           
                           If clientes.Recordset.RecordCount = 0 Then
                                MsgBox "CPF não cadastrado!!!", vbInformation, "Consulta de Clientes"
                                
                                If MsgBox("Deseja cadastrar Cliente ?", vbYesNo) = vbYes Then
                                   CadastraCli (txtfields(10))
                                   refaz = "N"
                                   txtfields(10).SetFocus
                                Else
                                   txtfields(10) = ""
                                   txtfields(10).SetFocus
                                End If
                                
                                
                                Exit Sub
                           Else
                               txtfields(9) = !codigo
                               dbcombo5 = IIf(IsNull(!nome), "", !nome)
                               If MsgBox("Deseja consultar o Historico do Cliente?", vbYesNo, "Auditoria dos Cheques") = vbYes Then
                                 refaz = "N"
                                 HistoricoCheque.Show 1
                               End If
                               
                           End If
                           'End If
                      End With
                      End If
                      dbcombo5.SetFocus
                    
                Case 12
                    If Len(Trim(txtfields(12))) > 0 Then
                      clientes.RecordSource = "select * from clientes where codigo='" & Trim(txtfields(12)) & "'"
                      clientes.Refresh
                      With clientes.Recordset
                            clientes.Refresh
                            'If .RecordCount > 0 Then
                            
                           '.MoveFirst
                           '.Find ("codigo=" & Val(txtFields(12)))
                           
                           If .RecordCount = 0 Then
                                MsgBox "Código não cadastrado!!!", vbInformation, "Consulta de Clientes"
                           Else
                               txtfields(13) = IIf(IsNull(!CPF), "", !CPF)
                               dbcombo6 = !nome
                               'MaskEdBox5.SetFocus
                           End If
                           
                           'End If
                           
                      End With
                      End If
                      txtfields(13).SetFocus
                    
                  Case 13
                      If Len(Trim(txtfields(13))) > 0 Then
                      clientes.RecordSource = "select * from clientes where cpf ='" & Trim(txtfields(13)) & "'"
                      clientes.Refresh
                      With clientes.Recordset
                      
                        'If .RecordCount > 0 Then
                            
                           ' .MoveFirst
                          ' .Find ("cpf='" & txtFields(13) & "'")
                      
                           If .RecordCount = 0 Then
                                MsgBox "CPF não cadastrado!!!", vbInformation, "Consulta de Clientes"
                                If MsgBox("Deseja cadastrar Cliente ?", vbYesNo) = vbYes Then
                                   refaz = "N"
                                   txtfields(13).SetFocus
                                   CadastraCli (txtfields(13))
                                   Exit Sub
                                   
                                Else
                                   txtfields(13) = ""
                                   txtfields(13).SetFocus
                                End If
                                                                
                           Else
                               txtfields(12) = !codigo
                               dbcombo6 = !nome
                           End If
                      
                         'End If
                      End With
                      End If
                      dbcombo6.SetFocus
                    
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
    cadclientes.dtcli1.RecordSource = "select max(codigo) as expr1 from clientes where loja=" & Form1.lojaAtual.Recordset!codigo
    cadclientes.dtcli1.Refresh
    cadclientes.dtcli1.Recordset.MoveLast
    If IsNull(cadclientes.dtcli1.Recordset!EXPR1) Then
       ncodcli = 1
    Else
       ncodcli = cadclientes.dtcli1.Recordset!EXPR1 + 1
    End If
    cadclientes.dtcli1.RecordSource = "select * from clientes where codigo=null"
    cadclientes.dtcli1.Refresh


            With cadclientes.dtcli1.Recordset
                 .AddNew
                 !codigo = ncodcli
                 !LOJA = Form1.lojaAtual.Recordset!codigo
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
