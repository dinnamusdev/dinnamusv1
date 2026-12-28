VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmEnviar 
   BackColor       =   &H00808080&
   BorderStyle     =   0  'None
   Caption         =   "Gerenciamento de Envio"
   ClientHeight    =   8850
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10515
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8850
   ScaleWidth      =   10515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer TimerEnvio 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   330
      Top             =   2055
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "GERENCIAMENTO DA FILA DE ENVIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8610
      Left            =   75
      TabIndex        =   0
      Top             =   120
      Width           =   10380
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   8955
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   330
         Width           =   1200
      End
      Begin VB.CommandButton cmdAtualizar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Atualizar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   1050
         Picture         =   "frmEnviar.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   330
         Width           =   1200
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   7350
         Left            =   75
         TabIndex        =   1
         Top             =   1155
         Width           =   10215
         _ExtentX        =   18018
         _ExtentY        =   12965
         _Version        =   393216
         Style           =   1
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "PENDENTES"
         TabPicture(0)   =   "frmEnviar.frx":0244
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label2"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "dbgFilaDestino_Log"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "dbgEnvio"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbgFilaDestino"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).ControlCount=   5
         TabCaption(1)   =   "ENVIADO"
         TabPicture(1)   =   "frmEnviar.frx":0260
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "dbgEnviando_Arquivos_Destino"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).Control(1)=   "dbgEnviando_Arquivos"
         Tab(1).Control(1).Enabled=   0   'False
         Tab(1).Control(2)=   "dbgEnviando_Arquivos_Destino_Log"
         Tab(1).Control(2).Enabled=   0   'False
         Tab(1).Control(3)=   "Label4"
         Tab(1).Control(3).Enabled=   0   'False
         Tab(1).Control(4)=   "Label3"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).ControlCount=   5
         Begin MSDataGridLib.DataGrid dbgFilaDestino 
            Height          =   1935
            Left            =   60
            TabIndex        =   2
            Top             =   3060
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   3413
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "NOME"
               Caption         =   "Loja"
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
               DataField       =   "email"
               Caption         =   "Email"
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
               DataField       =   "DataHoraEnviar"
               Caption         =   "Transmitir EM"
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
               DataField       =   "status"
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
            SplitCount      =   1
            BeginProperty Split0 
               MarqueeStyle    =   3
               BeginProperty Column00 
                  ColumnWidth     =   2954,835
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   3030,236
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1934,929
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1470,047
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgEnvio 
            Height          =   2265
            Left            =   45
            TabIndex        =   3
            Top             =   435
            Width           =   10050
            _ExtentX        =   17727
            _ExtentY        =   3995
            _Version        =   393216
            AllowUpdate     =   0   'False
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "NomeModulo"
               Caption         =   "Tipo"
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
               DataField       =   "IDRegistro"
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
               DataField       =   "NomeArquivo"
               Caption         =   "Arquivo"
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
               MarqueeStyle    =   3
               BeginProperty Column00 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1124,787
               EndProperty
               BeginProperty Column02 
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   5100,095
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgEnviando_Arquivos_Destino 
            Height          =   1905
            Left            =   -74955
            TabIndex        =   4
            Top             =   3060
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   3360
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "NOME"
               Caption         =   "Loja"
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
               DataField       =   "email"
               Caption         =   "Email"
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
               DataField       =   "DataHoraEnviar"
               Caption         =   "Transmitir EM"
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
               MarqueeStyle    =   3
               BeginProperty Column00 
                  ColumnWidth     =   3960
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   3525,166
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1934,929
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgEnviando_Arquivos 
            Height          =   2265
            Left            =   -74955
            TabIndex        =   5
            Top             =   345
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   3995
            _Version        =   393216
            AllowUpdate     =   0   'False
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "NomeModulo"
               Caption         =   "Tipo"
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
               DataField       =   "IDRegistro"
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
               DataField       =   "NomeArquivo"
               Caption         =   "Arquivo"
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
               MarqueeStyle    =   3
               BeginProperty Column00 
                  ColumnWidth     =   1709,858
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1154,835
               EndProperty
               BeginProperty Column02 
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   5025,26
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgFilaDestino_Log 
            Height          =   1755
            Left            =   60
            TabIndex        =   6
            Top             =   5445
            Width           =   10020
            _ExtentX        =   17674
            _ExtentY        =   3096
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   5
            BeginProperty Column00 
               DataField       =   "situacao"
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
            BeginProperty Column01 
               DataField       =   "DataHoraTransmissao"
               Caption         =   "Data/Hora Trans."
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
               DataField       =   "DataHoraRecepcao"
               Caption         =   "Data Hora Recepção"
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
               DataField       =   "DataHoraConfirmacao"
               Caption         =   "Data Hora Confirmação"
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
               DataField       =   "Mensagem"
               Caption         =   "Mensagem"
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
                  ColumnWidth     =   1620,284
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1860,095
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1980,284
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   2115,213
               EndProperty
               BeginProperty Column04 
                  Button          =   -1  'True
                  ColumnWidth     =   1874,835
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgEnviando_Arquivos_Destino_Log 
            Height          =   1845
            Left            =   -74940
            TabIndex        =   9
            Top             =   5355
            Width           =   10005
            _ExtentX        =   17648
            _ExtentY        =   3254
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
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   5
            BeginProperty Column00 
               DataField       =   "situacao"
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
            BeginProperty Column01 
               DataField       =   "DataHoraTransmissao"
               Caption         =   "Data/Hora Trans."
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
               DataField       =   "DataHoraRecepcao"
               Caption         =   "Data Hora Recepção"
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
               DataField       =   "DataHoraConfirmacao"
               Caption         =   "Data Hora Confirmação"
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
               DataField       =   "Mensagem"
               Caption         =   "Mensagem"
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
                  Alignment       =   2
                  ColumnWidth     =   1620,284
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1860,095
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   2145,26
               EndProperty
               BeginProperty Column04 
                  Button          =   -1  'True
                  ColumnWidth     =   1904,882
               EndProperty
            EndProperty
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "DESTINO DO ARQUIVO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   -74955
            TabIndex        =   11
            Top             =   2655
            Width           =   10020
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LOG DE ENVIO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   -74955
            TabIndex        =   10
            Top             =   4995
            Width           =   10035
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LOG DE ENVIO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   45
            TabIndex        =   8
            Top             =   5055
            Width           =   10035
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "DESTINO DO ARQUIVO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   45
            TabIndex        =   7
            Top             =   2715
            Width           =   10020
         End
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   780
         Left            =   105
         Picture         =   "frmEnviar.frx":027C
         Top             =   255
         Width           =   780
      End
      Begin VB.Label Label5 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   825
         Left            =   975
         TabIndex        =   13
         Top             =   270
         Width           =   9330
      End
   End
End
Attribute VB_Name = "frmEnviar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub cmdAtualizar_Click()
On Error GoTo kdjskdjsk

Set frmEnviar.dbgEnvio.DataSource = ListarFilaEnvio("", frmPrincipal.nCodigoLoja)

Set frmEnviar.dbgEnviando_Arquivos.DataSource = ListarFilaEnvio("ENVIADO", frmPrincipal.nCodigoLoja)

Exit Sub
kdjskdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
Me.Hide
End Sub

Private Sub dbgEnviando_Arquivos_Destino_Log_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo kdjskdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgEnviando_Arquivos_Destino_Log.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If LCase(dbgEnviando_Arquivos_Destino_Log.Columns(ColIndex).DataField) = "mensagem" Then
            frmMensagem.txtMsg = .Fields("mensagem").value
            frmMensagem.Show , Me
        End If
     End If
End With



Exit Sub
kdjskdjsk:
MsgBox Err.Description

End Sub

Private Sub dbgEnviando_Arquivos_Destino_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkfjdkj


If Not dbgEnviando_Arquivos_Destino.DataSource Is Nothing Then
   Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgEnviando_Arquivos_Destino.DataSource
    With rstTmp
         If .AbsolutePosition > 0 Then
    
            Set dbgEnviando_Arquivos_Destino_Log.DataSource = ListarFilaEnvio_Destino_Log(.Fields("id").value)
            
         Else
         
            Set dbgEnviando_Arquivos_Destino_Log.DataSource = ListarFilaEnvio_Destino_Log(-1)
            
         End If
         
    End With
End If

Exit Sub
dkfjdkj:
MsgBox Err.Description

End Sub

Private Sub dbgEnviando_Arquivos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = frmEnviar.dbgEnviando_Arquivos.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        
        Set frmEnviar.dbgEnviando_Arquivos_Destino.DataSource = ListarFilaEnvio_Destino(.Fields("id").value, "ENVIADO")
        
        
     Else
        Set frmEnviar.dbgEnviando_Arquivos_Destino.DataSource = Nothing
     End If
     
End With

dbgEnviando_Arquivos_Destino_RowColChange 0, 0

Exit Sub
skdjsjk:
MsgBox Err.Description

End Sub

Private Sub dbgEnvio_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = frmEnviar.dbgEnvio.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Dim vrMarcacao As Variant
        vrMarcacao = rstTmp.Bookmark
        
        Set frmEnviar.dbgFilaDestino.DataSource = ListarFilaEnvio_Destino(.Fields("id").value, "")
        
        rstTmp.Bookmark = vrMarcacao
        
        
        
     Else
        Set frmEnviar.dbgFilaDestino.DataSource = Nothing
     End If
     
End With

dbgFilaDestino_RowColChange 0, 0

Exit Sub
skdjsjk:
MsgBox Err.Description
End Sub

Function EnviarArquivo() As Boolean
On Error GoTo dkfjdkj


Dim rstTmp As New ADODB.Recordset

Set rstTmp = ListarFilaEnvio("", frmPrincipal.nCodigoLoja)
If rstTmp.State <> 0 Then
    With rstTmp
         If .RecordCount > 0 Then
            Transmissor_EnviarArquivo .Fields("ID").value
         End If
    End With

End If


EnviarArquivo = True

Exit Function
dkfjdkj:
MsgBox Err.Description
End Function

Private Sub dbgFilaDestino_Log_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo kdjskdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgFilaDestino_Log.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If LCase(dbgFilaDestino_Log.Columns(ColIndex).DataField) = "mensagem" Then
            frmMensagem.txtMsg = .Fields("mensagem").value
            frmMensagem.Show , Me
        End If
     End If
End With



Exit Sub
kdjskdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgFilaDestino_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkfjdkj


If Not dbgFilaDestino.DataSource Is Nothing Then
   Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgFilaDestino.DataSource
    With rstTmp
         If .AbsolutePosition > 0 Then
    
            Set dbgFilaDestino_Log.DataSource = ListarFilaEnvio_Destino_Log(.Fields("id").value)
            
         Else
            Set dbgFilaDestino_Log.DataSource = ListarFilaEnvio_Destino_Log(-1)
         End If
         
    End With
End If

Exit Sub
dkfjdkj:
MsgBox Err.Description

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)

'SSTab1.TabCaption(PreviousTab) = LCase(SSTab1.TabCaption(PreviousTab))
'SSTab1.TabCaption(SSTab1.TabIndex) = UCase(SSTab1.TabCaption(SSTab1.TabIndex))

End Sub

Private Sub TimerEnvio_Timer()

EnviarArquivo
End Sub
