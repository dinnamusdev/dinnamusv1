VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmPrincipal 
   Caption         =   "Sincronizador DinnamuS 1.0"
   ClientHeight    =   9525
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11235
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9525
   ScaleWidth      =   11235
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Status 
      Caption         =   "Status Processamento"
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
      Left            =   3840
      TabIndex        =   16
      Top             =   105
      Width           =   7290
      Begin VB.Label status_leitura 
         Height          =   270
         Left            =   105
         TabIndex        =   17
         Top             =   270
         Width           =   6915
      End
   End
   Begin TabDlg.SSTab SSTab2 
      Height          =   8460
      Left            =   75
      TabIndex        =   2
      Top             =   915
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   14923
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "ENVIO"
      TabPicture(0)   =   "frmPrincipal.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "SincronismoDinnamuS"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "RECEPÇÃO"
      TabPicture(1)   =   "frmPrincipal.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame SincronismoDinnamuS 
         Caption         =   "Envio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7800
         Left            =   -74835
         TabIndex        =   4
         Top             =   465
         Width           =   10770
         Begin TabDlg.SSTab SSTab1 
            Height          =   7470
            Left            =   90
            TabIndex        =   5
            Top             =   240
            Width           =   10575
            _ExtentX        =   18653
            _ExtentY        =   13176
            _Version        =   393216
            Tabs            =   2
            TabsPerRow      =   2
            TabHeight       =   520
            TabCaption(0)   =   "Geral"
            TabPicture(0)   =   "frmPrincipal.frx":0038
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label2"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Frame1"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "txtLog"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "cmdEnvioManual"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).ControlCount=   4
            TabCaption(1)   =   "Configurações"
            TabPicture(1)   =   "frmPrincipal.frx":0054
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "dtHistorico"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "txtLogHistoricoEnvio"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "lsLog"
            Tab(1).Control(2).Enabled=   0   'False
            Tab(1).Control(3)=   "cmdRemoverLocal"
            Tab(1).Control(3).Enabled=   0   'False
            Tab(1).Control(4)=   "cmdLocalGravacaoEnvio"
            Tab(1).Control(4).Enabled=   0   'False
            Tab(1).Control(5)=   "Timer1_Envio"
            Tab(1).Control(5).Enabled=   0   'False
            Tab(1).Control(6)=   "cmdAdicionarAgendamento"
            Tab(1).Control(6).Enabled=   0   'False
            Tab(1).Control(7)=   "cmdRemoverAgendamento"
            Tab(1).Control(7).Enabled=   0   'False
            Tab(1).Control(8)=   "dbgAgendaEnvio"
            Tab(1).Control(8).Enabled=   0   'False
            Tab(1).Control(9)=   "dbgHistoricoEnvio"
            Tab(1).Control(9).Enabled=   0   'False
            Tab(1).Control(10)=   "dbgLocalGravacaoEnvio"
            Tab(1).Control(10).Enabled=   0   'False
            Tab(1).Control(11)=   "Label10"
            Tab(1).Control(11).Enabled=   0   'False
            Tab(1).Control(12)=   "Label1"
            Tab(1).Control(12).Enabled=   0   'False
            Tab(1).Control(13)=   "Label8"
            Tab(1).Control(13).Enabled=   0   'False
            Tab(1).Control(14)=   "Label3"
            Tab(1).Control(14).Enabled=   0   'False
            Tab(1).ControlCount=   15
            Begin MSComCtl2.DTPicker dtHistorico 
               Height          =   285
               Left            =   -69780
               TabIndex        =   31
               Top             =   2430
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   503
               _Version        =   393216
               Format          =   59047937
               CurrentDate     =   40273
            End
            Begin RichTextLib.RichTextBox txtLogHistoricoEnvio 
               Height          =   2820
               Left            =   -74895
               TabIndex        =   30
               Top             =   4440
               Width           =   10320
               _ExtentX        =   18203
               _ExtentY        =   4974
               _Version        =   393217
               ReadOnly        =   -1  'True
               ScrollBars      =   3
               TextRTF         =   $"frmPrincipal.frx":0070
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Courier New"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.ListBox lsLog 
               Height          =   1620
               Left            =   -74880
               TabIndex        =   28
               Top             =   2760
               Width           =   3720
            End
            Begin VB.CommandButton cmdRemoverLocal 
               Caption         =   "Remover"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   -66165
               TabIndex        =   27
               Top             =   2115
               Width           =   1620
            End
            Begin VB.CommandButton cmdLocalGravacaoEnvio 
               Caption         =   "Adicionar Local De Gravação"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   -68925
               TabIndex        =   26
               Top             =   2115
               Width           =   2745
            End
            Begin VB.Timer Timer1_Envio 
               Interval        =   1000
               Left            =   -65760
               Top             =   1275
            End
            Begin VB.CommandButton cmdEnvioManual 
               Caption         =   "Envio Manual"
               Height          =   375
               Left            =   3720
               TabIndex        =   13
               Top             =   1485
               Width           =   1425
            End
            Begin VB.TextBox txtLog 
               Height          =   4965
               Left            =   120
               Locked          =   -1  'True
               MultiLine       =   -1  'True
               ScrollBars      =   3  'Both
               TabIndex        =   12
               Top             =   2355
               Width           =   10350
            End
            Begin VB.CommandButton cmdAdicionarAgendamento 
               Caption         =   "Adicionar Agendamento"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   -71820
               TabIndex        =   10
               Top             =   2130
               Width           =   2865
            End
            Begin VB.CommandButton cmdRemoverAgendamento 
               Caption         =   "Remover Agendamento"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   -74880
               TabIndex        =   9
               Top             =   2145
               Width           =   3045
            End
            Begin VB.Frame Frame1 
               Caption         =   "Envio Realizados"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1890
               Left            =   165
               TabIndex        =   6
               Top             =   240
               Width           =   5100
               Begin VB.CheckBox chkEnvioTotal 
                  Caption         =   "Envio Total"
                  Height          =   255
                  Left            =   3630
                  TabIndex        =   50
                  Top             =   915
                  Width           =   1185
               End
               Begin VB.CommandButton cmdReevio 
                  Caption         =   "Re-Envio Manual"
                  Height          =   375
                  Left            =   3540
                  TabIndex        =   7
                  Top             =   360
                  Width           =   1485
               End
               Begin MSDataGridLib.DataGrid dbgEnvio 
                  Height          =   1380
                  Left            =   60
                  TabIndex        =   8
                  Top             =   360
                  Width           =   3435
                  _ExtentX        =   6059
                  _ExtentY        =   2434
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
                  ColumnCount     =   3
                  BeginProperty Column00 
                     DataField       =   "id"
                     Caption         =   "id"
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
                  BeginProperty Column02 
                     DataField       =   "Hora"
                     Caption         =   "Hora"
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
                        ColumnWidth     =   555,024
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   1110,047
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   1035,213
                     EndProperty
                  EndProperty
               End
            End
            Begin MSDataGridLib.DataGrid dbgAgendaEnvio 
               Height          =   1410
               Left            =   -74880
               TabIndex        =   11
               Top             =   720
               Width           =   5910
               _ExtentX        =   10425
               _ExtentY        =   2487
               _Version        =   393216
               AllowUpdate     =   0   'False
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
               ColumnCount     =   9
               BeginProperty Column00 
                  DataField       =   "HoraAgendaSinc"
                  Caption         =   "Hora"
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
               BeginProperty Column01 
                  DataField       =   "Ativo"
                  Caption         =   "Ativo"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column02 
                  DataField       =   "Seg"
                  Caption         =   "Seg"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column03 
                  DataField       =   "Ter"
                  Caption         =   "Ter"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column04 
                  DataField       =   "Qua"
                  Caption         =   "Qua"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column05 
                  DataField       =   "Qui"
                  Caption         =   "Qui"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column06 
                  DataField       =   "Sex"
                  Caption         =   "Sex"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   "0,000E+00"
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column07 
                  DataField       =   "Sab"
                  Caption         =   "Sab"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column08 
                  DataField       =   "Dom"
                  Caption         =   "Dom"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               SplitCount      =   1
               BeginProperty Split0 
                  BeginProperty Column00 
                     ColumnWidth     =   1080
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   555,024
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   494,929
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   524,976
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   450,142
                  EndProperty
                  BeginProperty Column05 
                     ColumnWidth     =   494,929
                  EndProperty
                  BeginProperty Column06 
                     ColumnWidth     =   524,976
                  EndProperty
                  BeginProperty Column07 
                     ColumnWidth     =   540,284
                  EndProperty
                  BeginProperty Column08 
                     ColumnWidth     =   555,024
                  EndProperty
               EndProperty
            End
            Begin MSDataGridLib.DataGrid dbgHistoricoEnvio 
               Height          =   1665
               Left            =   -71145
               TabIndex        =   19
               Top             =   2760
               Width           =   6600
               _ExtentX        =   11642
               _ExtentY        =   2937
               _Version        =   393216
               AllowUpdate     =   0   'False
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
               ColumnCount     =   5
               BeginProperty Column00 
                  DataField       =   "DataAgenda"
                  Caption         =   "Dt.Agend"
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
                  DataField       =   "HoraAgenda"
                  Caption         =   "Hr, Agend."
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
               BeginProperty Column02 
                  DataField       =   "situacao"
                  Caption         =   "Sit,(Dbl+Click - Detalhar)"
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
                  DataField       =   "DataInicio"
                  Caption         =   "Dt.Início"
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
                  DataField       =   "HoraInicio"
                  Caption         =   "Hr.Inicio"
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
                     ColumnWidth     =   1124,787
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   824,882
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   2069,858
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   1140,095
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   794,835
                  EndProperty
               EndProperty
            End
            Begin MSDataGridLib.DataGrid dbgLocalGravacaoEnvio 
               Height          =   1380
               Left            =   -68955
               TabIndex        =   24
               Top             =   735
               Width           =   4410
               _ExtentX        =   7779
               _ExtentY        =   2434
               _Version        =   393216
               AllowUpdate     =   0   'False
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
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   "LocalGravacaoArq"
                  Caption         =   "Local Gravação"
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
                     ColumnWidth     =   3704,882
                  EndProperty
               EndProperty
            End
            Begin VB.Label Label10 
               Caption         =   "Log de Envio"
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
               Left            =   -74880
               TabIndex        =   29
               Top             =   2550
               Width           =   2550
            End
            Begin VB.Label Label1 
               Caption         =   "Locais de Gravação"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   -68955
               TabIndex        =   25
               Top             =   450
               Width           =   2310
            End
            Begin VB.Label Label8 
               Caption         =   "Histórico"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   -71130
               TabIndex        =   18
               Top             =   2505
               Width           =   2760
            End
            Begin VB.Label Label2 
               Caption         =   "Log"
               Height          =   270
               Left            =   150
               TabIndex        =   15
               Top             =   2160
               Width           =   1230
            End
            Begin VB.Label Label3 
               Caption         =   "Agendamento do Envio - <Espaço - Troca Valores >"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   -74820
               TabIndex        =   14
               Top             =   450
               Width           =   5190
            End
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Recepção"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7725
         Left            =   195
         TabIndex        =   3
         Top             =   555
         Width           =   10695
         Begin TabDlg.SSTab SSTab3 
            Height          =   7290
            Left            =   120
            TabIndex        =   32
            Top             =   285
            Width           =   10485
            _ExtentX        =   18494
            _ExtentY        =   12859
            _Version        =   393216
            Tabs            =   2
            TabsPerRow      =   2
            TabHeight       =   520
            TabCaption(0)   =   "Geral"
            TabPicture(0)   =   "frmPrincipal.frx":00F0
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label5"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Label6"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "Frame3"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "txtLogRec"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).Control(4)=   "cmdRecepcaoManual"
            Tab(0).Control(4).Enabled=   0   'False
            Tab(0).Control(5)=   "txtPastaPadraoRecebimento"
            Tab(0).Control(5).Enabled=   0   'False
            Tab(0).Control(6)=   "chkReceberAutomatico"
            Tab(0).Control(6).Enabled=   0   'False
            Tab(0).Control(7)=   "cmdTrocarPastaReceber"
            Tab(0).Control(7).Enabled=   0   'False
            Tab(0).Control(8)=   "Timer1_Receber"
            Tab(0).Control(8).Enabled=   0   'False
            Tab(0).ControlCount=   9
            TabCaption(1)   =   "Recebimento Automatico"
            TabPicture(1)   =   "frmPrincipal.frx":010C
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "Label7"
            Tab(1).Control(1)=   "lsLogReceber"
            Tab(1).Control(2)=   "txtLogsRecepcao"
            Tab(1).Control(3)=   "dtRecebimentos"
            Tab(1).ControlCount=   4
            Begin MSComCtl2.DTPicker dtRecebimentos 
               Height          =   300
               Left            =   -73125
               TabIndex        =   49
               Top             =   390
               Width           =   2010
               _ExtentX        =   3545
               _ExtentY        =   529
               _Version        =   393216
               Format          =   59047937
               CurrentDate     =   40275
            End
            Begin RichTextLib.RichTextBox txtLogsRecepcao 
               Height          =   4725
               Left            =   -74850
               TabIndex        =   48
               Top             =   2355
               Width           =   10170
               _ExtentX        =   17939
               _ExtentY        =   8334
               _Version        =   393217
               ScrollBars      =   3
               TextRTF         =   $"frmPrincipal.frx":0128
            End
            Begin VB.ListBox lsLogReceber 
               Height          =   1620
               Left            =   -74820
               TabIndex        =   46
               Top             =   720
               Width           =   3720
            End
            Begin VB.Timer Timer1_Receber 
               Enabled         =   0   'False
               Interval        =   1000
               Left            =   6570
               Top             =   735
            End
            Begin VB.CommandButton cmdTrocarPastaReceber 
               Caption         =   "..."
               Height          =   375
               Left            =   3795
               TabIndex        =   45
               Top             =   780
               Width           =   525
            End
            Begin VB.CheckBox chkReceberAutomatico 
               Caption         =   "Receber Automaticamente"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   1380
               TabIndex        =   44
               Top             =   540
               Width           =   3105
            End
            Begin VB.TextBox txtPastaPadraoRecebimento 
               Height          =   360
               Left            =   120
               Locked          =   -1  'True
               TabIndex        =   39
               Top             =   780
               Width           =   3660
            End
            Begin VB.CommandButton cmdRecepcaoManual 
               Caption         =   "Receber Manual"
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
               Left            =   4335
               TabIndex        =   38
               Top             =   780
               Width           =   1680
            End
            Begin VB.TextBox txtLogRec 
               Height          =   3990
               Left            =   150
               Locked          =   -1  'True
               MultiLine       =   -1  'True
               ScrollBars      =   3  'Both
               TabIndex        =   37
               Top             =   3150
               Width           =   10230
            End
            Begin VB.CommandButton Command3 
               Caption         =   "Adicionar Agendamento"
               Height          =   315
               Left            =   -74820
               TabIndex        =   36
               Top             =   3270
               Width           =   2115
            End
            Begin VB.CommandButton Command2 
               Caption         =   "Remover Agendamento"
               Height          =   315
               Left            =   -72690
               TabIndex        =   35
               Top             =   3270
               Width           =   2115
            End
            Begin VB.Frame Frame3 
               Caption         =   "Transf. Recebidas"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1605
               Left            =   120
               TabIndex        =   33
               Top             =   1260
               Width           =   10260
               Begin MSDataGridLib.DataGrid dbgTransRec 
                  Height          =   1110
                  Left            =   120
                  TabIndex        =   34
                  Top             =   345
                  Width           =   9915
                  _ExtentX        =   17489
                  _ExtentY        =   1958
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
                  ColumnCount     =   7
                  BeginProperty Column00 
                     DataField       =   "id"
                     Caption         =   "id"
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
                     DataField       =   "DataRecebido"
                     Caption         =   "Data Recebido"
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
                     DataField       =   "HoraRecebido"
                     Caption         =   "Hora Recebido"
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
                     DataField       =   "DataEnvio"
                     Caption         =   "Data Envio"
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
                     DataField       =   "HoraEnvio"
                     Caption         =   "Hora Envio"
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
                     DataField       =   "idEnvio"
                     Caption         =   "Código Envio"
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
                     DataField       =   "NomeLoja"
                     Caption         =   "Lj.Origem"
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
                        ColumnWidth     =   734,74
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   1530,142
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   1560,189
                     EndProperty
                     BeginProperty Column03 
                        ColumnWidth     =   1785,26
                     EndProperty
                     BeginProperty Column04 
                        ColumnWidth     =   1470,047
                     EndProperty
                     BeginProperty Column05 
                        ColumnWidth     =   1110,047
                     EndProperty
                     BeginProperty Column06 
                     EndProperty
                  EndProperty
               End
            End
            Begin MSDataGridLib.DataGrid DataGrid2 
               Height          =   2535
               Left            =   -74850
               TabIndex        =   40
               Top             =   720
               Width           =   8250
               _ExtentX        =   14552
               _ExtentY        =   4471
               _Version        =   393216
               AllowUpdate     =   0   'False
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
               ColumnCount     =   9
               BeginProperty Column00 
                  DataField       =   "HoraAgendaSinc"
                  Caption         =   "Hora"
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
               BeginProperty Column01 
                  DataField       =   "Ativo"
                  Caption         =   "Ativo"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column02 
                  DataField       =   "Seg"
                  Caption         =   "Seg"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column03 
                  DataField       =   "Ter"
                  Caption         =   "Ter"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column04 
                  DataField       =   "Qua"
                  Caption         =   "Qua"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column05 
                  DataField       =   "Qui"
                  Caption         =   "Qui"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column06 
                  DataField       =   "Sex"
                  Caption         =   "Sex"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   "0,000E+00"
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column07 
                  DataField       =   "Sab"
                  Caption         =   "Sab"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column08 
                  DataField       =   "Dom"
                  Caption         =   "Dom"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "Sim"
                     FalseValue      =   "Não"
                     NullValue       =   "Não"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               SplitCount      =   1
               BeginProperty Split0 
                  BeginProperty Column00 
                     ColumnWidth     =   1080
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   870,236
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   900,284
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   780,095
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   734,74
                  EndProperty
                  BeginProperty Column05 
                     ColumnWidth     =   734,74
                  EndProperty
                  BeginProperty Column06 
                     ColumnWidth     =   645,165
                  EndProperty
                  BeginProperty Column07 
                     ColumnWidth     =   734,74
                  EndProperty
                  BeginProperty Column08 
                     ColumnWidth     =   900,284
                  EndProperty
               EndProperty
            End
            Begin VB.Label Label7 
               Caption         =   "Log de Recepção"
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
               Left            =   -74820
               TabIndex        =   47
               Top             =   465
               Width           =   3240
            End
            Begin VB.Label Label6 
               Caption         =   "Pasta Padrão"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   270
               Left            =   135
               TabIndex        =   43
               Top             =   540
               Width           =   1230
            End
            Begin VB.Label Label5 
               Caption         =   "Log"
               Height          =   270
               Left            =   120
               TabIndex        =   42
               Top             =   2940
               Width           =   1230
            End
            Begin VB.Label Label4 
               Caption         =   "Agendamento do Envio - <Espaço - Troca Valores >"
               Height          =   255
               Left            =   -74820
               TabIndex        =   41
               Top             =   450
               Width           =   3870
            End
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Configurações "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   -74835
         TabIndex        =   20
         Top             =   495
         Width           =   10755
         Begin VB.TextBox txtPastaPadraoEnvioSinc 
            Height          =   285
            Left            =   2385
            Locked          =   -1  'True
            TabIndex        =   22
            Top             =   210
            Width           =   7485
         End
         Begin VB.CommandButton cmdLocalizar 
            Caption         =   "..."
            Height          =   315
            Left            =   9870
            TabIndex        =   21
            Top             =   195
            Width           =   705
         End
         Begin VB.Label Label9 
            Caption         =   "Pasta Padrão dos Arquivos"
            Height          =   255
            Left            =   255
            TabIndex        =   23
            Top             =   240
            Width           =   2025
         End
      End
   End
   Begin VB.Frame Loja 
      Caption         =   "Loja"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   3675
      Begin VB.TextBox txtDadosLoja 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   105
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   255
         Width           =   3360
      End
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cNomeArquivoLogEnvio As String
Private rstDadosConfBasicas As New ADODB.Recordset
Private nCodigoLoja As Integer

Private Sub chkReceberAutomatico_Click()
On Error GoTo kfjdfkj

    Sincronismo_ConfBasicas_GravarReceberAuto (IIf(chkReceberAutomatico.Value = 1, True, False))
    Timer1_Receber.Enabled = IIf(chkReceberAutomatico.Value = 1, True, False)

Exit Sub
kfjdfkj:
MsgBox Err.Description
End Sub

Private Sub cmdAdicionarAgendamento_Click()
On Error GoTo sdskdjk
Dim rstTmp As New ADODB.Recordset
Dim cHora As String
Dim clRetorno As New Collection
Set clRetorno = CapturarDadosAgenda(txtPastaPadraoEnvioSinc, Format(Time, "hh:mm"), Me.Top + 100, Me.Left + 100)
If clRetorno.Count > 0 Then
    'cHora = InputBox("Informe a hora:", "Agendar Enviao", Format(Time, "hh:mm"))
    'If Len(Trim(cHora)) > 0 Then
       Set rstTmp = dbgAgendaEnvio.DataSource
       With rstTmp
            .AddNew
            !HoraAgendaSinc = clRetorno(1)
            '!LocalPadrao = clRetorno(2)
            .Update
       End With
    'End If
End If

Exit Sub
sdskdjk:
MsgBox Err.Description

End Sub

Private Sub cmdAdicionarAgendaRec_Click()

End Sub

Private Sub cmdEnvioManual_Click()
On Error GoTo dkjsk

If MsgBox("Confirma o envio do arquivo ?", vbQuestion + vbYesNo) = vbYes Then
   Dim cLocal As String
   cLocal = BuscaDiretorioCPU(Me.hwnd, "Local para o arquivo de sincronismo")
   If Len(Trim(cLocal)) > 0 Then
        Dim cRetorno As String

        cRetorno = Sincronismo_ProcessarSincronismo_Acao(cLocal, , , nCodigoLoja, , , IIf(chkEnvioTotal.Value = 1, True, False))
        If cRetorno <> "Erro" Then

           MsgBox "Pacote gerado com sucesso", vbInformation
           'Sincronismo_RegistrarEnvio
           Set dbgEnvio.DataSource = Sincronismo_EnviosRealizados()
        Else
             MsgBox "Não foi possível gerar o Pacote ", vbExclamation
        End If
   Else
         MsgBox "Informe um local valido", vbExclamation
   End If
End If


Exit Sub
dkjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdLocalGravacaoEnvio_Click()
On Error GoTo kjdksjkd
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgAgendaEnvio.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
        Dim cCaminho As String
        
        cCaminho = InputBox("Informe o local de gravação?", "Local de Gravação")
        If Len(Trim(cCaminho)) = 0 Then
           cCaminho = BuscaDiretorioCPU(Me.hwnd, "Local de gravação")
        End If
        If MsgBox("Confirma a inclusão do caminho ?", vbYesNo + vbQuestion) = vbYes Then
           If Not Sincronismo_Agenda_IncluirLocalDeGravacao(.fields("id").Value, cCaminho) Then
              MsgBox "Não foi possível incluir o local", vbExclamation
           Else
              Set dbgLocalGravacaoEnvio.DataSource = Sincronismo_Agenda_LocaisDeGravacao(.fields("id").Value)
           End If
        End If
    End If
End With

Exit Sub
kjdksjkd:
MsgBox Err.Description

End Sub

Private Sub cmdLocalizar_Click()
On Error GoTo kjdksjkd
Dim cStringCaminho As String
cStringCaminho = BuscaDiretorioCPU(Me.hwnd, "Local para a gravação dos arquivos")
If Len(Trim(cStringCaminho)) > 0 Then
    If Not VerSeDiretorioExiste(cStringCaminho) Then
       MsgBox "Local informado foi inválido", vbExclamation
    Else
        txtPastaPadraoEnvioSinc = cStringCaminho
        
        If Not Sincronismo_ConfBasicas_GravarPastaPadraoEnvio(cStringCaminho) Then
            MsgBox "Não foi possível gravar a pasta padrão de envio", vbExclamation
        End If
    End If
End If


Exit Sub
kjdksjkd:
MsgBox Err.Description
End Sub


Private Sub cmdRecepcaoManual_Click()
On Error GoTo ksjdksjk
Dim cLocal As String
Dim cCurdir As String

cCurdir = CurDir
cLocal = BuscaArquivo(Me, "SINCDINNAMUS*.ZIP", CurDir, "Local para o arquivo de sincronismo", "SINCDINNAMUS*.ZIP")

ChDir cCurdir: ChDrive cCurdir

SSTab2.Enabled = False


If Len(Trim(Dir(cLocal))) > 0 And Len(Trim(cLocal)) > 0 Then
    If Sincronismo_ReceberArquivo(cLocal, Me, , nCodigoLoja) Then
       MsgBox "Arquivo recebido com sucesso", vbInformation
       Set dbgTransRec.DataSource = Sincronismo_RecebimentosRealizados()
    Else
       MsgBox "Não foi possível receber o Arquivo ", vbExclamation
    End If
Else
    MsgBox "Informe uma arquivo", vbExclamation
End If

SSTab2.Enabled = True

Exit Sub
ksjdksjk:
MsgBox Err.Description
End Sub

Private Sub cmdReevio_Click()
On Error GoTo dkjsk
Dim nIdEnvio As Long
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgEnvio.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
        If MsgBox("Confirma o re-envio do arquivo ?", vbQuestion + vbYesNo) = vbYes Then
           Dim cLocal As String
           
           cLocal = BuscaDiretorioCPU(Me.hwnd, "Local para o arquivo de sincronismo")
           If Len(Trim(cLocal)) > 0 Then
           
                nIdEnvio = .fields("ID").Value
                
                If Sincronismo_ReenviarPacote(cLocal, nIdEnvio) Then
                   MsgBox "Pacote gerado com sucesso", vbInformation
                   'Sincronismo_RegistrarEnvio
                   Set dbgEnvio.DataSource = Sincronismo_EnviosRealizados()
                Else
                     MsgBox "Não foi possível gerar o Pacote ", vbExclamation
                End If
                
           Else
                 MsgBox "Informe um local valido", vbExclamation
         
           End If
        End If
    End If
End With

Exit Sub
dkjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdRemoverAgendamento_Click()
On Error GoTo dkjsk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgAgendaEnvio.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
       If MsgBox("Deseja cancelar o agendamento?", vbQuestion + vbYesNo) = vbYes Then
          .Delete
          Set dbgAgendaEnvio.DataSource = Sincronismo_ListaAgendamento()
       End If
    End If
End With



Exit Sub
dkjsk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdRemoverLocal_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgLocalGravacaoEnvio.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If Not Sincronismo_Agenda_ExcluirLocalDeGravacao(.fields("Id").Value) Then
           MsgBox "Não foi possível excluir o local de gravação", vbExclamation
        Else
           
           Set dbgLocalGravacaoEnvio.DataSource = Sincronismo_Agenda_LocaisDeGravacao(.fields("IdAgenda").Value)
        End If
     End If
End With

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdTrocarPastaReceber_Click()
On Error GoTo kjdksjkd
Dim cCaminho As String

cCaminho = InputBox("Informe o local de Recepção?", "Recepção de Movimento")
If Len(Trim(cCaminho)) = 0 Then
   cCaminho = BuscaDiretorioCPU(Me.hwnd, "Informe o Local")
End If
If Len(Trim(cCaminho)) > 0 Then
    If MsgBox("Confirma a inclusão do caminho ?", vbYesNo + vbQuestion) = vbYes Then
       If Not Sincronismo_ConfBasicas_GravarPastaPadraoReceber(cCaminho) Then
          MsgBox "Não foi possível Definir a pasta", vbExclamation
       Else
          txtPastaPadraoRecebimento = cCaminho
       End If
    End If
End If


Exit Sub
kjdksjkd:
MsgBox Err.Description
End Sub

Private Sub dbgAgendaEnvio_KeyPress(KeyAscii As Integer)
On Error GoTo skdskjd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAgendaEnvio.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If KeyAscii = 32 And dbgAgendaEnvio.Col > 0 Then
           Dim nCol As Integer
           nCol = dbgAgendaEnvio.Col
           If IIf(IsNull(rstTmp.fields(dbgAgendaEnvio.Columns(dbgAgendaEnvio.Col).DataField).Value), False, rstTmp.fields(dbgAgendaEnvio.Columns(dbgAgendaEnvio.Col).DataField).Value) Then
              rstTmp.fields(dbgAgendaEnvio.Columns(dbgAgendaEnvio.Col).DataField).Value = False
           Else
              rstTmp.fields(dbgAgendaEnvio.Columns(dbgAgendaEnvio.Col).DataField).Value = True
           End If
           rstTmp.Update
           Set dbgAgendaEnvio.DataSource = rstTmp
           For i = 0 To dbgAgendaEnvio.Columns.Count - 1
               If i < nCol Then
                  SendKeys "{right}"
               End If
               
           Next
        End If
     End If
End With


Exit Sub
skdskjd:
MsgBox Err.Description
End Sub

Private Sub dbgAgendaEnvio_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo kdjsjdk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgAgendaEnvio.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        Set dbgLocalGravacaoEnvio.DataSource = Sincronismo_Agenda_LocaisDeGravacao(.fields("id").Value)
     Else
        Set dbgLocalGravacaoEnvio.DataSource = Nothing
        
     End If
End With






Exit Sub
kdjsjdk:
MsgBox Err.Description

End Sub



Private Sub dbgHistoricoEnvio_DblClick()
On Error GoTo KDJSKDJK


Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgHistoricoEnvio.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        If Len(Trim(.fields("MsgOcorrencias").Value)) > 0 Then
           MsgBox .fields("MsgOcorrencias").Value, vbInformation, "Informações Detalhadas do Histórico"
        End If
     End If
End With



Exit Sub
KDJSKDJK:
MsgBox Err.Description
End Sub

Private Sub dtHistorico_Change()
On Error GoTo sdkjskjk

Set dbgHistoricoEnvio.DataSource = Sincronismo_Agenda_VerificarHistoricoEnvio(dtHistorico.Value)
UI_ListarLogEnvios dtHistorico.Value
txtLogHistoricoEnvio = ""

Exit Sub
sdkjskjk:
MsgBox Err.Description

End Sub

Private Sub dtRecebimentos_Change()
On Error GoTo sdkjskjk

'Set dbgHistoricoEnvio.DataSource = Sincronismo_Agenda_VerificarHistoricoEnvio(dtHistorico.Value)
UI_ListarLogReceber dtRecebimentos.Value
txtLogsRecepcao = ""

Exit Sub
sdkjskjk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo kdjskjdk

Dim nCodigoLojaAtual As Integer
Dim rstTmpAgenda As New ADODB.Recordset
Dim rstTmp As New ADODB.Recordset
Sincronismo_DiasDaSemana

Set rstTmpAgenda = Sincronismo_ListaAgendamento()

Set dbgAgendaEnvio.DataSource = rstTmpAgenda

Set dbgEnvio.DataSource = Sincronismo_EnviosRealizados()

Set dbgTransRec.DataSource = Sincronismo_RecebimentosRealizados()

Set dbgHistoricoEnvio.DataSource = Sincronismo_Agenda_VerificarHistoricoEnvio(date)

If rstTmpAgenda.AbsolutePosition > 0 Then
    Set dbgLocalGravacaoEnvio.DataSource = Sincronismo_Agenda_LocaisDeGravacao(rstTmpAgenda.fields("Id").Value)
End If

nCodigoLojaAtual = Sincronismo_LojaOrigem()

If nCodigoLojaAtual = 0 Then
   MsgBox "Não foi definido a loja atual", vbExclamation
   Unload Me
   End
End If

'cNomeArquivoLogEnvio = Log_Iniciar("Envio")

UI_ListarLogEnvios date

UI_ListarLogReceber date

If Not IniciarlizaPastaArquivoRecebido Then
    MsgBox "Não foi possível cria a pasta de arquivos recebidos", vbExclamation
End If

dtHistorico.Value = date

dtRecebimentos.Value = date

Set rstTmp = getDao.GerarResultSet("select codigo,nome from lojas  where codigo=" & nCodigoLojaAtual)

With rstTmp

     If .RecordCount > 0 Then
        nCodigoLoja = .fields("Codigo").Value
        txtDadosLoja = .fields("Codigo").Value & " - " & .fields("Nome").Value
     End If
     
End With

Set rstDadosConfBasicas = Sincronismo_ConfBasicas()

With rstDadosConfBasicas
     If .RecordCount > 0 Then
        txtPastaPadraoEnvioSinc = IIf(IsNull(rstDadosConfBasicas.fields("LocalPadraoEnvio").Value), "", rstDadosConfBasicas.fields("LocalPadraoEnvio").Value)
        txtPastaPadraoRecebimento = IIf(IsNull(rstDadosConfBasicas.fields("LocalPadraoReceber").Value), "", rstDadosConfBasicas.fields("LocalPadraoReceber").Value)
        chkReceberAutomatico.Value = IIf(IIf(IsNull(rstDadosConfBasicas.fields("ReceberAutomatico").Value), 0, rstDadosConfBasicas.fields("ReceberAutomatico").Value), 1, 0)
     End If
End With




Exit Sub
kdjskjdk:
MsgBox Err.Description
End Sub
Private Sub Form_Load()
On Error GoTo skdjskjdk
If Not InicializarCnx() Then
    MsgBox "Não foi possível iniciar a conexão com o banco. ", vbExclamation
    End
End If
Exit Sub
skdjskjdk:
MsgBox Err.Description
Dim dao As New ADODB.Connection
dao.CursorLocation = adUseClient
End Sub

Function VerificarEventos_Envio() As Boolean
On Error GoTo ksjskdj
Dim rstTmp As New ADODB.Recordset
Dim cNomeDiaSemana As String
Set rstTmp = Sincronismo_ListaAgendamento()
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 DoEvents
                 cNomeDiaSemana = clDiasSemana(Weekday(date))
                 If .fields("Ativo").Value And .fields(cNomeDiaSemana).Value Then
                    If Format(Time, "hh:mm") >= .fields("HoraAgendaSinc").Value Then
                       
                       If Not Sincronismo_Agenda_VerificarEnvio(.fields("Id").Value, date, .fields("HoraAgendaSinc").Value, nCodigoLoja) Then Exit Function
                       
                      
                    End If
                 End If
                 .MoveNext
        Wend
     End If
End With



Exit Function
ksjskdj:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
Timer1_Envio.Enabled = False
'Log_Fechar "Envio"
End Sub

Private Sub lsLog_Click()
If Len(Trim(lsLog.List(lsLog.ListIndex))) > 0 Then
    AbrirArquivoLog lsLog.List(lsLog.ListIndex)
End If
End Sub

Private Sub lsLogReceber_Click()
If Len(Trim(lsLogReceber.List(lsLogReceber.ListIndex))) > 0 Then
    txtLogsRecepcao = LerArquivo(lsLogReceber.List(lsLogReceber.ListIndex))
End If
End Sub

Private Sub Timer1_Envio_Timer()
    VerificarEventos_Envio
End Sub


Function UI_ListarLogEnvios(dData As Date) As Boolean
On Error GoTo skdjskj
Dim clLista As New Collection

Set clLista = Log_ListarLogs("Envio", dData)

lsLog.Clear

With clLista
     For i = clLista.Count To 1 Step -1

           lsLog.AddItem clLista(i)

     Next
End With



UI_ListarLogEnvios = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function AbrirArquivoLog(cNomeArquivoLogAbrir As String) As String
On Error GoTo sdlslkdl


txtLogHistoricoEnvio = LerArquivo(cNomeArquivoLogAbrir)


Exit Function
sdlslkdl:
MsgBox Err.Description
End Function

Function Verificar_ArquivoRecebido() As Boolean

End Function

Function IniciarlizaPastaArquivoRecebido() As Boolean
On Error GoTo skdjskj

If Not VerSeDiretorioExiste(CurDir & "\trx-recebidas") Then
   MkDir CurDir & "\trx-recebidas"
End If

IniciarlizaPastaArquivoRecebido = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function VerSeExisteArquivosRecebidos(cPastaPadrao As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim cNomeArquivo As String
Dim cStringBusca As String

cStringBusca = Replace(IIf(Len(Trim(cPastaPadrao)) > 0, RTrim(LTrim(cPastaPadrao)) & "\", "") & "SINCDINNAMUS*.ZIP", "\\", "\")

cNomeArquivo = Dir(cStringBusca)

While Len(Trim(cNomeArquivo)) > 0

      clRetorno.Add Replace(IIf(Len(LTrim(RTrim(cPastaPadrao))) > 0, LTrim(RTrim(cPastaPadrao)) & "\", "") & cNomeArquivo, "\\", "\")
      
      cNomeArquivo = Dir
Wend

Set VerSeExisteArquivosRecebidos = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub Timer1_Receber_Timer()
On Error GoTo skdjskj


Dim clArquivos As New Collection

Set clArquivos = VerSeExisteArquivosRecebidos(txtPastaPadraoRecebimento)

If clArquivos.Count > 0 Then
    Dim clArquivosRecebidos As New Collection
    Set clArquivosRecebidos = Sincronismo_ReceberArquivosAutomaticamente(clArquivos, nCodigoLoja)
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Function UI_ListarLogReceber(dData As Date) As Boolean
On Error GoTo skdjskj
Dim clLista As New Collection

Set clLista = Log_ListarLogs("Receber", dData)

lsLogReceber.Clear

With clLista
     For i = clLista.Count To 1 Step -1

           lsLogReceber.AddItem clLista(i)

     Next
End With

UI_ListarLogReceber = True
Exit Function
skdjskj:
MsgBox Err.Description
End Function

