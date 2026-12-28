VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form frmAtualizacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DinnamuS Atualizações"
   ClientHeight    =   9480
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12345
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmCriarAtualizacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9480
   ScaleWidth      =   12345
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "ATUALIZAÇÕES CADASTRADAS"
      Height          =   9420
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   12315
      Begin VB.TextBox txtDescritivo 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3345
         Left            =   4995
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   24
         Top             =   735
         Width           =   3825
      End
      Begin VB.CommandButton cmdNova 
         Caption         =   "Nova"
         Height          =   645
         Left            =   8985
         Picture         =   "frmCriarAtualizacao.frx":1082
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   450
         Width           =   1410
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "Cancelar"
         Height          =   645
         Left            =   10500
         Picture         =   "frmCriarAtualizacao.frx":1503
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   1785
         Width           =   1410
      End
      Begin VB.CommandButton cmdLiberar 
         Caption         =   "Liberar"
         Height          =   645
         Left            =   8970
         Picture         =   "frmCriarAtualizacao.frx":19A2
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   3165
         Width           =   1410
      End
      Begin VB.CommandButton cmdGeraPacote 
         Caption         =   "Gerar Pacote"
         Height          =   645
         Left            =   10440
         Picture         =   "frmCriarAtualizacao.frx":1E67
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   3165
         Width           =   1410
      End
      Begin VB.CommandButton cmdEditar 
         Caption         =   "Editar"
         Height          =   645
         Left            =   10515
         Picture         =   "frmCriarAtualizacao.frx":23BF
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   450
         Width           =   1410
      End
      Begin VB.CommandButton cmdExcluirAtualizacao 
         Caption         =   "Excluir"
         Height          =   645
         Left            =   8970
         Picture         =   "frmCriarAtualizacao.frx":280D
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   1755
         Width           =   1410
      End
      Begin VB.Frame Frame2 
         Caption         =   "Tarefas da Atualização"
         Height          =   4860
         Left            =   195
         TabIndex        =   2
         Top             =   4395
         Width           =   11850
         Begin TabDlg.SSTab SSTab1 
            Height          =   4395
            Left            =   210
            TabIndex        =   3
            Top             =   360
            Width           =   11490
            _ExtentX        =   20267
            _ExtentY        =   7752
            _Version        =   393216
            TabOrientation  =   1
            Style           =   1
            Tabs            =   2
            Tab             =   1
            TabsPerRow      =   2
            TabHeight       =   520
            TabCaption(0)   =   "PASTAS"
            TabPicture(0)   =   "frmCriarAtualizacao.frx":2D42
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "Label3"
            Tab(0).Control(1)=   "dbgPastas"
            Tab(0).Control(2)=   "cmdExcluirPasta"
            Tab(0).Control(3)=   "cmdEditarPasta"
            Tab(0).Control(4)=   "cmdNovaPasta"
            Tab(0).ControlCount=   5
            TabCaption(1)   =   "ARQUIVOS"
            TabPicture(1)   =   "frmCriarAtualizacao.frx":2D5E
            Tab(1).ControlEnabled=   -1  'True
            Tab(1).Control(0)=   "Label2"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "dbgArquivos"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "cmdLoteArquivos"
            Tab(1).Control(2).Enabled=   0   'False
            Tab(1).Control(3)=   "cmdExcluirArquivo"
            Tab(1).Control(3).Enabled=   0   'False
            Tab(1).Control(4)=   "cmdEditarArquivo"
            Tab(1).Control(4).Enabled=   0   'False
            Tab(1).Control(5)=   "cmdNovoArquivo"
            Tab(1).Control(5).Enabled=   0   'False
            Tab(1).ControlCount=   6
            Begin VB.CommandButton cmdNovaPasta 
               Caption         =   "Novo Pasta"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   -65580
               Picture         =   "frmCriarAtualizacao.frx":2D7A
               Style           =   1  'Graphical
               TabIndex        =   13
               Top             =   480
               Width           =   1590
            End
            Begin VB.CommandButton cmdEditarPasta 
               Caption         =   "Editar Pasta"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   -65580
               Picture         =   "frmCriarAtualizacao.frx":31FB
               Style           =   1  'Graphical
               TabIndex        =   12
               Top             =   1560
               Width           =   1590
            End
            Begin VB.CommandButton cmdExcluirPasta 
               Caption         =   "Excluir Pasta"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   -65580
               Picture         =   "frmCriarAtualizacao.frx":3649
               Style           =   1  'Graphical
               TabIndex        =   11
               Top             =   2655
               Width           =   1590
            End
            Begin VB.CommandButton cmdNovoArquivo 
               Caption         =   "Novo Arquivo"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   9555
               Picture         =   "frmCriarAtualizacao.frx":3B7E
               Style           =   1  'Graphical
               TabIndex        =   8
               Top             =   285
               Width           =   1590
            End
            Begin VB.CommandButton cmdEditarArquivo 
               Caption         =   "Editar Arquivo"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   9555
               Picture         =   "frmCriarAtualizacao.frx":3FFF
               Style           =   1  'Graphical
               TabIndex        =   7
               Top             =   2100
               Width           =   1590
            End
            Begin VB.CommandButton cmdExcluirArquivo 
               Caption         =   "Excluir Arquivo"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   9555
               Picture         =   "frmCriarAtualizacao.frx":444D
               Style           =   1  'Graphical
               TabIndex        =   6
               Top             =   3015
               Width           =   1590
            End
            Begin VB.CommandButton cmdLoteArquivos 
               Caption         =   "Lote de Arquivos"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   645
               Left            =   9555
               Style           =   1  'Graphical
               TabIndex        =   5
               Top             =   1200
               Width           =   1590
            End
            Begin MSDataGridLib.DataGrid dbgArquivos 
               Height          =   3795
               Left            =   150
               TabIndex        =   4
               Top             =   75
               Width           =   9150
               _ExtentX        =   16140
               _ExtentY        =   6694
               _Version        =   393216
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
                  DataField       =   "nomearquivo"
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
               BeginProperty Column01 
                  DataField       =   "proc_atualizar"
                  Caption         =   "Proc.Atual"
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
                  DataField       =   "proc_atualizar_pasta"
                  Caption         =   "Pasta"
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
                  DataField       =   "acao_pos_proc"
                  Caption         =   "Ação Pos-Proc."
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
                  DataField       =   "crc"
                  Caption         =   "CRC"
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
                  DataField       =   "servidor"
                  Caption         =   "Servidor"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "** SIM **"
                     FalseValue      =   "** NAO **"
                     NullValue       =   "** NAO **"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column06 
                  DataField       =   "estacao"
                  Caption         =   "Estacao"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "** SIM **"
                     FalseValue      =   "** NAO **"
                     NullValue       =   "** NAO **"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               SplitCount      =   1
               BeginProperty Split0 
                  BeginProperty Column00 
                     ColumnWidth     =   4860,284
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2264,882
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   3000,189
                  EndProperty
                  BeginProperty Column03 
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   1440
                  EndProperty
                  BeginProperty Column05 
                  EndProperty
                  BeginProperty Column06 
                  EndProperty
               EndProperty
            End
            Begin MSDataGridLib.DataGrid dbgPastas 
               Height          =   3390
               Left            =   -74850
               TabIndex        =   10
               Top             =   225
               Width           =   8985
               _ExtentX        =   15849
               _ExtentY        =   5980
               _Version        =   393216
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
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   "Raiz"
                  Caption         =   "Raiz"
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
                  DataField       =   "pasta"
                  Caption         =   "Pasta"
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
                  BeginProperty Column01 
                     ColumnWidth     =   4484,977
                  EndProperty
               EndProperty
            End
            Begin VB.Label Label3 
               BackColor       =   &H00FFC0C0&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   3420
               Left            =   -65850
               TabIndex        =   14
               Top             =   225
               Width           =   2040
            End
            Begin VB.Label Label2 
               BackColor       =   &H00FFC0C0&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   3810
               Left            =   9315
               TabIndex        =   9
               Top             =   75
               Width           =   1980
            End
         End
      End
      Begin MSDataGridLib.DataGrid dbgAtualizacoes 
         Height          =   3795
         Left            =   150
         TabIndex        =   1
         Top             =   300
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   6694
         _Version        =   393216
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
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "id"
            Caption         =   "ID"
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
            DataField       =   "nome"
            Caption         =   "Nome"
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
            Caption         =   "Data Criação"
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
            DataField       =   "liberado"
            Caption         =   "Liberado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "** SIM **"
               FalseValue      =   "** NAO **"
               NullValue       =   "** NAO **"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "dataliberado"
            Caption         =   "Data Liberado"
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
            DataField       =   "cancelado"
            Caption         =   "Cancelado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "** SIM **"
               FalseValue      =   "** NAO **"
               NullValue       =   "** NAO **"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   705,26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3750,236
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   945,071
            EndProperty
            BeginProperty Column04 
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1035,213
            EndProperty
         EndProperty
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DESCRITIVO DA ATUALIZAÇÃO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5010
         TabIndex        =   23
         Top             =   285
         Width           =   3810
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         Height          =   5115
         Left            =   90
         TabIndex        =   22
         Top             =   4260
         Width           =   12075
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3870
         Left            =   8895
         TabIndex        =   15
         Top             =   285
         Width           =   3105
      End
   End
End
Attribute VB_Name = "frmAtualizacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean

Private Sub cmdEditar_Click()
On Error GoTo skdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAtualizacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
   frmAtualizacao_Novo.IdConsultas = rstTmp.Fields("id").Value
   frmAtualizacao_Novo.Show 1
   IniciarGrid
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdEditarArquivo_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgArquivos.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Dim nPosicao As Integer
    nPosicao = rstTmp.AbsolutePosition
    frmAtualizacao_Arquivo.IDAtualizacao = rstTmp.Fields("id_du").Value
    frmAtualizacao_Arquivo.idArquivo = rstTmp.Fields("id").Value
    frmAtualizacao_Arquivo.Show 1
    dbgAtualizacoes_RowColChange 0, 0
    Set rstTmp = dbgArquivos.DataSource
    rstTmp.AbsolutePosition = nPosicao
End If

Exit Sub
dksjkd:
MsgBox Err.Description

End Sub

Private Sub cmdEditarPasta_Click()
    On Error GoTo dksjkd
    
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dbgPastas.DataSource
    If rstTmp.AbsolutePosition > 0 Then
        frmAtualizacaoPasta.ID_DU = rstTmp.Fields("id_DU").Value
        frmAtualizacaoPasta.ID = rstTmp.Fields("id").Value
        frmAtualizacaoPasta.Show 1
        dbgAtualizacoes_RowColChange 0, 0
    End If
    
    Exit Sub
dksjkd:
    MsgBox Err.Description
    
End Sub

Private Sub cmdExcluirArquivo_Click()
On Error GoTo skdjskk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgArquivos.DataSource

If rstTmp.AbsolutePosition > 0 Then
    If MsgBox("CONFIRMA A EXCLUSÃO DO ARQUIVO?", vbQuestion + vbYesNo) = vbYes Then
       Dim nPosAtual As Integer
       nPosAtual = rstTmp.AbsolutePosition
       If Atualizacoes_Arquivo_Excluir(rstTmp.Fields("ID").Value) Then
          dbgAtualizacoes_RowColChange 0, 0
          Set rstTmp = dbgArquivos.DataSource
          If rstTmp.RecordCount > 0 Then
          rstTmp.AbsolutePosition = nPosAtual
          End If
          MsgBox "ARQUIVO EXCLUÍDO COM SUCESSO", vbInformation
       Else
         MsgBox "NÃO FOI POSSÍVEL EXCLUIR O ARQUIVO", vbExclamation
       End If
    End If
End If

Exit Sub
skdjskk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdExcluirAtualizacao_Click()
On Error GoTo kjskdjsk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgAtualizacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
    If Not IIf(IsNull(rstTmp.Fields("liberado").Value), False, rstTmp.Fields("liberado").Value) Then
        If MsgBox("CONFIRMA A EXCLUSÃO DA ATUALIZAÇÃO", vbQuestion + vbYesNo) = vbYes Then
            If Atualizacoes_Excluir(rstTmp.Fields("ID").Value) Then
                IniciarGrid
                dbgAtualizacoes_RowColChange 0, 0
                MsgBox "A ATUALIZAÇÃO FOI EXCLUIDA COM SUCESSO", vbInformation
            Else
                MsgBox "A ATUALIZAÇÃO LIBERADA NÃO PODE SER EXCLUIDA", vbExclamation
            End If
        End If
    Else
        MsgBox "A ATUALIZAÇÃO LIBERADA NÃO PODE SER EXCLUIDA", vbExclamation
    End If
End If


Exit Sub
kjskdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdExcluirPasta_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgPastas.DataSource
If rstTmp.AbsolutePosition > 0 Then
    'frmAtualizacaoPasta.ID_DU = rstTmp.Fields("id_DU").Value
    If MsgBox("CONFIRMA A EXCLUSÃO DA PASTA DA ATUALIZAÇÃO?", vbQuestion + vbYesNo) = vbYes Then
        If Atualizacoes_Pasta_Excluir(rstTmp.Fields("id").Value) Then
           dbgAtualizacoes_RowColChange 0, 0
           MsgBox "OPERAÇÃO REALIZADA COM SUCESSO", vbInformation
        Else
           MsgBox "NÃO FOI POSSÍVEL REALIZAR A OPERAÇÃO SOLICITADA", vbExclamation
        End If
    End If
End If

Exit Sub
dksjkd:
MsgBox Err.Description

End Sub

Private Sub cmdGeraPacote_Click()
On Error GoTo skdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAtualizacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
   Dim cLocalPacote As String
   cLocalPacote = BuscaDiretorioCPU(Me.hWnd, "LOCAL DA GRAVAÇÃO DO PACOTE")
   If Len(Trim(cLocalPacote)) > 0 Then
      If Trim(Dir(cLocalPacote, vbDirectory)) <> "" Then
          Dim cPacote As String
          
          cPacote = GerarPacoteAtualizacao(rstTmp.Fields("id").Value, cLocalPacote)
          
          If Trim(cPacote) <> "" Then
              MsgBox "PACOTE GERADO COM SUCESSO" & vbCrLf & vbCrLf & cPacote, vbInformation
          Else
            MsgBox "NÃO FOI POSSÍVEL GERAR O PACOTE", vbExclamation
          End If
      End If
   Else
   End If
   
   
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdLoteArquivos_Click()
On Error GoTo sdsjkd
Dim rstTmp2 As New ADODB.Recordset

Set rstTmp2 = dbgAtualizacoes.DataSource

If rstTmp2.AbsolutePosition > 0 Then
    Dim clArquivos As New Collection
    Set clArquivos = BuscaArquivo_2("*.rpt;*.exe;*.dll", CFG_PastaDeTrabalho, "SELECIONE OS ARQUIVOS", False)
    If clArquivos.count > 0 Then
       If MsgBox("CONFIRMA A INCLUSÃO DOS ARQUIVOS ?", vbQuestion + vbYesNo) = vbYes Then
          frmAtualizacao_PastaPadraoLoteArquivos.IDAtualizacao = rstTmp2.Fields("ID").Value
          frmAtualizacao_PastaPadraoLoteArquivos.Show 1
          Dim cPastaPadrao As String
          cPastaPadrao = frmAtualizacao_PastaPadraoLoteArquivos.cPastaPadrao
          'If Len(Trim(cPastaPadrao)) > 0 Then
            If Atualizacao_Arquivo_Lote(rstTmp2.Fields("ID").Value, clArquivos, cPastaPadrao) Then
               dbgAtualizacoes_RowColChange 0, 0
               MsgBox "OPERAÇÃO REALIZADA COM SUCESSO", vbInformation
            Else
                MsgBox "NÃO FOI POSSÍVEL REALIZAR A OPERAÇÃO SOLICITADA", vbExclamation
            End If
          'Else
          '  MsgBox "PASTA PADRÃO NÃO INFORMADA", vbExclamation
          'End If
       End If
    End If
End If

Exit Sub
sdsjkd:
MsgBox Err.Description
End Sub

Private Sub cmdNova_Click()
frmAtualizacao_Novo.IdConsultas = 0
frmAtualizacao_Novo.Show 1
IniciarGrid
End Sub

Private Sub cmdNovaPasta_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAtualizacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
    frmAtualizacaoPasta.ID_DU = rstTmp.Fields("id").Value
    frmAtualizacaoPasta.ID = 0
    frmAtualizacaoPasta.Show 1
    dbgAtualizacoes_RowColChange 0, 0
End If

Exit Sub
dksjkd:
MsgBox Err.Description
End Sub

Private Sub cmdNovoArquivo_Click()
On Error GoTo dksjkd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAtualizacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
    frmAtualizacao_Arquivo.IDAtualizacao = rstTmp.Fields("id").Value
    frmAtualizacao_Arquivo.idArquivo = 0
    frmAtualizacao_Arquivo.Show 1
    dbgAtualizacoes_RowColChange 0, 0
End If

Exit Sub
dksjkd:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()

End Sub

Private Sub Command3_Click()

End Sub

Private Sub dbgAtualizacoes_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgAtualizacoes.DataSource

If rstTmp.AbsolutePosition > 0 Then
    
    Set dbgArquivos.DataSource = Atualizacoes_Arquivo_Listar_2(rstTmp.Fields("id").Value, "")
    Set dbgPastas.DataSource = Atualizacoes_Pasta_Listar(rstTmp.Fields("id").Value, 0)
    Dim cNomeArquivoTMP As String
    cNomeArquivoTMP = CFG_PastaDeTrabalho & "\desc_" & rstTmp.Fields("id").Value & "_temp.tmp"
    If Dir(cNomeArquivoTMP, vbArchive) <> "" Then
       Kill cNomeArquivoTMP
    End If
    If BlobToFile(Atualizacao_Listar_Descritivo(rstTmp.Fields("ID")).Fields("descritivo"), cNomeArquivoTMP) Then
       txtDescritivo = LerArquivo_FSO(cNomeArquivoTMP)
    End If
    
    If Dir(cNomeArquivoTMP, vbArchive) <> "" Then
       Kill cNomeArquivoTMP
    End If
Else
    Set dbgArquivos.DataSource = Nothing
    dbgArquivos.Refresh
    
    Set dbgPastas.DataSource = Nothing
    dbgPastas.Refresh
    txtDescritivo = ""
End If

Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    bFormActive = True
    If Not IniciarUI Then
        Unload Me
        
    End If
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdjsk

If Not IniciarGrid Then Exit Function
 

IniciarUI = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function IniciarGrid() As Boolean
On Error GoTo skdjsk

Set dbgAtualizacoes.DataSource = Atualizacoes_Listar()

dbgAtualizacoes_RowColChange 0, 0

IniciarGrid = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Private Sub Form_Unload(Cancel As Integer)
bFormActive = False
End Sub

