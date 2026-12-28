VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmNotasEmEdicao 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Notas em Edição"
   ClientHeight    =   5415
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7920
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5415
   ScaleWidth      =   7920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      BackColor       =   &H00D7EBF0&
      Height          =   1035
      Left            =   105
      TabIndex        =   1
      Top             =   4290
      Width           =   7635
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Atualizar "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   90
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   165
         Width           =   1065
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   6405
         Picture         =   "frmNotasEmEdicao.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   165
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   840
         Left            =   60
         TabIndex        =   3
         Top             =   105
         Width           =   7530
      End
   End
   Begin MSDataGridLib.DataGrid dbgNotaEmEdicao 
      Height          =   4185
      Left            =   90
      TabIndex        =   0
      Top             =   105
      Width           =   7695
      _ExtentX        =   13573
      _ExtentY        =   7382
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
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "Sequencial"
         Caption         =   "Sequencial"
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
         DataField       =   "CodigoNota"
         Caption         =   "Nota"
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
         DataField       =   "host"
         Caption         =   "Micro"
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
         DataField       =   "DataUltimoAcesso"
         Caption         =   "Bloqueada Desde"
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
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2234,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1890,142
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmNotasEmEdicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()
AtualizarGrid
End Sub

Private Sub Form_Load()
On Error GoTo sjskjdk

Set dDaoDinnamusGeral = New DAO_DinnamuS.conexao

dDaoDinnamusGeral.AbrirConexaoUniversal True

'Set dbgNotaEmEdicao.DataSource = dDaoDinnamusGeral.GerarResultSet("select * from NotaEmEdicao with (nolock) ")

AtualizarGrid

Exit Sub
sjskjdk:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)

dDaoDinnamusGeral.FechaConexaoUniversal , True

End Sub


Sub AtualizarGrid()
On Error GoTo sjskjdk

Set dbgNotaEmEdicao.DataSource = dDaoDinnamusGeral.GerarResultSet("select rtrim(ltrim(cast(do.codigocotacao as varchar)))+ '-'+ rtrim(ltrim(cast(do.CodigoOrcamento as varchar))) Sequencial, ne.* from NotaEmEdicao ne with (nolock) inner join dadosorc do on do.codigo=ne.CodigoNota")


Exit Sub
sjskjdk:
MsgBox Err.Description

End Sub
