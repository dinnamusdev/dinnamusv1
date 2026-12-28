VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form ManutencaoLotes 
   Caption         =   "Controle de Lotes"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8175
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   8175
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Gerenciamento de Lotes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6300
      Left            =   60
      TabIndex        =   6
      Top             =   60
      Width           =   8025
      Begin VB.CommandButton Command1 
         Caption         =   "&Localizar"
         Height          =   585
         Left            =   5055
         Picture         =   "ManutencaoLotes.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   375
         Width           =   945
      End
      Begin VB.TextBox txtBusca 
         Height          =   315
         Left            =   2100
         TabIndex        =   7
         Top             =   510
         Width           =   2835
      End
      Begin MSDataListLib.DataCombo dcCamposBusca 
         Height          =   315
         Left            =   180
         TabIndex        =   9
         Top             =   510
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid dbgPerfil 
         Height          =   5040
         Left            =   180
         TabIndex        =   10
         Top             =   1125
         Width           =   7620
         _ExtentX        =   13441
         _ExtentY        =   8890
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "idLote"
            Caption         =   "Lote"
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
            DataField       =   "DataFabricacao"
            Caption         =   "Data de Fabricação"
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
            DataField       =   "DataValidade"
            Caption         =   "Validade"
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
               ColumnWidth     =   2984.882
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2025.071
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1934.929
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         Caption         =   "Localizar"
         Height          =   285
         Left            =   210
         TabIndex        =   11
         Top             =   285
         Width           =   1185
      End
   End
   Begin VB.Frame Frame9 
      BackColor       =   &H00D7EBF0&
      Height          =   1050
      Left            =   90
      TabIndex        =   0
      Top             =   6360
      Width           =   8010
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   6675
         Picture         =   "ManutencaoLotes.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdApagar 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   4620
         Picture         =   "ManutencaoLotes.frx":14CC
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdEditar 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Editar - F3"
         Height          =   765
         Left            =   2565
         Picture         =   "ManutencaoLotes.frx":2142
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdNovo 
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
         Left            =   510
         Picture         =   "ManutencaoLotes.frx":38F4
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   180
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   885
         Left            =   30
         TabIndex        =   5
         Top             =   135
         Width           =   7905
      End
   End
End
Attribute VB_Name = "ManutencaoLotes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim FuncoesUI As New DinnamuS_UI.UI_CRUD
Public Dao_ConexaoDinnamuS As New DAO_DINNAMUS.Conexao

Private Sub cmdEditar_Click()
On Error GoTo SDKJSK
If Len(Trim(dbgPerfil.Columns(0))) > 0 Then
    ManutencaoLotes_IncluirEditar.cIdLote = dbgPerfil.Columns(0)
    ManutencaoLotes_IncluirEditar.lblOperacao = "EDITAR LOTES"
    ManutencaoLotes_IncluirEditar.Show 1
    Command1_Click
End If


Exit Sub
SDKJSK:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdNovo_Click()
On Error GoTo SKDJSJK
    ManutencaoLotes_IncluirEditar.cIdLote = ""
    ManutencaoLotes_IncluirEditar.lblOperacao = "INCLUSÃO DE LOTES"
    ManutencaoLotes_IncluirEditar.Show 1
Exit Sub
SKDJSJK:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()
On Error GoTo sdjskj
    If Len(Trim(txtBusca)) = 0 Then
       Exit Sub
    End If
    
    If FuncoesUI.UI_ValidaCampoBusca(dcCamposBusca.BoundText, txtBusca, dcCamposBusca.RowSource) Then
        Set dbgPerfil.DataSource = Dao_ConexaoDinnamuS.GerarResultSet(FuncoesUI.UI_LocalizaTexto("Lotes", dcCamposBusca.BoundText, txtBusca, dcCamposBusca.RowSource))
    Else
        MsgBox "A informação digitada é inconsistente !!!!", vbInformation
    End If
Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Load()

Dao_ConexaoDinnamuS.AbrirConexaoUniversal True

If Not InicializaUI_Form Then Unload Me
    
End Sub

Function InicializaUI_Form() As Boolean
On Error GoTo SDJSKJK

 
dcCamposBusca.BoundColumn = "name"
dcCamposBusca.ListField = "descricao"
Set dcCamposBusca.RowSource = Dao_ConexaoDinnamuS.GerarResultSet(FuncoesUI.UI_PreecheComboBusca("Lotes"))


InicializaUI_Form = True

Exit Function
SDJSKJK:
MsgBox Err.Description
Resume Next
End Function

Private Sub Form_Unload(Cancel As Integer)

Dao_ConexaoDinnamuS.FechaConexaoUniversal , True

End Sub

