VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultarLote 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Consulta de Estoque por Lote"
   ClientHeight    =   4365
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8025
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4365
   ScaleWidth      =   8025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
      Height          =   630
      Left            =   75
      TabIndex        =   3
      Top             =   3600
      Width           =   7890
      Begin VB.CommandButton Command1 
         Caption         =   "&Fechar"
         Height          =   465
         Left            =   6540
         TabIndex        =   4
         Top             =   120
         Width           =   1305
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Height          =   3540
      Left            =   75
      TabIndex        =   0
      Top             =   60
      Width           =   7905
      Begin MSDataGridLib.DataGrid dbgDetalhesLote 
         Height          =   2460
         Left            =   105
         TabIndex        =   5
         Top             =   870
         Width           =   7725
         _ExtentX        =   13626
         _ExtentY        =   4339
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   20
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
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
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
            DataField       =   "Fabricante"
            Caption         =   "Fabricante"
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
            DataField       =   "DataFabricacao"
            Caption         =   "Fabricação"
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
         BeginProperty Column04 
            DataField       =   "qtUnidadeProduto"
            Caption         =   "Estoque"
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
            AllowRowSizing  =   -1  'True
            AllowSizing     =   -1  'True
            BeginProperty Column00 
               ColumnWidth     =   1094,74
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3135,118
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1124,787
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   975,118
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   764,787
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Height          =   675
         Left            =   105
         TabIndex        =   1
         Top             =   120
         Width           =   7725
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            Caption         =   "CONTROLE DE ESTOQUE POR LOTE "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   15
            TabIndex        =   2
            Top             =   240
            Width           =   7665
         End
      End
   End
End
Attribute VB_Name = "ConsultarLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nIdProduto As Long
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Activate()
AtualizaGridEstoqueLote
End Sub

Private Sub Form_Load()
AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub

Sub AtualizaGridEstoqueLote()
On Error GoTo kjskdjsk
Dim cStringSQL As String
cStringSQL = "select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
             "inner join fabricante fb on lt.Fabricante=fb.codigo " & _
             "inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIdProduto
             
Set dbgDetalhesLote.DataSource = cnConexaoUniversal.Execute(cStringSQL)
             
Exit Sub
kjskdjsk:
MsgBox Err.Description
End Sub
