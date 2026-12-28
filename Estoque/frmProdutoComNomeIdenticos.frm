VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmProdutoComNomeIdenticos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Produto com nome iguais"
   ClientHeight    =   4620
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6420
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4620
   ScaleWidth      =   6420
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdNaoCadastrar 
      BackColor       =   &H0000FF00&
      Caption         =   "&Não usar o nome repetido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   4320
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3120
      Width           =   1725
   End
   Begin VB.CommandButton cmdCadastrar 
      BackColor       =   &H000000FF&
      Caption         =   "Cadastrar assim me&Smo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   390
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3165
      Width           =   1725
   End
   Begin MSDataGridLib.DataGrid dbgRepetidos 
      Height          =   2865
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   6195
      _ExtentX        =   10927
      _ExtentY        =   5054
      _Version        =   393216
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codigo"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         AllowRowSizing  =   -1  'True
         AllowSizing     =   -1  'True
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   4350,047
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1545
      Left            =   150
      TabIndex        =   3
      Top             =   3045
      Width           =   6195
   End
End
Attribute VB_Name = "frmProdutoComNomeIdenticos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public PodeCadastrar As Boolean
Public rstRepetidos As ADODB.Recordset

Private Sub cmdCadastrar_Click()
PodeCadastrar = True
 Me.Hide
End Sub

Private Sub cmdNaoCadastrar_Click()
PodeCadastrar = False
 Me.Hide

End Sub

Private Sub dbgRepetidos_KeyPress(KeyAscii As Integer)
If UCase(Chr(KeyAscii)) = "S" Then
    cmdCadastrar_Click
    
ElseIf UCase(Chr(KeyAscii)) = "N" Then
    cmdNaoCadastrar_Click
End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjksd

Set dbgRepetidos.DataSource = rstRepetidos
dbgRepetidos.SetFocus

Exit Sub
skdjksd:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
PodeCadastrar = False
Unload Me
End Sub
