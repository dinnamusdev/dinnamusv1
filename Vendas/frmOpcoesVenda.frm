VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmOpcoesVenda 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Opções de Venda"
   ClientHeight    =   4110
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4800
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4110
   ScaleWidth      =   4800
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtNome 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   90
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   315
      Width           =   4410
   End
   Begin VB.CommandButton cmdFechar 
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
      Height          =   375
      Left            =   3195
      TabIndex        =   6
      Top             =   3420
      Width           =   1305
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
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
      Left            =   360
      TabIndex        =   5
      Top             =   3420
      Width           =   1275
   End
   Begin VB.TextBox txtQtTotal 
      BackColor       =   &H00E0E0E0&
      Height          =   300
      Left            =   3465
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   2805
      Width           =   1080
   End
   Begin VB.TextBox txtQtVendida 
      Height          =   330
      Left            =   2160
      TabIndex        =   2
      Top             =   2790
      Width           =   1065
   End
   Begin MSDataGridLib.DataGrid dbgOpcoesVenda 
      Height          =   1230
      Left            =   90
      TabIndex        =   0
      Top             =   1350
      Width           =   4470
      _ExtentX        =   7885
      _ExtentY        =   2170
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Unidade"
         Caption         =   "Unidade"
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
         DataField       =   "Quantidade"
         Caption         =   "Quantidade"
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
            ColumnWidth     =   2190,047
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Produto"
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
      Left            =   120
      TabIndex        =   8
      Top             =   60
      Width           =   705
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   720
      Left            =   135
      TabIndex        =   7
      Top             =   3255
      Width           =   4470
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "="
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
      Left            =   3270
      TabIndex        =   3
      Top             =   2835
      Width           =   345
   End
   Begin VB.Label Label1 
      BackColor       =   &H00D7EBF0&
      Caption         =   " X Quantidade Vendida"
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
      Left            =   120
      TabIndex        =   1
      Top             =   2835
      Width           =   2295
   End
End
Attribute VB_Name = "frmOpcoesVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public clDados As New Collection
Public rstOpcoes As New ADODB.Recordset
Public nQtAtual As Currency
Public cUnidade As String
Public cNomeProduto As String
Private Sub cmdFechar_Click()
On Error GoTo sdskj

' Set Orcamento.clDadosOpcaoEscolhida = New Collection
Unload Me


Exit Sub
sdskj:
MsgBox Err.Description



End Sub

Private Sub cmdOK_Click()
On Error GoTo kdjskjdk

If Not IsNumeric(txtQtVendida) Then
    MsgBox "Informe uma quantidade", vbExclamation
   txtQtVendida = 0
   txtQtVendida.SetFocus
   Exit Sub
End If

If CDbl(txtQtVendida) <= 0 Then
   MsgBox "Informe uma quantidade", vbExclamation
   Exit Sub
End If


Dim rstTmp As New ADODB.Recordset


Set rstOpcoes = dbgOpcoesVenda.DataSource
With rstOpcoes
    Set clDados = New Collection
    If .AbsolutePosition > 0 Then
        
        clDados.Add .Fields("Unidade").Value, "Unidade"
        clDados.Add txtQtVendida.Text, "Quantidade"
        clDados.Add txtQtTotal.Text, "Total"
        
        Set Orcamento.clDadosOpcaoEscolhida = clDados
        
        Unload Me
    End If
End With

Exit Sub
kdjskjdk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo skdjskjk

    If Len(Trim(cUnidade)) > 0 Then
       With rstOpcoes
            If .RecordCount > 0 Then
                .MoveFirst
                .Find ("Unidade='" & cUnidade & "'")
            End If
       End With
    End If
    txtNome = cNomeProduto
    Set dbgOpcoesVenda.DataSource = rstOpcoes
    txtQtVendida = nQtAtual
    
    
Exit Sub
skdjskjk:
MsgBox Err.Description


End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If KeyAscii = 27 Then
    cmdFechar_Click
ElseIf KeyAscii = 13 Then
    SendKeys "{tab}"
End If



End Sub

Private Sub txtQtVendida_GotFocus()
txtQtVendida.SelStart = 0
txtQtVendida.SelLength = Len(txtQtVendida)
txtQtTotal = ""
End Sub

Private Sub txtQtVendida_LostFocus()
On Error GoTo skjdskj
If Not IsNumeric(txtQtVendida) Then
    MsgBox "Informe uma quantidade", vbExclamation
   txtQtVendida = 0
   txtQtVendida.SetFocus
   Exit Sub
End If

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgOpcoesVenda.DataSource

txtQtTotal = rstOpcoes.Fields("Quantidade").Value * CDbl(txtQtVendida)

Exit Sub
skjdskj:
MsgBox Err.Description



End Sub
