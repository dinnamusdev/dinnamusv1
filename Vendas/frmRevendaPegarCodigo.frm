VERSION 5.00
Begin VB.Form frmRevendaPegarCodigo 
   Caption         =   "Revenda - Capturar Codigo de Barras"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7320
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   7320
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGravaRevenda 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Efetivar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1230
      Left            =   6120
      Picture         =   "frmRevendaPegarCodigo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   180
      Width           =   1125
   End
   Begin VB.TextBox txtDevolvidos 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4500
      TabIndex        =   2
      Top             =   480
      Width           =   1590
   End
   Begin VB.TextBox txtVendidos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2910
      TabIndex        =   1
      Top             =   480
      Width           =   1590
   End
   Begin VB.TextBox txtCodigoBarra 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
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
      Left            =   1305
      TabIndex        =   0
      Top             =   480
      Width           =   1590
   End
   Begin VB.Label lblNomeProduto 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   60
      TabIndex        =   7
      Top             =   885
      Width           =   6030
   End
   Begin VB.Image Image1 
      Height          =   405
      Left            =   30
      Picture         =   "frmRevendaPegarCodigo.frx":1B42
      Top             =   270
      Width           =   1125
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Devolvidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4500
      TabIndex        =   6
      Top             =   210
      Width           =   1590
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Vendidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2910
      TabIndex        =   5
      Top             =   210
      Width           =   1590
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Codigo de Barras"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1305
      TabIndex        =   4
      Top             =   210
      Width           =   1590
   End
End
Attribute VB_Name = "frmRevendaPegarCodigo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private nIGChaveUnica As Double
Private Sub cmdGravaRevenda_Click()
On Error GoTo skdjskjd
Dim nVendidos As Currency, nDevolvidos As Currency

If nIGChaveUnica <= 0 Then
    MsgBox "Informe um produto", vbExclamation
    Exit Sub
End If

If IsNumeric(txtVendidos) Then
    nVendidos = CCur(txtVendidos)
End If

If IsNumeric(txtDevolvidos) Then
    nDevolvidos = CCur(txtDevolvidos)
End If

If nDevolvidos <= 0 And nVendidos <= 0 Then
    MsgBox "Não foi informado uma quantidade válida", vbExclamation
    txtVendidos.SetFocus
    Exit Sub
End If


If nIGChaveUnica > 0 Then
   Dim rstTmpItens As New ADODB.Recordset
   
   Set rstTmpItens = frmRevenda.dbgItensRevendedor.DataSource
   
   If rstTmpItens.RecordCount > 0 Then
      rstTmpItens.MoveFirst
      rstTmpItens.Find ("codprod=" & nIGChaveUnica)
      If rstTmpItens.EOF Then
         MsgBox "O item não está com o revendedor", vbExclamation
         Exit Sub
      End If
   End If
   
   Dim rstTmpItensProcessameto As New ADODB.Recordset
   
   Set rstTmpItensProcessameto = frmRevenda.dbgItensEmProcessamento.DataSource
   
   If nVendidos > 0 Then
      frmRevenda.Revenda_IncluirItemParaOProcessamento rstTmpItensProcessameto, rstTmpItens, nVendidos, "VENDIDO"
   End If
   
   If nDevolvidos > 0 Then
      frmRevenda.Revenda_IncluirItemParaOProcessamento rstTmpItensProcessameto, rstTmpItens, nDevolvidos, "DEVOLVER"
   End If
   
   lblNomeProduto = ""
   txtCodigoBarra = ""
   txtDevolvidos = ""
   txtVendidos = ""
   
   txtCodigoBarra.SetFocus
   
End If

Exit Sub
skdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtCodigoBarra_GotFocus()
txtCodigoBarra.BackColor = &HC0FFFF
txtCodigoBarra.SelStart = 0
txtCodigoBarra.SelLength = Len(txtCodigoBarra)
End Sub

Private Sub txtCodigoBarra_KeyPress(KeyAscii As Integer)
On Error GoTo kskdjskd
If KeyAscii = 13 Then
    Dim pProduto As New FUNCOES_EXTRAS.Produto
    Set pProduto = frmRevenda.PesquisarProduto(txtCodigoBarra)
    If pProduto.CP_Codigo > 0 Then
       nIGChaveUnica = pProduto.IG_ChaveUnica
       lblNomeProduto = pProduto.CP_Nome & " " & pProduto.IG_NomeCor & " " & pProduto.IG_CodTam
       If Not IsNumeric(txtCodigoBarra) Then
        txtCodigoBarra = pProduto.IG_CodBarraInt
       End If
       
    Else
        MsgBox "Codigo Não localizado", vbExclamation
        txtCodigoBarra = ""
        nIGChaveUnica = 0
        lblNomeProduto = ""
        txtCodigoBarra.SetFocus
    End If
End If
Exit Sub
kskdjskd:
MsgBox Err.Description
End Sub

Private Sub txtCodigoBarra_LostFocus()
txtCodigoBarra.BackColor = &HFFFFFF
End Sub

Private Sub txtDevolvidos_GotFocus()
txtDevolvidos.BackColor = &HC0FFFF
txtDevolvidos.SelStart = 0
txtDevolvidos.SelLength = Len(txtDevolvidos)

End Sub

Private Sub txtDevolvidos_LostFocus()
If Not IsNumeric(txtDevolvidos) Then txtDevolvidos = "0"

txtDevolvidos.BackColor = &H80000005
End Sub

Private Sub txtVendidos_GotFocus()
txtVendidos.BackColor = &HC0FFFF
txtVendidos.SelStart = 0
txtVendidos.SelLength = Len(txtVendidos)

End Sub

Private Sub txtVendidos_LostFocus()

If Not IsNumeric(txtVendidos) Then txtVendidos = "0"
txtVendidos.BackColor = &H80000005

End Sub
