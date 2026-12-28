VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmRevenda_CalcularComissao 
   Caption         =   "Revenda - Calcular Comissão Revendedor"
   ClientHeight    =   2640
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6330
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2640
   ScaleWidth      =   6330
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "VALOR A RECEBER"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   2400
      TabIndex        =   8
      Top             =   1695
      Width           =   2265
      Begin MSMask.MaskEdBox mskAReceber 
         Height          =   420
         Left            =   105
         TabIndex        =   9
         Top             =   315
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   741
         _Version        =   393216
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Valor da Comissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   75
      TabIndex        =   7
      Top             =   1680
      Width           =   2280
      Begin MSMask.MaskEdBox mskValorComissao 
         Height          =   420
         Left            =   60
         TabIndex        =   1
         Top             =   330
         Width           =   2145
         _ExtentX        =   3784
         _ExtentY        =   741
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "%Comissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   2385
      TabIndex        =   6
      Top             =   735
      Width           =   2280
      Begin MSMask.MaskEdBox mskComissao 
         Height          =   420
         Left            =   75
         TabIndex        =   0
         Top             =   270
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   741
         _Version        =   393216
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "VALOR VENDIDO"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   90
      TabIndex        =   4
      Top             =   735
      Width           =   2265
      Begin MSMask.MaskEdBox mskValorRecebimento 
         Height          =   420
         Left            =   60
         TabIndex        =   5
         Top             =   270
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   741
         _Version        =   393216
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
   End
   Begin VB.CommandButton cmdReceber 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Receber"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1650
      Left            =   4710
      Picture         =   "frmRevendaCalcularComissao.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   840
      Width           =   1545
   End
   Begin VB.Label lblRevendedor 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   75
      TabIndex        =   3
      Top             =   135
      Width           =   6180
   End
End
Attribute VB_Name = "frmRevenda_CalcularComissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Function Revenda_CalcularValorComissao(Optional nValorComissao As Currency) As Boolean
On Error GoTo sdkjsk


Dim nComissao As Currency
Dim nValorVendido As Currency
Dim nPercComissao As Currency
Dim nValorAReceber As Currency

If IsNumeric(mskComissao) Then
    nPercComissao = CCur(mskComissao)
End If

If IsNumeric(mskValorRecebimento) Then
    nValorVendido = CCur(mskValorRecebimento)
End If

If nValorComissao = 0 Then
    nComissao = Round2(nValorVendido * (nPercComissao / 100), 2)
Else
    nComissao = nValorComissao
End If
nValorAReceber = nValorVendido - nComissao

mskValorComissao = nComissao
'mskComissao = nComissao

mskAReceber = nValorVendido - nComissao

CalcularValor = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Private Sub cmdReceber_Click()
On Error GoTo skdasjk


frmRevenda.Revenda_ValorAReceber = CCur(mskAReceber)

Unload Me


Exit Sub
skdasjk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

Revenda_CalcularValorComissao

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
   Unload Me
End If
End Sub

Private Sub mskComissao_GotFocus()
 
mskComissao.BackColor = &HC0FFFF
mskComissao.SelStart = 0
mskComissao.SelLength = Len(mskComissao)

End Sub

Private Sub mskComissao_LostFocus()
On Error GoTo dskjdskj
mskComissao.BackColor = &HFFFFFF

If IsNumeric(mskComissao) Then
   Dim nPerComissao As Currency
   nPerComissao = CCur(mskComissao)
   If nPerComissao < 0 Or nPerComissao > 100 Then
      MsgBox "percentual de comissão inválido. Faixa aceita [1-100]%", vbExclamation
      mskComissao = 0
      mskComissao.SetFocus
      Exit Sub
   End If
Else
    MsgBox "percentual de comissão inválido", vbExclamation
    mskComissao = 0
    mskComissao.SetFocus
End If

Revenda_CalcularValorComissao

Exit Sub
dskjdskj:
MsgBox Err.Description
End Sub

Private Sub mskValorComissao_GotFocus()

mskValorComissao.BackColor = &HC0FFFF
mskValorComissao.SelStart = 0
mskValorComissao.SelLength = Len(mskValorComissao)

End Sub

Private Sub mskValorComissao_LostFocus()
On Error GoTo dskjdsjk
mskValorComissao.BackColor = &H80000005
If IsNumeric(mskValorComissao) Then
   Dim nValComissao As Currency
   nValComissao = CCur(mskValorComissao)
   If nValComissao < 0 Or nValComissao > CCur(mskValorRecebimento) Then
      MsgBox "O valor de comissão inválido", vbExclamation
      mskValorComissao = 0
      Revenda_CalcularValorComissao
      mskValorComissao.SetFocus
      Exit Sub
   End If
   Revenda_CalcularValorComissao nValComissao
   
Else
    MsgBox "O Valor de comissão inválido", vbExclamation
    mskValorComissao = 0
    Revenda_CalcularValorComissao
    mskValorComissao.SetFocus
End If

Exit Sub
dskjdsjk:
MsgBox Err.Description


End Sub
