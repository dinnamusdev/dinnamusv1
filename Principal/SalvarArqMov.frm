VERSION 5.00
Begin VB.Form SalvarArqMov 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Localização dos Arquivos"
   ClientHeight    =   4785
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4290
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form5"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4785
   ScaleWidth      =   4290
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   555
      Left            =   3353
      Picture         =   "SalvarArqMov.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3645
      Width           =   915
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Selecionar"
      Height          =   555
      Left            =   3353
      Picture         =   "SalvarArqMov.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2685
      Width           =   915
   End
   Begin VB.TextBox Localizacao 
      Height          =   285
      Left            =   60
      TabIndex        =   1
      Top             =   525
      Width           =   4185
   End
   Begin VB.DirListBox Dir1 
      Height          =   3240
      Left            =   60
      TabIndex        =   0
      Top             =   930
      Width           =   3255
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   60
      TabIndex        =   3
      Top             =   4395
      Width           =   3240
   End
   Begin VB.Shape Shape1 
      BorderStyle     =   0  'Transparent
      FillColor       =   &H00808080&
      FillStyle       =   0  'Solid
      Height          =   4020
      Left            =   3315
      Top             =   915
      Width           =   1305
   End
   Begin VB.Label Label1 
      Caption         =   "Selecione o local para efetuar a gravação dos arquivos de Movimentação do Estoque."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   90
      TabIndex        =   2
      Top             =   60
      Width           =   4050
   End
End
Attribute VB_Name = "SalvarArqMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vFormulario As String
 


Private Sub FlatBttn2_Click()
Unload Me
End Sub

Private Sub Command1_Click()
If Len(Trim(Localizacao)) = 0 Then
   MsgBox "É NECESSÁRIO ESPECIFICAR UM CAMINHO PARA A GRAVAÇÃO DOS ARQUIVOS", vbInformation, "Caminho de Gravação"
Else
    If vFormulario = "GerarPLU" Then
        GerarPLU.vLocalGravacao = Localizacao
    ElseIf vFormulario = "ConfirmarTransferencia" Then
            ConsultaTransferencia.Caminho = Localizacao
    ElseIf vFormulario = "CopiarProdutos" Then
           CopiarProdutos.Caminho = Localizacao
    ElseIf vFormulario = "TransferirVendas" Then
           TransferirVendas.txtCaminho = Localizacao
    ElseIf vFormulario = "TransPorPeriodo" Then
           TransPorPeriodo.caminhodestino = Localizacao
    Else
        Transferencia.Caminho = Localizacao
    End If
    Unload Me
End If
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Dir1_Change()
On Error GoTo skjsdkj
Localizacao.text = Dir1.Path
Exit Sub
skjsdkj:
MsgBox Err.Description
Dir1.Path = "c:\"
Drive1.Drive = "C:\"
Resume Next
End Sub

Private Sub Dir1_KeyPress(KeyAscii As Integer)
If KeyAscii = (13) Then
 
Localizacao.text = Dir1.Path
 
End If

End Sub

Private Sub Drive1_Change()
On Error GoTo skjsdkj

    Dir1.Path = Drive1.Drive
    

Exit Sub
skjsdkj:
MsgBox Err.Description
Dir1.Path = "c:\"
Drive1.Drive = "C:\"
Resume Next
End Sub

Private Sub Fechar_Click()

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys "{tab}"
End If
End Sub

Private Sub Localizacao_Change()
Localizacao.text = Dir1.Path
End Sub

Private Sub Selecionar_Click()

End Sub

Private Sub Localizacao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1_Click
End If
End Sub
