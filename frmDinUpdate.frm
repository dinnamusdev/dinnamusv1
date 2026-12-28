VERSION 5.00
Begin VB.Form frmDinUpdate 
   BorderStyle     =   0  'None
   Caption         =   "Form4"
   ClientHeight    =   2115
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6240
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   6240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00000000&
      Height          =   375
      Left            =   5790
      MaskColor       =   &H00000000&
      Picture         =   "frmDinUpdate.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      UseMaskColor    =   -1  'True
      Width           =   420
   End
   Begin VB.CommandButton cmdDinnamuSUpdate 
      Caption         =   "DinnamuS Update"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1350
      Left            =   180
      Picture         =   "frmDinUpdate.frx":055C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   510
      Width           =   2925
   End
   Begin VB.CommandButton cmdConfig 
      Caption         =   "Configurações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1350
      Left            =   3120
      Picture         =   "frmDinUpdate.frx":0A9F
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   495
      Width           =   2925
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   1710
      Left            =   0
      TabIndex        =   4
      Top             =   390
      Width           =   6225
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "ATUALIZAÇÃO DINNAMUS"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   5880
   End
End
Attribute VB_Name = "frmDinUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdConfig_Click()
    If SolicitaAutorizacao Then
        Dim nId As Long
        nId = Shell("dinnamusupdate1.exe SINCRONIZAR_CONFIG", vbNormalFocus)
        WaitForAppTerminate nId
    End If
End Sub

Private Sub cmdDinnamuSUpdate_Click()
If MsgBox("PARA REALIZAR O DINNAMUS UPDATE CORRETAMENTE É NECESSARIO ENCERRAR QUALQUER OUTRA TELA DO DINNAMUS" & vbCrLf & VBCLF & "CONFIRMA ?", vbQuestion + vbYesNo, "DINNAMUS UPDATE") = vbYes Then
   If MsgBox("O APLICATIVO SERÁ ENCERRADO PARA A EXECUÇÃO DO DINNAMUS UPDATE" & vbCrLf & vbCrLf & "CONFIRMA A EXECUÇÃO DO DINNAMUS UPDATE ?", vbQuestion + vbYesNo) = vbYes Then
    Shell "dinnamusupdate1.exe", vbNormalFocus
    End
   End If
End If
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub


Function SolicitaAutorizacao() As Boolean
On Error GoTo dkjdkjs
Dim cLiberacaoSenha As String
Dim cContraSenha As String
cContraSenha = GerarContraSenha()
cLiberacaoSenha = InputBox("Codigo de Autorização de Modificação" & vbCrLf & vbCrLf & "Código : " & cContraSenha & " ", "Autorização de Modificação DinnamuS Update")
If cLiberacaoSenha <> SenhaDeLiberacao(cContraSenha) Then
   MsgBox "A senha de liberação não confere" & vbCrLf & vbCrLf & "Entre em contato com o suporte DTI", vbInformation, "Senha Inválida"
   Exit Function
End If

SolicitaAutorizacao = True
Exit Function
dkjdkjs:
MsgBox Err.Description
End Function

Function GerarContraSenha() As String
On Error GoTo sdnksjk
Dim nContraSenha As Long
Randomize Second(Time)
nContraSenha = Int((4000 - 8000 + 1) * Rnd + 4000) + CDbl(Format(Time, "mmhh"))

Dim UltimoCampo As String
UltimoCampo = CStr(Oct(nContraSenha + Oct(nContraSenha)))

If Right(UltimoCampo, 1) = "0" Then
    UltimoCampo = UltimoCampo & Left(UltimoCampo, 1)
End If
GerarContraSenha = CStr(Oct(nContraSenha)) & " - " & CStr(nContraSenha) & " - " & UltimoCampo


Exit Function
sdnksjk:
MsgBox Err.Description
 
End Function

Function SenhaDeLiberacao(cContraSenha As String) As String
On Error GoTo dskjdskj

Dim vrLista As Variant
Dim nSenhaLiberacao As Integer
vrLista = Split(cContraSenha, "-")
For i = 0 To UBound(vrLista)
    nSenhaLiberacao = nSenhaLiberacao + Val(Left(Trim(vrLista(i)), 1))
Next
nSenhaLiberacao = nSenhaLiberacao * Right(vrLista(i - 1), 1)
SenhaDeLiberacao = nSenhaLiberacao

Exit Function
dskjdskj:
MsgBox Err.Description

End Function

