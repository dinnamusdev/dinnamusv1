VERSION 5.00
Begin VB.Form frmNFERegistroDinnamuS 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Registrar Componente NFE"
   ClientHeight    =   3450
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6990
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3450
   ScaleWidth      =   6990
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "&Gerar Lib"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   2475
      TabIndex        =   13
      Top             =   2730
      Width           =   1980
   End
   Begin VB.PictureBox Picture1 
      Height          =   2160
      Left            =   4830
      Picture         =   "frmNFEREgistroComponente.frx":0000
      ScaleHeight     =   2100
      ScaleWidth      =   1980
      TabIndex        =   12
      Top             =   15
      Width           =   2040
   End
   Begin VB.CommandButton cmdRemoverRegistro 
      Caption         =   "&Remover Registro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   4860
      TabIndex        =   11
      Top             =   2715
      Width           =   1980
   End
   Begin VB.CommandButton cmdBuscarPastaFrame 
      Caption         =   "..."
      Height          =   330
      Left            =   6570
      TabIndex        =   10
      Top             =   2190
      Width           =   315
   End
   Begin VB.TextBox txtPastaFrame 
      Height          =   300
      Left            =   135
      TabIndex        =   8
      Top             =   2190
      Width           =   6345
   End
   Begin VB.CommandButton cmdLocalizarPastaApp 
      Caption         =   "..."
      Height          =   330
      Left            =   4485
      TabIndex        =   7
      Top             =   1455
      Width           =   315
   End
   Begin VB.TextBox txtPastaApp 
      Height          =   300
      Left            =   150
      TabIndex        =   6
      Top             =   1455
      Width           =   4320
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Registrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   195
      TabIndex        =   4
      Top             =   2715
      Width           =   1980
   End
   Begin VB.TextBox txtLiberacao 
      Height          =   300
      Left            =   1665
      TabIndex        =   3
      Top             =   705
      Width           =   2850
   End
   Begin VB.TextBox txtRegistro 
      BackColor       =   &H00C0C0C0&
      Height          =   300
      Left            =   1665
      TabIndex        =   1
      Top             =   195
      Width           =   2850
   End
   Begin VB.Label Label4 
      Caption         =   "Pasta do Framework"
      Height          =   225
      Left            =   165
      TabIndex        =   9
      Top             =   1905
      Width           =   1650
   End
   Begin VB.Label Label3 
      Caption         =   "Pasta da Aplicação"
      Height          =   225
      Left            =   180
      TabIndex        =   5
      Top             =   1170
      Width           =   1650
   End
   Begin VB.Label Label2 
      Caption         =   "Codigo de Liberação"
      Height          =   270
      Left            =   150
      TabIndex        =   2
      Top             =   765
      Width           =   1785
   End
   Begin VB.Label Label1 
      Caption         =   "Codigo de Registro"
      Height          =   270
      Left            =   150
      TabIndex        =   0
      Top             =   255
      Width           =   1785
   End
End
Attribute VB_Name = "frmNFERegistroDinnamuS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdRemoverRegistro_Click()
If RTrim(LTrim(txtLiberacao)) <> GerarLiberacao(LTrim(RTrim(txtRegistro))) Then
    MsgBox "Codigo de Liberação inválido", vbInformation
Else

    If Len(Trim(Dir(txtPastaFrame & "\regasm.exe"))) = 0 Then
       MsgBox "Não foi localizado o .net framework", vbInformation
       Exit Sub
    End If
    
    If Len(Trim(Dir(txtPastaApp & "\iNFeDll.dll"))) = 0 Then
       MsgBox "Não foi localizado o componente da NFE", vbInformation
       Exit Sub
    End If
    
    Dim nRet As Integer
    nRet = Shell(txtPastaFrame & "\regasm.exe " & txtPastaApp & "\iNFeDll.dll /u  /codebase /tlb", vbHide)
    MsgBox "Registro do Componente NFE removido com sucesso", vbInformation
End If


Exit Sub
skdjsdk:
MsgBox Err.Description


End Sub

Private Sub Command2_Click()
txtLiberacao = GerarLiberacao(txtRegistro)
End Sub

Private Sub cmdBuscarPastaFrame_Click()
 
Dim cPastaApp As String
cPastaApp = BuscaDiretorioCPU(Me.hWnd, "Busca Pasta Framework")
If Len(Trim(cPastaApp)) > 0 Then
    txtPastaFrame = cPastaApp
End If


End Sub

Private Sub cmdLocalizarPastaApp_Click()
Dim cPastaApp As String
cPastaApp = BuscaDiretorioCPU(Me.hWnd, "Busca Pasta Aplicação")
If Len(Trim(cPastaApp)) > 0 Then
    txtPastaApp = cPastaApp
End If
End Sub

Private Sub Command1_Click()
On Error GoTo skdjsdk

    If RTrim(LTrim(txtLiberacao)) <> GerarLiberacao(LTrim(RTrim(txtRegistro))) Then
        MsgBox "Codigo de Liberação inválido", vbInformation
    Else
    
        If Len(Trim(Dir(txtPastaFrame & "\regasm.exe"))) = 0 Then
           MsgBox "Não foi localizado o .net framework", vbInformation
           Exit Sub
        End If
        
        If Len(Trim(Dir(txtPastaApp & "\iNFeDll.dll"))) = 0 Then
           MsgBox "Não foi localizado o componente da NFE", vbInformation
           Exit Sub
        End If
        
        Dim nRet As Integer
        nRet = Shell(txtPastaFrame & "\regasm.exe " & txtPastaApp & "\iNFeDll.dll  /codebase /tlb", vbHide)
        MsgBox "Componente NFE Registrado com sucesso", vbInformation
    End If
    
    
    Exit Sub
skdjsdk:
    MsgBox Err.Description
    
End Sub

Private Sub Command3_Click()

End Sub

Private Sub Form_Activate()

If Not InicializarCampos Then
    Unload Me
    Exit Sub
End If


End Sub

Function InicializarCampos() As Boolean
On Error GoTo ksjdksj

txtRegistro = GerarChave()

txtPastaApp = UCase(CurDir)
Dim cNomePastaWindows As String
cNomePastaWindows = String(100, " ")

GetWindowsDirectory cNomePastaWindows, 1000
txtPastaFrame = LTrim(RTrim(cNomePastaWindows))
 
txtPastaFrame = txtPastaFrame & "\Microsoft.NET\Framework\v4.0.30319"
 
InicializarCampos = True

Exit Function
ksjdksj:
MsgBox Err.Description

End Function
Function GerarChave() As String
On Error GoTo ksjdksj
Dim cChave As String
Dim nRandomico As Currency
Dim nInt As Integer
nInt = Second(Time)
Randomize nInt

nRandomico = Int(Rnd * 125)

Randomize nInt + 1
cChave = CStr(nRandomico)

nRandomico = Int(Rnd * 125)
Randomize nInt + 2
cChave = cChave & "." & CStr(nRandomico)


nRandomico = Int(Rnd * 125)

Randomize nInt + 3

cChave = cChave & "." & CStr(nRandomico)

nRandomico = Int(Rnd * 125)

Randomize nInt + 4

cChave = cChave & "." & CStr(nRandomico)
  

GerarChave = cChave

Exit Function
ksjdksj:
MsgBox Err.Description

End Function


Function GerarLiberacao(cRegistro As String) As String
On Error GoTo skdjsjk
Dim cLiberacao As String

cLiberacao = Replace(StrReverse(cRegistro), ".", "")

cLiberacao = Round2(Sqr(cLiberacao), 0)

cLiberacao = StrReverse(cLiberacao)

GerarLiberacao = cLiberacao

Exit Function
skdjsjk:
Resume Next
MsgBox Err.Description
End Function

