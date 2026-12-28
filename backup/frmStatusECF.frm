VERSION 5.00
Begin VB.Form frmStatusECF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Verificar Status - ECF"
   ClientHeight    =   4275
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9330
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4275
   ScaleWidth      =   9330
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Height          =   3615
      Left            =   6585
      Picture         =   "frmStatusECF.frx":0000
      ScaleHeight     =   3555
      ScaleWidth      =   2565
      TabIndex        =   3
      Top             =   75
      Width           =   2625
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
      Height          =   435
      Left            =   6615
      TabIndex        =   2
      Top             =   3705
      Width           =   2625
   End
   Begin VB.TextBox txtStatus 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3660
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   495
      Width           =   6510
   End
   Begin VB.Label lblDadosECF 
      BorderStyle     =   1  'Fixed Single
      Height          =   375
      Left            =   15
      TabIndex        =   0
      Top             =   75
      Width           =   6540
   End
End
Attribute VB_Name = "frmStatusECF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bManterFormAberto As Boolean
Public bMensagemErroECF As Boolean
Public bTesteOK As Boolean

Private Sub cmdFechar_Click()
Me.Hide
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskd



If lblDadosECF = "Daruma Framework" Then
   Dim cMSGTeste As String
   
   While cMSGTeste <> "TERMINOU" And cMSGTeste <> "ERRO"
   
         cMSGTeste = DarumaFramework_VerificarStatus()
         
         If Len(Trim(cMSGTeste)) > 0 And cMSGTeste <> "TERMINOU" Then
         
            If cMSGTeste Like "*-(e)*" Then
               bMensagemErroECF = True
            End If
            
            DoEvents
            
            If cMSGTeste Like "*dia anterior*" Then
               cMSGTeste = Replace(cMSGTeste, "anterior", "anterior [" & Darumaframework_DataMovimentoECF() & "]")
            End If
            
            If cMSGTeste Like "*-(e)*" Then
                txtStatus = txtStatus & UCase(Replace(cMSGTeste, "-(e)", " - << ERRO >>")) & vbCrLf
            ElseIf cMSGTeste Like "*-(m)*" Then
                txtStatus = txtStatus & Replace(cMSGTeste, "-(m)", "") & vbCrLf
            Else
                txtStatus = txtStatus & cMSGTeste & vbCrLf
            End If
            
            SendKeys "^{end}"
          
         End If
           
   Wend
   If cMSGTeste = "TERMINOU" Then
      bTesteOK = True
      If bMensagemErroECF Then
        txtStatus = txtStatus & vbCrLf & "<<<  MÓDULO FISCAL BLOQUEADO. CLIQUE EM FECHAR >>>"
      End If
   End If
   
   If Not bMensagemErroECF Then
      If Not bManterFormAberto Then
         Me.Hide
      End If
   End If
   
End If

Exit Sub
skdjskd:
MsgBox Err.Description
 Me.Hide
End Sub

Private Sub Form_Load()
bMensagemErroECF = False
bTesteOK = False
End Sub
