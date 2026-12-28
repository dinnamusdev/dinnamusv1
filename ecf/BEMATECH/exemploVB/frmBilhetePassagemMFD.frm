VERSION 5.00
Begin VB.Form frmBilhetePassagemMFD 
   Caption         =   "Abertura do Bilhete de Passagem MFD"
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7590
   LinkTopic       =   "Form1"
   ScaleHeight     =   4920
   ScaleWidth      =   7590
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Informações do Bilhete"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7335
      Begin VB.TextBox txtEndereco 
         Height          =   285
         Left            =   1800
         TabIndex        =   26
         Top             =   3720
         Width           =   5295
      End
      Begin VB.TextBox txtUFDestino 
         Height          =   285
         Left            =   6000
         MaxLength       =   2
         TabIndex        =   20
         Top             =   2640
         Width           =   615
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "frmBilhetePassagemMFD.frx":0000
         Left            =   1800
         List            =   "frmBilhetePassagemMFD.frx":001F
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   2640
         Width           =   2415
      End
      Begin VB.TextBox txtLinha 
         Height          =   285
         Left            =   1800
         TabIndex        =   6
         Text            =   "Curitiba x São Paulo - Leito"
         Top             =   1200
         Width           =   5295
      End
      Begin VB.TextBox txtRG 
         Height          =   285
         Left            =   1800
         TabIndex        =   22
         Top             =   3000
         Width           =   5295
      End
      Begin VB.TextBox txtNome 
         Height          =   285
         Left            =   1800
         TabIndex        =   24
         Top             =   3360
         Width           =   5295
      End
      Begin VB.TextBox txtAgencia 
         Height          =   285
         Left            =   1800
         TabIndex        =   8
         Text            =   "Agência Turismo"
         Top             =   1560
         Width           =   5295
      End
      Begin VB.TextBox txtData 
         Height          =   285
         Left            =   1800
         TabIndex        =   10
         Text            =   "14/10/2003"
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox txtPoltrona 
         Height          =   285
         Left            =   1800
         TabIndex        =   14
         Text            =   "29"
         Top             =   2280
         Width           =   495
      End
      Begin VB.TextBox txtHora 
         Height          =   285
         Left            =   6000
         TabIndex        =   12
         Text            =   "23:25:00"
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox txtPlataforma 
         Height          =   285
         Left            =   6000
         TabIndex        =   16
         Text            =   "D1"
         Top             =   2280
         Width           =   615
      End
      Begin VB.TextBox txtDestino 
         Height          =   285
         Left            =   1800
         TabIndex        =   4
         Text            =   "São Paulo"
         Top             =   840
         Width           =   5295
      End
      Begin VB.TextBox txtEmbarque 
         Height          =   285
         Left            =   1800
         TabIndex        =   2
         Text            =   "Curitiba"
         Top             =   480
         Width           =   5295
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "Endereço:"
         Height          =   195
         Left            =   240
         TabIndex        =   25
         Top             =   3720
         Width           =   735
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "UF de Destino:"
         Height          =   195
         Left            =   4560
         TabIndex        =   19
         Top             =   2640
         Width           =   1065
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "Tipo do Bilhete:"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   2640
         Width           =   1110
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Local de Embarque:"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   480
         Width           =   1425
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Destino:"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Linha:"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1200
         Width           =   435
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "RG:"
         Height          =   195
         Left            =   240
         TabIndex        =   21
         Top             =   3000
         Width           =   285
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Nome:"
         Height          =   195
         Left            =   240
         TabIndex        =   23
         Top             =   3360
         Width           =   465
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Agência:"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   1560
         Width           =   630
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Data de Embarque:"
         Height          =   195
         Left            =   240
         TabIndex        =   9
         Top             =   1920
         Width           =   1380
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Hora do Embarque:"
         Height          =   195
         Left            =   4560
         TabIndex        =   11
         Top             =   1920
         Width           =   1380
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Poltrona:"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   2280
         Width           =   630
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Plataforma:"
         Height          =   195
         Left            =   4560
         TabIndex        =   15
         Top             =   2280
         Width           =   795
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4920
      TabIndex        =   27
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton cmdFechar 
      Cancel          =   -1  'True
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   6240
      TabIndex        =   28
      Top             =   4440
      Width           =   1215
   End
End
Attribute VB_Name = "frmBilhetePassagemMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    
    If Combo1.ListIndex > 2 And txtUFDestino = "" Then
        MsgBox "Digite a UF de destino", vbOKOnly + vbExclamation, "Bilhete de Passagem MFD"
        txtUFDestino.SetFocus
        Exit Sub
    End If
    
    Retorno = Bematech_FI_AbreBilhetePassagemMFD(txtEmbarque, txtDestino, txtLinha, _
                  txtAgencia, txtData, txtHora, txtPoltrona, txtPlataforma, _
                  Combo1.ListIndex, txtRG, txtNome, txtEndereco, txtUFDestino)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Abertura do Bilhete de Passagem MFD")
End Sub

Private Sub Form_Load()
    txtData = Format(Date, "dd/mm/yyyy")
    Combo1.ListIndex = 0 'seleciona o tipo Rodoviario intermunicipal como default
    Call CentralizaJanela(frmBilhetePassagemMFD)
End Sub

Private Sub txtAgencia_GotFocus()
    Call DestacaTexto(txtAgencia)
End Sub

Private Sub txtData_GotFocus()
    Call DestacaTexto(txtData)
End Sub

Private Sub txtDestino_GotFocus()
    Call DestacaTexto(txtDestino)
End Sub

Private Sub txtEmbarque_GotFocus()
    Call DestacaTexto(txtEmbarque)
End Sub

Private Sub txtHora_GotFocus()
    Call DestacaTexto(txtHora)
End Sub

Private Sub txtLinha_GotFocus()
    Call DestacaTexto(txtLinha)
End Sub

Private Sub txtEndereco_GotFocus()
    Call DestacaTexto(txtEndereco)
End Sub

Private Sub txtNome_GotFocus()
    Call DestacaTexto(txtNome)
End Sub

Private Sub txtPlataforma_GotFocus()
    Call DestacaTexto(txtPlataforma)
End Sub

Private Sub txtPoltrona_GotFocus()
    Call DestacaTexto(txtPoltrona)
End Sub

Private Sub txtRG_GotFocus()
    Call DestacaTexto(txtRG)
End Sub

Private Sub txtUFDestino_GotFocus()
    Call DestacaTexto(txtUFDestino)
End Sub
