VERSION 5.00
Begin VB.Form frmBilhetePassagem 
   Caption         =   "Abertura do Bilhete de Passagem"
   ClientHeight    =   4890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4890
   ScaleWidth      =   6855
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5520
      TabIndex        =   13
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   4200
      TabIndex        =   12
      Top             =   4440
      Width           =   1215
   End
   Begin VB.TextBox txtDestino 
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Text            =   "São Paulo"
      Top             =   1680
      Width           =   4695
   End
   Begin VB.TextBox txtPlataforma 
      Height          =   285
      Left            =   5520
      TabIndex        =   9
      Text            =   "D1"
      Top             =   3840
      Width           =   615
   End
   Begin VB.TextBox txtHora 
      Height          =   285
      Left            =   5520
      TabIndex        =   7
      Text            =   "23:25:00"
      Top             =   3480
      Width           =   1095
   End
   Begin VB.TextBox txtPoltrona 
      Height          =   285
      Left            =   1920
      TabIndex        =   8
      Text            =   "29"
      Top             =   3840
      Width           =   495
   End
   Begin VB.TextBox txtData 
      Height          =   285
      Left            =   1920
      TabIndex        =   6
      Text            =   "29/08/2000"
      Top             =   3480
      Width           =   1095
   End
   Begin VB.TextBox txtAgencia 
      Height          =   285
      Left            =   1920
      TabIndex        =   5
      Text            =   "Agência Turismo"
      Top             =   3120
      Width           =   4695
   End
   Begin VB.TextBox txtAgente 
      Height          =   285
      Left            =   1920
      TabIndex        =   4
      Top             =   2760
      Width           =   4695
   End
   Begin VB.TextBox txtPrefixo 
      Height          =   285
      Left            =   1920
      TabIndex        =   3
      Top             =   2400
      Width           =   4695
   End
   Begin VB.TextBox txtLinha 
      Height          =   285
      Left            =   1920
      TabIndex        =   2
      Text            =   "Curitiba x São Paulo - Leito"
      Top             =   2040
      Width           =   4695
   End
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
      TabIndex        =   14
      Top             =   120
      Width           =   6615
      Begin VB.TextBox txtEmbarque 
         Height          =   285
         Left            =   1800
         TabIndex        =   0
         Text            =   "Curitiba"
         Top             =   1200
         Width           =   4695
      End
      Begin VB.CheckBox chkImprimeEnfatizado 
         Caption         =   "Imprime as informações de EMBARQUE, POLTRONA e PLATAFORNA enfatizadas"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   720
         Value           =   1  'Checked
         Width           =   6255
      End
      Begin VB.CheckBox chkImprimeValorFinal 
         Caption         =   "Imprime o valor pago no final do cupom"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Value           =   1  'Checked
         Width           =   3255
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "Plataforma:"
         Height          =   195
         Left            =   3960
         TabIndex        =   24
         Top             =   3720
         Width           =   795
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "Poltrona:"
         Height          =   195
         Left            =   240
         TabIndex        =   23
         Top             =   3720
         Width           =   630
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "Hora do Embarque:"
         Height          =   195
         Left            =   3960
         TabIndex        =   22
         Top             =   3360
         Width           =   1380
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "Data de Embarque:"
         Height          =   195
         Left            =   240
         TabIndex        =   21
         Top             =   3360
         Width           =   1380
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Agência:"
         Height          =   195
         Left            =   240
         TabIndex        =   20
         Top             =   3000
         Width           =   630
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Agente:"
         Height          =   195
         Left            =   240
         TabIndex        =   19
         Top             =   2640
         Width           =   555
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Prefixo:"
         Height          =   195
         Left            =   240
         TabIndex        =   18
         Top             =   2280
         Width           =   525
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Linha:"
         Height          =   195
         Left            =   240
         TabIndex        =   17
         Top             =   1920
         Width           =   435
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Destino:"
         Height          =   195
         Left            =   240
         TabIndex        =   16
         Top             =   1560
         Width           =   585
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Local de Embarque:"
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   1200
         Width           =   1425
      End
   End
End
Attribute VB_Name = "frmBilhetePassagem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim ImprimeValorFinal As String
    Dim ImprimeEnfatizado As String
    
    If chkImprimeValorFinal.Value = Checked Then
        ImprimeValorFinal = "1"
    Else
        ImprimeValorFinal = "0"
    End If
    
    If chkImprimeEnfatizado.Value = Checked Then
        ImprimeEnfatizado = "1"
    Else
        ImprimeEnfatizado = "0"
    End If
    
    Retorno = Bematech_FI_AbreBilhetePassagem(ImprimeValorFinal, ImprimeEnfatizado, _
              txtEmbarque, txtDestino, txtLinha, txtPrefixo, txtAgente, txtAgencia, txtData, _
              txtHora, txtPoltrona, txtPlataforma)
    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Abertura do Bilhete de Passagem")
    'Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmBilhetePassagem)
End Sub

Private Sub txtAgencia_GotFocus()
    Call DestacaTexto(txtAgencia)
End Sub

Private Sub txtAgente_GotFocus()
    Call DestacaTexto(txtAgente)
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

Private Sub txtPlataforma_GotFocus()
    Call DestacaTexto(txtPlataforma)
End Sub

Private Sub txtPoltrona_GotFocus()
    Call DestacaTexto(txtPoltrona)
End Sub

Private Sub txtPrefixo_GotFocus()
    Call DestacaTexto(txtPrefixo)
End Sub
