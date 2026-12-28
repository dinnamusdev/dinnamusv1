VERSION 5.00
Begin VB.Form frmStatusProprietario 
   Caption         =   "Dados do proprietário"
   ClientHeight    =   5115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   5115
   ScaleWidth      =   6585
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtIM 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1920
      TabIndex        =   13
      Top             =   2040
      Width           =   2415
   End
   Begin VB.TextBox edtIE 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1920
      TabIndex        =   12
      Top             =   1560
      Width           =   2415
   End
   Begin VB.TextBox edtCNPJ 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   11
      Top             =   1080
      Width           =   2175
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3480
      TabIndex        =   7
      Top             =   4560
      Width           =   1455
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   1440
      TabIndex        =   6
      Top             =   4560
      Width           =   1455
   End
   Begin VB.TextBox edtCliche 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   1575
      Left            =   960
      MultiLine       =   -1  'True
      TabIndex        =   5
      Top             =   2640
      Width           =   5175
   End
   Begin VB.TextBox edtNumLoja 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   600
      Width           =   1695
   End
   Begin VB.TextBox edtNumECF 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   960
      TabIndex        =   3
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label Label6 
      Caption         =   "Inscrição Municipal:"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label5 
      Caption         =   "Inscrição Estadual:"
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label4 
      Caption         =   "CNPJ:"
      Height          =   255
      Left            =   360
      TabIndex        =   8
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label3 
      Caption         =   "Clichê:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "Loja:"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "ECF:"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   375
   End
End
Attribute VB_Name = "frmStatusProprietario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strNumECF As String
    Dim strNumLoja As String
    Dim strCliche As String
    Dim strCNPJ As String
    Dim strIE As String
    Dim strIM As String
    
    strNumECF = Space(4)
    strNumLoja = Space(4)
    strCliche = Space(186)
    strCNPJ = Space(18)
    strIE = Space(15)
    strIM = Space(15)
    
    iRetorno = Elgin.VerificaStatusDadosProrietario(strNumECF, strNumLoja, strCliche, strCNPJ, strIE, strIM)
    
    edtNumECF = strNumECF
    edtNumLoja = strNumLoja
    edtCliche = strCliche
    edtCNPJ = strCNPJ
    edtIE = strIE
    edtIM = strIM
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
