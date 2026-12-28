VERSION 5.00
Begin VB.Form frmStatusECF 
   Caption         =   "Dados do ECF"
   ClientHeight    =   5415
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4320
   LinkTopic       =   "Form1"
   ScaleHeight     =   5415
   ScaleWidth      =   4320
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtNumProprietarios 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   2160
      TabIndex        =   10
      Top             =   4080
      Width           =   615
   End
   Begin VB.TextBox edtGrandeTotal 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   9
      Top             =   3600
      Width           =   2415
   End
   Begin VB.Frame Frame1 
      Caption         =   "Software Básico"
      Height          =   1815
      Left            =   240
      TabIndex        =   13
      Top             =   1560
      Width           =   3735
      Begin VB.TextBox edtHoraSB 
         BackColor       =   &H80000011&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1680
         TabIndex        =   8
         Top             =   1200
         Width           =   1815
      End
      Begin VB.TextBox edtDataSB 
         BackColor       =   &H80000011&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1680
         TabIndex        =   7
         Top             =   720
         Width           =   1815
      End
      Begin VB.TextBox edtVersao 
         BackColor       =   &H80000011&
         Enabled         =   0   'False
         Height          =   375
         Left            =   1320
         TabIndex        =   6
         Top             =   240
         Width           =   2175
      End
      Begin VB.Label Label6 
         Caption         =   "Hora de gravação:"
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label Label5 
         Caption         =   "Data de gravação:"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Versão:"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2400
      TabIndex        =   2
      Top             =   4800
      Width           =   1575
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   4800
      Width           =   1575
   End
   Begin VB.TextBox edtNumSerie 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   1080
      Width           =   2415
   End
   Begin VB.TextBox edtModelo 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   4
      Top             =   600
      Width           =   2775
   End
   Begin VB.TextBox edtMarca 
      BackColor       =   &H80000011&
      Enabled         =   0   'False
      Height          =   375
      Left            =   1200
      TabIndex        =   3
      Top             =   120
      Width           =   2775
   End
   Begin VB.Label Label8 
      Caption         =   "Número de proprietários:"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   4200
      Width           =   1815
   End
   Begin VB.Label Label7 
      Caption         =   "Grande Total:"
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "Número de série:"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "Modelo:"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Marca:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   615
   End
End
Attribute VB_Name = "frmStatusECF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim strMarca As String
    Dim strModelo As String
    Dim strVersao As String
    Dim strNumSerie As String
    Dim strGrandeTotal As String
    Dim strNumProprietarios As String
    Dim strDataSB As String
    Dim strHoraSB As String
    
    strMarca = Space(20)
    strModelo = Space(20)
    strVersao = Space(20)
    strNumSerie = Space(20)
    strGrandeTotal = Space(18)
    strNumProprietarios = Space(4)
    strDataSB = Space(6)
    strHoraSB = Space(6)
    
    iRetorno = Elgin.VerificaStatusDadosECF(strMarca, strModelo, strVersao, _
                strNumSerie, strGrandeTotal, strNumProprietarios, strDataSB, _
                strHoraSB)
    
    edtMarca.Text = strMarca
    edtModelo.Text = strModelo
    edtVersao.Text = strVersao
    edtNumSerie.Text = strNumSerie
    edtGrandeTotal.Text = strGrandeTotal
    edtNumProprietarios.Text = strNumProprietarios
    edtDataSB.Text = strDataSB
    edtHoraSB.Text = strHoraSB
    
    TrataRetorno (iRetorno)
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
