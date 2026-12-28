VERSION 5.00
Begin VB.Form FR_DarumaFramework_Principal 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Daruma Framework - VB6                                      DDC - Daruma Developer Community"
   ClientHeight    =   3945
   ClientLeft      =   4860
   ClientTop       =   2925
   ClientWidth     =   7980
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   7980
   Begin VB.CommandButton BT_Help 
      Caption         =   "Help Online"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   3480
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "&Fechar"
      Height          =   375
      Left            =   6480
      TabIndex        =   8
      Top             =   3480
      Width           =   1455
   End
   Begin VB.Frame FR_Modens 
      Caption         =   "Modem:"
      Height          =   1335
      Index           =   3
      Left            =   6120
      TabIndex        =   4
      Top             =   2040
      Width           =   1815
      Begin VB.CommandButton BT_min200 
         Caption         =   "&MODEM"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame FR_ImNFiscal 
      Caption         =   "Impressoras Não-Fiscal:"
      Height          =   1335
      Index           =   2
      Left            =   3960
      TabIndex        =   3
      Top             =   2040
      Width           =   2055
      Begin VB.CommandButton BT_NFiscal 
         Caption         =   "&Impressoras Dual"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Index           =   1
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame FR_ImFiscais 
      Caption         =   "Impressoras Fiscal:"
      Height          =   1335
      Index           =   1
      Left            =   1920
      TabIndex        =   2
      Top             =   2040
      Width           =   1935
      Begin VB.CommandButton BT_Fiscal 
         Caption         =   "Impressoras &Fiscal"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame FR_Terminais 
      Caption         =   "Terminais:"
      Height          =   1335
      Index           =   0
      Left            =   0
      TabIndex        =   1
      Top             =   2040
      Width           =   1815
      Begin VB.CommandButton BT_TA2000 
         Caption         =   "&TA2000"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Index           =   0
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame FR_Painel 
      BackColor       =   &H80000005&
      Caption         =   "Frame1"
      Height          =   2295
      Left            =   0
      TabIndex        =   0
      Top             =   -240
      Width           =   8175
      Begin VB.Label LB_DLL 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   1
         Left            =   120
         TabIndex        =   7
         Top             =   1920
         Width           =   3375
      End
      Begin VB.Label LB_VB6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Visual Basic 6 - Versao 2.4.0 26/05/11"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   2
         Left            =   120
         TabIndex        =   6
         Top             =   840
         Width           =   4860
      End
      Begin VB.Label LB_DarumaFramework 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Daruma Framework"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   360
         Width           =   3195
      End
      Begin VB.Image I_DDC 
         Height          =   1200
         Left            =   5280
         Picture         =   "FR_DarumaFramework_Principal.frx":0000
         Top             =   600
         Width           =   2790
      End
   End
End
Attribute VB_Name = "FR_DarumaFramework_Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Frame1_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub Label1_Click(Index As Integer)

End Sub

Private Sub BT_Fechar_Click()
End

End Sub

Private Sub BT_Fiscal_Click()

        iRetorno = eDefinirProduto_Daruma("FISCAL")
        iRetorno = rVerificarImpressoraLigada_ECF()
        If iRetorno = 1 Then
            FR_MenuImpressoraFiscal_Principal.Show
        Else
            iRetorno = eBuscarPortaVelocidade_ECF()
            If iRetorno = 1 Then
                FR_MenuImpressoraFiscal_Principal.Show
            Else
                MsgBox ("Impressora Desligada")
            End If
        End If

        FR_MenuImpressoraFiscal_Principal.Show
        iRetorno = 0

End Sub

Private Sub BT_Help_Click()

Rem "http://www.desenvolvedoresdaruma.com.br/home/downloads/Daruma32_Help_Chm.exe"

 Dim objButton As Object
 Dim STR_Confirma As String
 
STR_Confirma = MsgBox("Help Online, para acessa-lo é necessário conexão na Internet, caso não tenha e necessite do Help entrar em contato com nossa Equipe de Suporte ao Desenvolvedor - 0800 77 0 33 20", vbQuestion + vbYesNo, "Daruma DLL Framework")
If (STR_Confirma = vbYes) Then

    Set objButton = CreateObject("InternetExplorer.Application")
    
    objButton.Visible = True
    objButton.Navigate "http://www.desenvolvedoresdaruma.com.br/home/downloads/Site_2009/HelpOnline/Daruma_Framework.htm"
    Else
    End If

End Sub

Private Sub BT_min200_Click()

Dim iRetorno As Integer

Rem MsgBox "Modulo inexistente, o desenvolvimento das funções para o Modem esta no momento indisponivel", vbInformation, "Daruma DLL Framework"

iRetorno = eDefinirProduto_Daruma("MODEM")
FR_MenuMODEM_Principal.Show (1)

End Sub

Private Sub BT_NFiscal_Click(Index As Integer)

Dim iRetorno As Integer

iRetorno = eDefinirProduto_Daruma("DUAL")
FR_MenuImpressoraDual_Principal.Show (1) 'Exibe o Formulario para as Impressoras Dual

End Sub

Private Sub BT_TA2000_Click(Index As Integer)

Dim iRetorno As Integer

iRetorno = eDefinirProduto_Daruma("TA2000")
FR_MenuTA2000_Principal.Show (1) 'Exibe o Formulario para o TA2000

End Sub

Private Sub Form_Load()
iRetorno = 0
End Sub
