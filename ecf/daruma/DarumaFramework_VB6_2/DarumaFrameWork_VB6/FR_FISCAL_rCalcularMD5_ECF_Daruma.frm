VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FR_FISCAL_rCalcularMD5_ECF_Daruma 
   Caption         =   "Método rCalcularMD5_ECF_Daruma"
   ClientHeight    =   4485
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5850
   LinkTopic       =   "FR_FISCAL_rCalcularMD5_ECF_Daruma"
   ScaleHeight     =   4485
   ScaleWidth      =   5850
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   255
      Left            =   5280
      TabIndex        =   8
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2520
      TabIndex        =   7
      Top             =   3960
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4200
      TabIndex        =   6
      Top             =   3960
      Width           =   1455
   End
   Begin VB.TextBox TB_MD5Ascii 
      Height          =   1125
      Left            =   360
      TabIndex        =   2
      Top             =   2640
      Width           =   5295
   End
   Begin VB.TextBox TB_MD5Hex 
      Height          =   1125
      Left            =   360
      TabIndex        =   1
      Top             =   1080
      Width           =   5295
   End
   Begin VB.TextBox TB_Caminho 
      Height          =   285
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   4815
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   3960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label3 
      Caption         =   "Retorna MD5 Gerado Ascii"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   2400
      Width           =   5175
   End
   Begin VB.Label Label2 
      Caption         =   "Retorna MD5 Gerado Hexadecimal"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   840
      Width           =   5175
   End
   Begin VB.Label Label1 
      Caption         =   "Caminho do arquivo que será gerado o MD5"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   120
      Width           =   5175
   End
End
Attribute VB_Name = "FR_FISCAL_rCalcularMD5_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()
Dim StrTeste As String

  CommonDialog1.ShowOpen
  StrTeste = CommonDialog1.FileName
  TB_Caminho.Text = StrTeste
  
End Sub

Private Sub Text2_Change()

End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Caminho As String
 Dim Str_MD5HEX As String
 Dim Str_MD5Ascii As String
        
Str_MD5HEX = Space(50)
Str_MD5Ascii = Space(50)
        
              
        Str_Caminho = TB_Caminho.Text

        iRetorno = rCalcularMD5_ECF_Daruma(Str_Caminho, Str_MD5HEX, Str_MD5Ascii)
       
        TB_MD5Hex.Text = Str_MD5HEX
        TB_MD5Ascii.Text = Str_MD5Ascii
        
         DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
