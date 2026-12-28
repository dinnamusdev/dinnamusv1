VERSION 5.00
Begin VB.Form FR_DISPLAY_DarumaFrameWork 
   Caption         =   "DarumaFramework - Display "
   ClientHeight    =   4815
   ClientLeft      =   8670
   ClientTop       =   3480
   ClientWidth     =   10755
   LinkTopic       =   "Form1"
   ScaleHeight     =   4815
   ScaleWidth      =   10755
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   9600
      TabIndex        =   4
      Top             =   2760
      Width           =   975
   End
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   -120
      ScaleHeight     =   1665
      ScaleWidth      =   10905
      TabIndex        =   0
      Top             =   3240
      Width           =   10935
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   7920
         Picture         =   "FR_Display_Principal_DarumaFramework.frx":0000
         Top             =   240
         Width           =   2790
      End
      Begin VB.Label LB_INFiscal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Display"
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
         Left            =   360
         TabIndex        =   2
         Top             =   360
         Width           =   1185
      End
      Begin VB.Label LB_DLL_Dual 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   360
         TabIndex        =   1
         Top             =   840
         Width           =   3600
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Duvidas? Ligue Gratuito! - 0800 770 33 20"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   120
      TabIndex        =   3
      Top             =   2880
      Width           =   5520
   End
   Begin VB.Menu dsp_registry 
      Caption         =   "Método para Registry"
      Begin VB.Menu edefineproduto 
         Caption         =   "Método eDefinirProduto_Daruma"
      End
      Begin VB.Menu regretorna 
         Caption         =   "Método regRetornaValorChave_DarumaFramework"
      End
      Begin VB.Menu regalteravalor 
         Caption         =   "Método regAlterarValor_Daruma"
      End
   End
   Begin VB.Menu dsp_cursor 
      Caption         =   "Cursor"
      Begin VB.Menu icursorligar 
         Caption         =   "Método iCursorLigar_DSP_DarumaFramework"
      End
      Begin VB.Menu icersormover 
         Caption         =   "Método iCursorMover_DSP_DarumaFramework"
      End
      Begin VB.Menu icursorabaixo 
         Caption         =   "Método iCursorMoverAbaixo_DSP_DarumaFramework"
      End
      Begin VB.Menu icursoracima 
         Caption         =   "Método iCursorMoverAcima_DSP_DarumaFramework"
      End
      Begin VB.Menu icursorposicionar 
         Caption         =   "Método iCursorPosicionar_DSP_DarumaFramework"
      End
   End
   Begin VB.Menu msg_promo 
      Caption         =   "Mensagem Promocional"
      Begin VB.Menu iinicializarmsgpromo 
         Caption         =   "Método iIniciarMsgPromo_DSP_DarumaFramework"
      End
      Begin VB.Menu iencerrarmsgpromo 
         Caption         =   "Método iEncerrarMsgPromo_DSP_DarumaFramework"
      End
   End
   Begin VB.Menu dsp_disply 
      Caption         =   "Display"
      Begin VB.Menu ienviartexto 
         Caption         =   "Método iEnviarTexto_DSP_DarumaFramework"
      End
      Begin VB.Menu ilimpardsp 
         Caption         =   "Método iLimpar_DSP_DarumaFramework"
      End
      Begin VB.Menu iresetardsp 
         Caption         =   "Método iResetar_DSP_DarumaFramework"
      End
   End
End
Attribute VB_Name = "FR_DISPLAY_DarumaFrameWork"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me

End Sub

Private Sub edefineproduto_Click()
Dim i_Retorno As Integer

i_Retorno = eDefinirProduto_Daruma("DSP")

If (i_Retorno = 1) Then

MsgBox ("Produto Definido com Sucesso! Display ")
Else
MsgBox ("Erro ao definir produto")
End If


End Sub



Private Sub icersormover_Click()
Dim Int_mover As Integer
Dim Str_mover As String
Dim i_Retorno As Integer



Str_mover = InputBox("Digite 1 para mover para frente e -1 para trás", "DarumaFramework", 1)

Int_mover = CInt(Str_mover)

i_Retorno = iCursorLigar_DSP_DarumaFramework(Int_mover)

If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If

End Sub

Private Sub icursorabaixo_Click()
Dim i_Retorno As Integer


i_Retorno = iCursorMoverAbaixo_DSP_DarumaFramework()
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If

End Sub

Private Sub icursoracima_Click()
Dim i_Retorno As Integer


i_Retorno = iCursorMoverAcima_DSP_DarumaFramework()
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If
End Sub

Private Sub icursorligar_Click()
Dim Int_liga_desliga As Integer
Dim Str_liga_desliga As String
Dim i_Retorno As Integer

Str_liga_desliga = "0"

Str_liga_desliga = InputBox("Digite 1 para ligar e 0 para desligar", "DarumaFramework", 1)

Int_liga_desliga = CInt(Str_liga_desliga)

i_Retorno = iCursorLigar_DSP_DarumaFramework(Int_liga_desliga)

If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If


End Sub

Private Sub icursorposicionar_Click()
Dim Int_x As Integer
Dim Str_x As String
Dim Int_y As Integer
Dim Str_y As String
Dim i_Retorno As Integer



Str_x = InputBox("Entre com o valor para X:", "DarumaFramework")

Int_x = CInt(Str_x)

Str_y = InputBox("Entre com o valor para Y:", "DarumaFramework")

Int_y = CInt(Str_y)


i_Retorno = iCursorPosicionar_DSP_DarumaFramework(Int_x, Int_y)

If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If

End Sub

Private Sub iencerrarmsgpromo_Click()
Dim i_Retorno As Integer

i_Retorno = iEncerrarMsgPromo_DSP_DarumaFramework()
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If
End Sub

Private Sub ienviartexto_Click()
Dim i_Retorno As Integer

Dim Str_Texto As String
Str_Texto = InputBox("Digite o texto a ser enviado ao Display:", "DarumaFramework")

i_Retorno = iEnviarTexto_DSP_DarumaFramework(Str_Texto)
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If

End Sub

Private Sub iinicializarmsgpromo_Click()
Dim i_Retorno As Integer

i_Retorno = iIniciarMsgPromo_DSP_DarumaFramework()
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If
End Sub

Private Sub ilimpardsp_Click()
Dim Str_tipolinha As String
Dim i_Retorno As Integer

Str_tipolinha = InputBox("0 - para limpar as duas linhas 1 - para limpar a primeira linha 2 - para limpar a segunda linha", "DarumaFramework")

i_Retorno = iLimpar_DSP_DarumaFramework(Str_tipolinha)
If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If

End Sub

Private Sub iresetardsp_Click()
Dim i_Retorno As Integer

i_Retorno = iResetar_DSP_DarumaFramework()

If (i_Retorno = 1) Then
MsgBox ("Método executado com Sucesso!")
Else
MsgBox (" 0 - Erro de comunicação, não foi possível enviar o método")
End If
End Sub

Private Sub regalteravalor_Click()
Dim Str_Valor_Produto_Chave As String
Dim Str_Produto_Chave As String
      
    Str_Produto_Chave = InputBox("Entre com o Path e a chave:", "Daruma Framework", "DSP\Auditoria")
    Str_Valor_Produto_Chave = InputBox("Entre com o Valor:", "Daruma Framework", "1")
    
      If (Str_Produto_Chave = "") Or (Str_Valor_Produto_Chave = "") Then
        MsgBox "Cancelado pelo Usuário", vbInformation, "Daruma DLL Framework"
        Else
          iRetorno = regAlterarValor_Daruma(Str_Produto_Chave, Str_Valor_Produto_Chave)
          DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
          MsgBox (Str_Produto_Chave + "=" + Str_Valor_Produto_Chave)
      End If
End Sub

Private Sub regretorna_Click()
FR_DARUMAFRAMEWORK_regRetornaValorChave_DarumaFramework.Show (1)
End Sub
