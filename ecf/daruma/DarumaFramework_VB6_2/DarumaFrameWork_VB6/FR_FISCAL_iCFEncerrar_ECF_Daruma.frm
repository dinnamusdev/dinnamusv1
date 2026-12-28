VERSION 5.00
Begin VB.Form FR_FISCAL_iCFEncerrar_ECF_Daruma 
   Caption         =   "Método iCFEncerrar_ECF_Daruma"
   ClientHeight    =   2190
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5250
   LinkTopic       =   "FR_FISCAL_iCFEncerrar_ECF_Daruma"
   ScaleHeight     =   2190
   ScaleWidth      =   5250
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CBO_Cupom 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCFEncerrar_ECF_Daruma.frx":0000
      Left            =   1920
      List            =   "FR_FISCAL_iCFEncerrar_ECF_Daruma.frx":0010
      TabIndex        =   5
      Text            =   "0 - Não Imprime Cupom Adicional"
      Top             =   120
      Width           =   3015
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3480
      TabIndex        =   2
      Top             =   1680
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   1920
      TabIndex        =   1
      Top             =   1680
      Width           =   1455
   End
   Begin VB.TextBox TB_Msg_Promocional 
      Height          =   1005
      Left            =   1920
      MultiLine       =   -1  'True
      TabIndex        =   0
      Text            =   "FR_FISCAL_iCFEncerrar_ECF_Daruma.frx":00A7
      Top             =   480
      Width           =   3015
   End
   Begin VB.Label Label1 
      Caption         =   "Cupom Adicional:"
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Mensagem Promocional:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   1815
   End
End
Attribute VB_Name = "FR_FISCAL_iCFEncerrar_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
Dim Str_CupomAdicional As String
Dim Str_Mensagem As String

        
        Str_Mensagem = TB_Msg_Promocional.Text
        
        If CBO_Cupom.Text = "0 - Não Imprime Cupom Adicional" Then
            Str_CupomAdicional = "0"
        End If
        
        If CBO_Cupom.Text = "1 - Imprime Cupom Adicional Simplificado" Then
            Str_CupomAdicional = "1"
        End If
        
        If CBO_Cupom.Text = "2 - Imprime Cupom Adicional Detalhado" Then
            Str_CupomAdicional = "2"
        End If
        
        If CBO_Cupom.Text = "3 - Imprime Cupom Adicional DLL" Then
            Str_CupomAdicional = "3"
        End If
        
        
        iRetorno = iCFEncerrar_ECF_Daruma(Str_CupomAdicional, Str_Mensagem)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub
