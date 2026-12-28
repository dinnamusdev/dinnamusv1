VERSION 5.00
Begin VB.Form FR_FISCAL_iCFCancelarItemParcial_ECF_Daruma 
   Caption         =   "Método iCFCancelarItemParcial_ECF_Daruma"
   ClientHeight    =   1680
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5490
   LinkTopic       =   "FR_FISCAL_iCFCancelarItemParcial_ECF_Daruma"
   ScaleHeight     =   1680
   ScaleWidth      =   5490
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_NumeroItem 
      Height          =   285
      Left            =   1800
      TabIndex        =   3
      Text            =   "001"
      Top             =   240
      Width           =   3495
   End
   Begin VB.TextBox TB_Qtde 
      Height          =   285
      Left            =   1800
      TabIndex        =   2
      Text            =   "1,000"
      Top             =   600
      Width           =   3495
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3840
      TabIndex        =   1
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton TB_Numero_Item 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Número Item:"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   240
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Acréscimo:"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   600
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iCFCancelarItemParcial_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub TB_Numero_Item_Click()
 Dim Str_Numero_Item As String
 Dim Str_Quantidade As String

        Str_Numero_Item = TB_NumeroItem.Text
        Str_Quantidade = TB_Qtde.Text

        iRetorno = iCFCancelarItemParcial_ECF_Daruma(Str_Numero_Item, Str_Quantidade)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub
