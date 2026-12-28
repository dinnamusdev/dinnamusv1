VERSION 5.00
Begin VB.Form FR_FISCAL_iCFLancarDescontoUltimoItem_ECF_Daruma 
   Caption         =   "Método iCFLancarDescontoUltimoItem_ECF_Daruma"
   ClientHeight    =   1590
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6195
   LinkTopic       =   "FR_FISCAL_iCFLancarDescontoUltimoItem_ECF_Daruma"
   ScaleHeight     =   1590
   ScaleWidth      =   6195
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   1080
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   4
      Top             =   1080
      Width           =   1455
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Text            =   "0,01"
      Top             =   480
      Width           =   3495
   End
   Begin VB.TextBox TB_TipoDescAcresc 
      Height          =   285
      Left            =   2040
      TabIndex        =   0
      Text            =   "D$"
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Desc/ Acrec. :"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   480
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Tipo Desc./Acresc.:"
      Height          =   255
      Left            =   480
      TabIndex        =   2
      Top             =   120
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iCFLancarDescontoUltimoItem_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_ValorDescAcresc As String
Dim Str_TipoDescAcresc As String

        Str_ValorDescAcresc = TB_ValorDescAcresc.Text
        Str_TipoDescAcresc = TB_TipoDescAcresc.Text
        
        iRetorno = iCFLancarDescontoUltimoItem_ECF_Daruma(Str_TipoDescAcresc, Str_ValorDescAcresc)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

