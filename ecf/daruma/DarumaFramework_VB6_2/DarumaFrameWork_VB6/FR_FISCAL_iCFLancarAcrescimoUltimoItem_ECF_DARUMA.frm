VERSION 5.00
Begin VB.Form FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA 
   Caption         =   "Método iCFLancarAcrescimoUltimoItem_ECF_Daruma"
   ClientHeight    =   1695
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6270
   LinkTopic       =   "FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA"
   ScaleHeight     =   1695
   ScaleWidth      =   6270
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   3000
      TabIndex        =   5
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   4
      Top             =   1200
      Width           =   1455
   End
   Begin VB.TextBox TB_ValorDescAcresc 
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Text            =   "0,01"
      Top             =   600
      Width           =   2895
   End
   Begin VB.TextBox TB_TipoDescAcresc 
      Height          =   285
      Left            =   2040
      TabIndex        =   0
      Text            =   "D$"
      Top             =   240
      Width           =   2895
   End
   Begin VB.Label Label3 
      Caption         =   "Valor Desc/ Acrec. :"
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Tipo Desc./Acresc.:"
      Height          =   255
      Left            =   480
      TabIndex        =   2
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iCFLancarAcrescimoUltimoItem_ECF_DARUMA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_ValorDescAcresc, Str_TipoDescAcresc As String

        Str_ValorDescAcresc = TB_ValorDescAcresc.Text
        Str_TipoDescAcresc = TB_TipoDescAcresc.Text

        iRetorno = iCFLancarAcrescimoUltimoItem_ECF_Daruma(Str_TipoDescAcresc, Str_ValorDescAcresc)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

