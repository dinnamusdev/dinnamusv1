VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_iMFLer_ECF_Daruma 
   Caption         =   "Método iMFLer_ECF_Daruma"
   ClientHeight    =   2565
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5505
   LinkTopic       =   "FR_FISCAL_iMFLer_ECF_Daruma"
   ScaleHeight     =   2565
   ScaleWidth      =   5505
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Completa ou Simplificada"
      Height          =   855
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   5175
      Begin VB.OptionButton Opt_Completa 
         Caption         =   "Completa"
         Height          =   255
         Left            =   1080
         TabIndex        =   10
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton Opt_Simples 
         Caption         =   "Simplificada"
         Height          =   255
         Left            =   2520
         TabIndex        =   9
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Intervalo"
      Height          =   735
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5175
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   255
         Left            =   3360
         TabIndex        =   7
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40900
      End
      Begin MSComCtl2.DTPicker DT_Inicial 
         Height          =   255
         Left            =   1560
         TabIndex        =   6
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40900
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_iMFLer_ECF_Daruma.frx":0000
         Left            =   240
         List            =   "FR_FISCAL_iMFLer_ECF_Daruma.frx":000A
         TabIndex        =   5
         Text            =   "DATA"
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox TB_Inicial 
         Height          =   285
         Left            =   1560
         MaxLength       =   6
         TabIndex        =   4
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3360
         MaxLength       =   6
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3720
      TabIndex        =   1
      Top             =   2040
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Top             =   2040
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_iMFLer_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 Dim Str_Parametro_Inicial As String
 Dim Str_Parametro_Final As String
 Dim Str_IData As String
 Dim Str_FData As String
 Dim Str_RepIni As String
 Dim Str_RepFim As String
 
 
    If Opt_Completa.Value = True Then
        iRetorno = regAlterarValor_Daruma("ECF\LMFCompleta", "1")
    End If
    
    If Opt_Simples.Value = True Then
        iRetorno = regAlterarValor_Daruma("ECF\LMFCompleta", "0")
    End If
    
    
    If CBO_Intervalo.Text = "CRZ" Then
        Str_Parametro_Inicial = TB_Inicial.Text
        Str_Parametro_Final = TB_Final.Text
        iRetorno = iMFLer_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    Else
        Str_Parametro_Inicial = DT_Inicial.Value
        Str_RepIni = Format(Str_Parametro_Inicial, "dd/MM/yy")
        Str_IData = Replace(Str_RepIni, "/", "")
        Str_Parametro_Final = DT_Final.Value
        Str_RepFim = Format(Str_Parametro_Final, "dd/MM/yy")
        Str_FData = Replace(Str_RepFim, "/", "")
        iRetorno = iMFLer_ECF_Daruma(Str_IData, Str_FData)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    End If
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub
Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.Text = "CRZ" Then
    DT_Inicial.Visible = False
    DT_Inicial.Enabled = False
    DT_Final.Visible = False
    DT_Final.Enabled = False
    TB_Inicial.Enabled = True
    TB_Inicial.Visible = True
    TB_Final.Enabled = True
    TB_Final.Visible = True
Else
    DT_Inicial.Visible = True
    DT_Inicial.Enabled = True
    DT_Final.Visible = True
    DT_Final.Enabled = True
    TB_Inicial.Enabled = False
    TB_Inicial.Visible = False
    TB_Final.Enabled = False
    TB_Final.Visible = False
End If
End Sub

Private Sub DTFinal_CallbackKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer, ByVal CallbackField As String, CallbackDate As Date)

End Sub

