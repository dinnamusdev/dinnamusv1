VERSION 5.00
Begin VB.Form FR_FISCAL_MenuFiscal_LMFS 
   Caption         =   "Método iMFLerSerial_ECF_Daruma"
   ClientHeight    =   2760
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4740
   LinkTopic       =   "FR_FISCAL_MenuFiscal_LMFS"
   ScaleHeight     =   2760
   ScaleWidth      =   4740
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Leitura da Memoria Fiscal Completa -LMFS-"
      Height          =   1695
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4455
      Begin VB.TextBox TB_Parametro_Final 
         Height          =   285
         Left            =   2640
         TabIndex        =   6
         Text            =   "ddMMaaaa"
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox TB_Parametro_Inicial 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "dd/MM yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   5
         Text            =   "ddMMaaaa"
         Top             =   600
         Width           =   1215
      End
      Begin VB.OptionButton RB_Impressa 
         Caption         =   "Impressa"
         Height          =   375
         Left            =   600
         TabIndex        =   4
         Top             =   1080
         Width           =   975
      End
      Begin VB.OptionButton RB_Arquivo 
         Caption         =   "Arquivo"
         Height          =   375
         Left            =   2400
         TabIndex        =   3
         Top             =   1080
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   2640
         TabIndex        =   8
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.CommandButton BT_Gerar 
      Caption         =   "Gerar"
      Height          =   375
      Left            =   1560
      TabIndex        =   1
      Top             =   2280
      Width           =   1455
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   3120
      TabIndex        =   0
      Top             =   2280
      Width           =   1455
   End
End
Attribute VB_Name = "FR_FISCAL_MenuFiscal_LMFS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Gerar_Click()
Dim Str_Parametro_Inicial, Str_Parametro_Final As String

       iRetorno = regAlterarValor_Daruma("ECF\LMFCompleta", "0")

        If (RB_Arquivo.Value = True) Then

            Str_Parametro_Inicial = TB_Parametro_Inicial.Text
            Str_Parametro_Final = TB_Parametro_Final.Text

            iRetorno = iMFLerSerial_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

            End
        ElseIf (RB_Impressa.Value = True) Then

            Str_Parametro_Inicial = TB_Parametro_Inicial.Text
            Str_Parametro_Final = TB_Parametro_Final.Text

            iRetorno = iMFLer_ECF_Daruma(Str_Parametro_Inicial, Str_Parametro_Final)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
End Sub

