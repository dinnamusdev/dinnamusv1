VERSION 5.00
Begin VB.Form FR_FISCAL_iCFBPAbrir_ECF_Daruma 
   Caption         =   "Método iCFBPAbrir_ECF_Daruma"
   ClientHeight    =   4620
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5970
   LinkTopic       =   "FR_FISCAL_iCFBPAbrir_ECF_Daruma"
   ScaleHeight     =   4620
   ScaleWidth      =   5970
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4320
      TabIndex        =   29
      Top             =   4080
      Width           =   1455
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   2640
      TabIndex        =   28
      Top             =   4080
      Width           =   1455
   End
   Begin VB.TextBox TB_EnderecoPassageiro 
      Height          =   285
      Left            =   1800
      TabIndex        =   26
      Text            =   "AV Filipinas 590"
      Top             =   3600
      Width           =   3975
   End
   Begin VB.TextBox TB_NomePassageiro 
      Height          =   285
      Left            =   1800
      TabIndex        =   24
      Text            =   "João Batista"
      Top             =   3240
      Width           =   3975
   End
   Begin VB.TextBox TB_RGPassageiro 
      Height          =   285
      Left            =   1800
      TabIndex        =   22
      Text            =   "72009528"
      Top             =   2880
      Width           =   3975
   End
   Begin VB.TextBox TB_DataHora_Embarque 
      Height          =   285
      Left            =   1800
      TabIndex        =   20
      Text            =   "25112005190000"
      Top             =   2520
      Width           =   3975
   End
   Begin VB.ComboBox CBO_Categoria 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCFBPAbrir_ECF_Daruma.frx":0000
      Left            =   4080
      List            =   "FR_FISCAL_iCFBPAbrir_ECF_Daruma.frx":000D
      TabIndex        =   18
      Text            =   "1 = Interestadual"
      Top             =   2160
      Width           =   1695
   End
   Begin VB.ComboBox CBO_Modalidade 
      Height          =   315
      ItemData        =   "FR_FISCAL_iCFBPAbrir_ECF_Daruma.frx":004A
      Left            =   1200
      List            =   "FR_FISCAL_iCFBPAbrir_ECF_Daruma.frx":0057
      TabIndex        =   16
      Text            =   "1 = Rodoviário"
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox TB_Poltrona 
      Height          =   285
      Left            =   4080
      TabIndex        =   14
      Text            =   "13C"
      Top             =   1800
      Width           =   1695
   End
   Begin VB.TextBox TB_Plataforma 
      Height          =   285
      Left            =   1200
      TabIndex        =   12
      Text            =   "PT14"
      Top             =   1800
      Width           =   1935
   End
   Begin VB.TextBox TB_Prestadora 
      Height          =   285
      Left            =   1200
      TabIndex        =   10
      Text            =   "Itapemirim"
      Top             =   1440
      Width           =   4455
   End
   Begin VB.TextBox TB_Percurso 
      Height          =   285
      Left            =   1200
      TabIndex        =   8
      Text            =   "740KM"
      Top             =   1080
      Width           =   4455
   End
   Begin VB.TextBox TB_Destino_UF 
      Height          =   285
      Left            =   3840
      TabIndex        =   6
      Text            =   "PR"
      Top             =   720
      Width           =   1815
   End
   Begin VB.TextBox TB_Destino 
      Height          =   285
      Left            =   1200
      TabIndex        =   4
      Text            =   "Foz do Iguaçu"
      Top             =   720
      Width           =   1935
   End
   Begin VB.TextBox TB_Origem_UF 
      Height          =   285
      Left            =   3840
      TabIndex        =   2
      Text            =   "SP"
      Top             =   360
      Width           =   1815
   End
   Begin VB.TextBox TB_Origem 
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Text            =   "Taubaté"
      Top             =   360
      Width           =   1815
   End
   Begin VB.Label Label14 
      Caption         =   "Endereço Passageiro"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   3600
      Width           =   2535
   End
   Begin VB.Label Label13 
      Caption         =   "Nome Passageiro"
      Height          =   255
      Left            =   360
      TabIndex        =   25
      Top             =   3240
      Width           =   2295
   End
   Begin VB.Label Label12 
      Caption         =   "RG Passageiro"
      Height          =   255
      Left            =   600
      TabIndex        =   23
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Data/Hora Embarque"
      Height          =   255
      Left            =   120
      TabIndex        =   21
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Label Label10 
      Caption         =   "Categoria"
      Height          =   255
      Left            =   3240
      TabIndex        =   19
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label Label9 
      Caption         =   "Modalidade"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label Label8 
      Caption         =   "Poltrona"
      Height          =   255
      Left            =   3360
      TabIndex        =   15
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Plataforma"
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label6 
      Caption         =   "Prestadora"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Percurso"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label4 
      Caption         =   "UF"
      Height          =   255
      Left            =   3480
      TabIndex        =   7
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "Destino"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "UF"
      Height          =   255
      Left            =   3480
      TabIndex        =   3
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Origem"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "FR_FISCAL_iCFBPAbrir_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim Str_Origem As String
Dim Str_Destino As String
Dim Str_Destino_UF As String
Dim Str_Percurso As String
Dim Str_Prestadora As String
Dim Str_Plataforma As String
Dim Str_Poltrona As String
Dim Str_Modalidade As String
Dim Str_Categoria As String
Dim Str_DataHora_Embarque As String
Dim Str_RGPassageiro As String
Dim Str_NomePassageiro As String
Dim Str_EnderecoPassageiro As String

        Str_Origem = TB_Origem.Text
        Str_Destino = TB_Destino.Text
        Str_Destino_UF = TB_Destino_UF.Text
        Str_Percurso = TB_Percurso.Text
        Str_Prestadora = TB_Prestadora.Text
        Str_Plataforma = TB_Plataforma.Text
        Str_Poltrona = TB_Poltrona.Text
        Str_Modalidade = CStr(CBO_Modalidade.ListIndex + 2)
        Str_Categoria = CStr(CBO_Categoria.ListIndex + 2)
        Str_DataHora_Embarque = TB_DataHora_Embarque.Text
        Str_RGPassageiro = TB_RGPassageiro.Text
        Str_NomePassageiro = TB_NomePassageiro.Text
        Str_EnderecoPassageiro = TB_EnderecoPassageiro.Text

        iRetorno = iCFBPAbrir_ECF_Daruma(Str_Origem, Str_Destino, Str_Destino_UF, Str_Percurso, Str_Prestadora, Str_Plataforma, Str_Poltrona, Str_Modalidade, Str_Categoria, Str_DataHora_Embarque, Str_RGPassageiro, Str_NomePassageiro, Str_EnderecoPassageiro)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub CBO_TipoAcrescDesc_Change()

End Sub

Private Sub Combo1_Change()

End Sub

Private Sub Text8_Change()

End Sub

