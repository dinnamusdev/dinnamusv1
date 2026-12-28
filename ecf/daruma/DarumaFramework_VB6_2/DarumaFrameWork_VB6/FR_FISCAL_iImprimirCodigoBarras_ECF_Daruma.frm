VERSION 5.00
Begin VB.Form FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma 
   Caption         =   "Método iImprimirCodigoBarras_ECF_Daruma"
   ClientHeight    =   4575
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   ScaleHeight     =   4575
   ScaleWidth      =   8400
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6720
      TabIndex        =   24
      Top             =   3600
      Width           =   1335
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   5160
      TabIndex        =   23
      Top             =   3600
      Width           =   1335
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   495
      Left            =   3600
      TabIndex        =   22
      Top             =   3600
      Width           =   1335
   End
   Begin VB.TextBox TB_Texto 
      Height          =   1455
      Left            =   3120
      TabIndex        =   20
      Text            =   "TEXTO LIVRE"
      Top             =   1920
      Width           =   4935
   End
   Begin VB.TextBox TB_String 
      Height          =   285
      Left            =   3120
      MaxLength       =   12
      TabIndex        =   18
      Text            =   "789000000001"
      Top             =   1080
      Width           =   4935
   End
   Begin VB.ComboBox CBO_Altura 
      Height          =   315
      ItemData        =   "FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma.frx":0000
      Left            =   7080
      List            =   "FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma.frx":01C6
      TabIndex        =   17
      Text            =   "50"
      Top             =   120
      Width           =   1095
   End
   Begin VB.ComboBox CBO_Largura 
      Height          =   315
      ItemData        =   "FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma.frx":0486
      Left            =   4440
      List            =   "FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma.frx":0496
      TabIndex        =   15
      Text            =   "2"
      Top             =   120
      Width           =   1095
   End
   Begin VB.CheckBox Chk_codigo 
      Caption         =   "Imprime Código vertical"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   4080
      Width           =   2775
   End
   Begin VB.CheckBox Chk_Texto 
      Caption         =   "Imprime Texto abaixo das barras"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   3600
      Width           =   3135
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo Código de Barras:"
      Height          =   3255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2775
      Begin VB.OptionButton Opt_code11 
         Caption         =   "Code11"
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   2760
         Width           =   2175
      End
      Begin VB.OptionButton Opt_msi 
         Caption         =   "MSI"
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   2520
         Width           =   2055
      End
      Begin VB.OptionButton Opt_codabar 
         Caption         =   "Codabar"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   2280
         Width           =   1815
      End
      Begin VB.OptionButton Opt_upc 
         Caption         =   "UPC A"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   2040
         Width           =   2055
      End
      Begin VB.OptionButton Opt_code93 
         Caption         =   "Code 93"
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   1800
         Width           =   1935
      End
      Begin VB.OptionButton Opt_code39 
         Caption         =   "Code 39"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   1560
         Width           =   2055
      End
      Begin VB.OptionButton Opt_code128 
         Caption         =   "Code 128"
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   1320
         Width           =   1815
      End
      Begin VB.OptionButton Opt_interleaved 
         Caption         =   "Interleaved 2 of 5"
         Height          =   255
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   1815
      End
      Begin VB.OptionButton Opt_standard25 
         Caption         =   "Standard 2 of 5"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   840
         Width           =   1695
      End
      Begin VB.OptionButton Opt_ean8 
         Caption         =   "EAN-8"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   1815
      End
      Begin VB.OptionButton Opt_ean13 
         Caption         =   "EAN-13"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Label Label4 
      Caption         =   "Texto Livre:"
      Height          =   255
      Left            =   3120
      TabIndex        =   21
      Top             =   1680
      Width           =   3495
   End
   Begin VB.Label Label3 
      Caption         =   "String do Código de Barras:"
      Height          =   255
      Left            =   3120
      TabIndex        =   19
      Top             =   840
      Width           =   3495
   End
   Begin VB.Label Label2 
      Caption         =   "Altura da Barra:"
      Height          =   255
      Left            =   5880
      TabIndex        =   16
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label1 
      Caption         =   "Largura da Barra:"
      Height          =   255
      Left            =   3120
      TabIndex        =   14
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "FR_FISCAL_iImprimirCodigoBarras_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Combo1_Change()

End Sub

Private Sub BT_Enviar_Click()
Dim Str_Tipo As String
Dim Str_Largura As String
Dim Str_Altura As String
Dim Str_Texto As String
Dim str_codigo As String
Dim Str_Orientacao As String
Dim Str_ImprTexto As String



    Str_Largura = CBO_Largura.Text
    Str_Altura = CBO_Altura.Text
    Str_Texto = TB_Texto.Text
    str_codigo = TB_String.Text
    
    'Orientação vertical/horizontal
    If Chk_codigo.Value = 1 Then
        Str_Orientacao = "V"
    Else
        Str_Orientacao = "H"
    End If
     
     
    'Impressão de textos abaixo/acima da barra
    If Chk_Texto.Value = 1 Then
        Str_ImprTexto = "1"
    Else
        Str_ImprTexto = "0"
    End If
       
    
    'Tipo do código de barras
    If Opt_ean13.Value = True Then
        Str_Tipo = "1"
    End If
    
    If Opt_ean8.Value = True Then
        Str_Tipo = "2"
    End If
    
    If Opt_standard25.Value = True Then
        Str_Tipo = "3"
    End If
    
    If Opt_interleaved.Value = True Then
        Str_Tipo = "4"
    End If
    
    If Opt_code128.Value = True Then
        Str_Tipo = "5"
    End If
    
    If Opt_code39.Value = True Then
        Str_Tipo = "6"
    End If
    
    If Opt_code93.Value = True Then
        Str_Tipo = "7"
    End If
    
    If Opt_upc.Value = True Then
        Str_Tipo = "8"
    End If
    
    If Opt_codabar.Value = True Then
        Str_Tipo = "9"
    End If
    
    If Opt_msi.Value = True Then
        Str_Tipo = "10"
    End If
    
    If Opt_code11.Value = True Then
        Str_Tipo = "11"
    End If
    
    
    iRetorno = iImprimirCodigoBarras_ECF_Daruma(Str_Tipo, Str_Largura, Str_Altura, Str_ImprTexto, str_codigo, Str_Orientacao, Str_Texto)
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    
    
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Limpar_Click()
TB_Texto.Text = ""

End Sub
