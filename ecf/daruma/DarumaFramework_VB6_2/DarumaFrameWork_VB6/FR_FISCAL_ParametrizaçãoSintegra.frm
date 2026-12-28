VERSION 5.00
Begin VB.Form FR_FISCAL_ParametrizacaoSintegra 
   Caption         =   "ParametrizaçãoSintegra"
   ClientHeight    =   4545
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8175
   LinkTopic       =   "Form1"
   ScaleHeight     =   4545
   ScaleWidth      =   8175
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   6480
      TabIndex        =   29
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton BT_Parametrizar 
      Caption         =   "Parametrizar"
      Height          =   495
      Left            =   4920
      TabIndex        =   28
      Top             =   3720
      Width           =   1215
   End
   Begin VB.TextBox TB_Natureza 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2040
      TabIndex        =   27
      Text            =   "Totalidade das operações do informante."
      Top             =   3120
      Width           =   5655
   End
   Begin VB.TextBox TB_Convenio 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2040
      TabIndex        =   26
      Text            =   "Convenio ICMS 76/03 e 20/04."
      Top             =   2760
      Width           =   5655
   End
   Begin VB.TextBox TB_Finalidade 
      Enabled         =   0   'False
      Height          =   285
      Left            =   2040
      TabIndex        =   25
      Text            =   "Normal."
      Top             =   2400
      Width           =   5655
   End
   Begin VB.ComboBox CBO_Natureza 
      Height          =   315
      ItemData        =   "FR_FISCAL_ParametrizaçãoSintegra.frx":0000
      Left            =   1320
      List            =   "FR_FISCAL_ParametrizaçãoSintegra.frx":000D
      TabIndex        =   21
      Text            =   "3"
      Top             =   3120
      Width           =   615
   End
   Begin VB.ComboBox CBO_Convenio 
      Height          =   315
      ItemData        =   "FR_FISCAL_ParametrizaçãoSintegra.frx":001A
      Left            =   1320
      List            =   "FR_FISCAL_ParametrizaçãoSintegra.frx":0027
      TabIndex        =   20
      Text            =   "3"
      Top             =   2760
      Width           =   615
   End
   Begin VB.ComboBox CBO_Finalidade 
      Height          =   315
      ItemData        =   "FR_FISCAL_ParametrizaçãoSintegra.frx":0034
      Left            =   1320
      List            =   "FR_FISCAL_ParametrizaçãoSintegra.frx":0047
      TabIndex        =   19
      Text            =   "1"
      Top             =   2400
      Width           =   615
   End
   Begin VB.TextBox TB_Nome 
      Height          =   285
      Left            =   4440
      TabIndex        =   15
      Text            =   "João"
      Top             =   1800
      Width           =   3255
   End
   Begin VB.TextBox TB_Fax 
      Height          =   285
      Left            =   2400
      TabIndex        =   14
      Text            =   "(xx41)3361-6945"
      Top             =   1800
      Width           =   1935
   End
   Begin VB.TextBox TB_Telefone 
      Height          =   285
      Left            =   360
      TabIndex        =   13
      Text            =   "(XX41)3361-6005"
      Top             =   1800
      Width           =   1935
   End
   Begin VB.ComboBox CBO_Estado 
      Height          =   315
      ItemData        =   "FR_FISCAL_ParametrizaçãoSintegra.frx":005A
      Left            =   7080
      List            =   "FR_FISCAL_ParametrizaçãoSintegra.frx":00AF
      TabIndex        =   12
      Text            =   "SP"
      Top             =   1080
      Width           =   735
   End
   Begin VB.TextBox TB_Municipio 
      Height          =   285
      Left            =   4440
      TabIndex        =   9
      Text            =   "São Paulo"
      Top             =   1080
      Width           =   2535
   End
   Begin VB.TextBox TB_CEP 
      Height          =   285
      Left            =   3120
      TabIndex        =   8
      Text            =   "80215-090"
      Top             =   1080
      Width           =   1215
   End
   Begin VB.TextBox TB_Complemento 
      Height          =   285
      Left            =   4440
      TabIndex        =   5
      Text            =   "4º andar - Sala. 406  "
      Top             =   360
      Width           =   3255
   End
   Begin VB.TextBox TB_Numero 
      Height          =   285
      Left            =   3120
      TabIndex        =   4
      Text            =   "2911"
      Top             =   360
      Width           =   1215
   End
   Begin VB.TextBox TB_Bairro 
      Height          =   285
      Left            =   360
      TabIndex        =   1
      Text            =   "Jardim Botânico"
      Top             =   1080
      Width           =   2655
   End
   Begin VB.TextBox TB_Endereco 
      Height          =   285
      Left            =   360
      TabIndex        =   0
      Text            =   "Avenida Shishima Hifumi"
      Top             =   360
      Width           =   2655
   End
   Begin VB.Label Label12 
      Caption         =   "Natureza:"
      Height          =   255
      Left            =   360
      TabIndex        =   24
      Top             =   3120
      Width           =   855
   End
   Begin VB.Label Label11 
      Caption         =   "Convenio:"
      Height          =   255
      Left            =   360
      TabIndex        =   23
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label Label10 
      Caption         =   "Finalidade:"
      Height          =   255
      Left            =   360
      TabIndex        =   22
      Top             =   2400
      Width           =   855
   End
   Begin VB.Label Label9 
      Caption         =   "Nome do Contato:"
      Height          =   255
      Left            =   4440
      TabIndex        =   18
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label Label8 
      Caption         =   "Fax:"
      Height          =   255
      Left            =   2400
      TabIndex        =   17
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label7 
      Caption         =   "Telefone:"
      Height          =   255
      Left            =   360
      TabIndex        =   16
      Top             =   1560
      Width           =   1455
   End
   Begin VB.Label Label6 
      Caption         =   "Município:"
      Height          =   255
      Left            =   4440
      TabIndex        =   11
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label5 
      Caption         =   "CEP:"
      Height          =   255
      Left            =   3120
      TabIndex        =   10
      Top             =   840
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "Complemento:"
      Height          =   255
      Left            =   4560
      TabIndex        =   7
      Top             =   120
      Width           =   2175
   End
   Begin VB.Label Label3 
      Caption         =   "Número:"
      Height          =   255
      Left            =   3120
      TabIndex        =   6
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Bairro:"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   840
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Endereço:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   120
      Width           =   1695
   End
End
Attribute VB_Name = "FR_FISCAL_ParametrizacaoSintegra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Parametrizar_Click()
Dim Str_Endereco As String
Dim Str_Numero As String
Dim Str_Complemento As String
Dim Str_Bairro As String
Dim Str_CEP As String
Dim Str_Municipio As String
Dim Str_Estado As String
Dim Str_Telefone As String
Dim Str_Fax As String
Dim Str_Nome As String
Dim Str_Finalidade As String
Dim Str_Convenio As String
Dim Str_Natureza As String
        
            Str_Endereco = TB_Endereco.Text
            Str_Numero = TB_Numero.Text
            Str_Complemento = TB_Complemento.Text
            Str_Bairro = TB_Bairro.Text
            Str_CEP = TB_CEP.Text
            Str_Municipio = TB_Municipio.Text
            Str_Estado = CBO_Estado.Text
            Str_Telefone = TB_Telefone.Text
            Str_Fax = TB_Fax.Text
            Str_Nome = TB_Nome.Text
            Str_Finalidade = CBO_Finalidade.Text
            Str_Convenio = CBO_Convenio.Text
            Str_Natureza = CBO_Natureza.Text
            
            
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Logradouro", Str_Endereco)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Numero", Str_Numero)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Complemento", Str_Complemento)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Bairro", Str_Bairro)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\CEP", Str_CEP)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Municipio", Str_Municipio)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\UF", Str_Estado)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Contato_Telefone", Str_Telefone)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Fax", Str_Fax)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Contato_Nome", Str_Nome)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Cod_Finalidade", Str_Finalidade)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Cod_Convenio", Str_Convenio)
            iRetorno = regAlterarValor_Daruma("ECF\SINTEGRA\Cod_Natureza", Str_Natureza)
            
            If iRetorno = 1 Then
                MsgBox ("  Parametrizado com sucesso")
            End If
           
End Sub

Private Sub CBO_Convenio_Click()
    If (CBO_Convenio.Text = 1) Then
        TB_Convenio.Text = "Convenio ICMS 31/99."
    End If
    
    If (CBO_Convenio.Text = 2) Then
        TB_Convenio.Text = "Convenio ICMS 69/02 e 142/02."
    End If
    
    If (CBO_Convenio.Text = 3) Then
        TB_Convenio.Text = "Convenio ICMS 76/03 e 20/04."
    End If
    
End Sub

Private Sub CBO_Finalidade_Click()
    If (CBO_Finalidade.Text = 1) Then
        TB_Finalidade.Text = "Normal"
    End If
    
    If (CBO_Finalidade.Text = 2) Then
        TB_Finalidade.Text = "Retificação total de arquivo."
    End If
    
    If (CBO_Finalidade.Text = 3) Then
        TB_Finalidade.Text = "Retificação aditiva de arquivo."
    End If
    
    If (CBO_Finalidade.Text = 4) Then
        TB_Finalidade.Text = "Retificação corretiva."
    End If
    
    If (CBO_Finalidade.Text = 5) Then
        TB_Finalidade.Text = "Desfazimento: arquivo de informação referente a operações/prestações não efetivadas."
    End If
End Sub

Private Sub CBO_Natureza_Click()
    If (CBO_Natureza.Text = 1) Then
        TB_Natureza.Text = "Interestaduais somente com substituição tributária."
    End If
    
    If (CBO_Natureza.Text = 2) Then
        TB_Natureza.Text = "Interestaduais com ou sem substituição tributária."
    End If
    
    If (CBO_Natureza.Text = 3) Then
        TB_Natureza.Text = "Totalidade das operações do informante."
    End If
End Sub
