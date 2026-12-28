VERSION 5.00
Begin VB.Form FR_FISCAL_MetodosPAF 
   Caption         =   "CupomFiscalCompleto"
   ClientHeight    =   2520
   ClientLeft      =   9180
   ClientTop       =   6450
   ClientWidth     =   8115
   LinkTopic       =   "Form1"
   ScaleHeight     =   2520
   ScaleWidth      =   8115
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_retorno 
      Height          =   1095
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   7695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   6960
      TabIndex        =   0
      Top             =   1920
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Retorno:"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   1095
   End
   Begin VB.Menu epafcadastrar 
      Caption         =   "Cadastrar"
      Begin VB.Menu Metodo_ePAFCadastrar_ECF_Daruma 
         Caption         =   "Método ePAFCadastrar_ECF_Daruma"
      End
   End
   Begin VB.Menu Ler_Registros 
      Caption         =   "Ler Registros"
      Begin VB.Menu MetodorLerArqRegistroPAF_ECF_Daruma 
         Caption         =   "Método rLerArqRegistroPAF_ECF_Daruma"
      End
   End
   Begin VB.Menu modo_PAF 
      Caption         =   "Modo PAF"
      Begin VB.Menu Metodo_confModoPAF_ECF_Daruma 
         Caption         =   "Método confModoPAF_ECF_Daruma"
      End
   End
   Begin VB.Menu atualiza_gt 
      Caption         =   "Atualizar GT"
      Begin VB.Menu Metodo_ePAFAtualizarGT_ECF_Daruma 
         Caption         =   "Método ePAFAtualizarGT_ECF_Daruma"
      End
   End
   Begin VB.Menu validar_dados 
      Caption         =   "Validar Dados"
      Begin VB.Menu Metodo_ePAFValidarDados_ECF_Daruma 
         Caption         =   "Método ePAFValidarDados_ECF_Daruma"
      End
   End
End
Attribute VB_Name = "FR_FISCAL_MetodosPAF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Metodo_confModoPAF_ECF_Daruma_Click()
Dim Str_Ativo As String
Dim Str_Chave As String
Dim Str_Caminho As String
    
    Str_Ativo = InputBox("Ativar Modo PAF:", "Método confModoPAF_ECF_Daruma", "1")
    Str_Chave = InputBox("Chave para o Modo PAF:", "Método confModoPAF_ECF_Daruma", "123")
    Str_Caminho = InputBox("Caminho do Arquivo:", "Método confModoPAF_ECF_Daruma", "C:\PAF.txt")
    
    If (Str_Ativo = "") Or (Str_Chave = "") Or (Str_Caminho = "") Then
        MsgBox ("Cancelado pelo usuario.")
        Stop
    Else
        iRetorno = confModoPAF_ECF_Daruma(Str_Ativo, Str_Chave, Str_Caminho)
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    End If
End Sub

Private Sub Metodo_ePAFAtualizarGT_ECF_Daruma_Click()
Dim Str_Arquivo As String
Dim Str_Chave As String
Dim Str_Caminho As String
Dim Str_Numserie, Str_GT As String
Dim iRetorno As Integer

Str_Numserie = Space(21)

Str_GT = Space(18)




    
    Str_Arquivo = InputBox("Patch do arquivo PAF e ser cadastrado:", "Método confModoPAF_ECF_Daruma", "c:\PAF.txt")
    Str_Chave = InputBox("Chave para o Modo PAF:", "Método confModoPAF_ECF_Daruma", "123")
    Str_GT = InputBox("Digite o novo GT do Arquivo Criptografado:", "Método confModoPAF_ECF_Daruma", "000000000000214573")
    
    iRetorno = rRetornarInformacao_ECF_Daruma("78", Str_Numserie)
    
    If (iRetorno <> 1 And iRetorno <> -12) Then
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    Else
    
       
    
            If (Str_Arquivo = "") Or (Str_Chave = "") Then
                MsgBox ("Cancelado pelo usuario.")
                Stop
            Else
                iRetorno = ePAFAtualizarGT_ECF_Daruma(Str_Arquivo, Str_Chave, Str_Numserie, Str_GT)
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
            End If
       
    End If
End Sub

Private Sub Metodo_ePAFCadastrar_ECF_Daruma_Click()
Dim Str_Arquivo As String
Dim Str_Chave As String
Dim Str_Caminho As String
Dim Str_Numserie, Str_GT As String
Dim iRetorno As Integer

Str_Numserie = Space(21)

Str_GT = Space(18)




    
    Str_Arquivo = InputBox("Patch do arquivo PAF e ser cadastrado:", "Método confModoPAF_ECF_Daruma", "c:\PAF.txt")
    Str_Chave = InputBox("Chave para o Modo PAF:", "Método confModoPAF_ECF_Daruma", "123")
    
    iRetorno = rRetornarInformacao_ECF_Daruma("78", Str_Numserie)
    
    If (iRetorno <> 1 And iRetorno <> -12) Then
    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
    Else
    
        iRetorno = rRetornarInformacao_ECF_Daruma("1", Str_GT)
        If (iRetorno <> 1 And iRetorno <> -12) Then
        DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
        
    
            If (Str_Arquivo = "") Or (Str_Chave = "") Then
                MsgBox ("Cancelado pelo usuario.")
                Stop
            Else
                iRetorno = ePAFCadastrar_ECF_Daruma(Str_Arquivo, Str_Chave, Str_Numserie, Str_GT)
                DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
            End If
        End If
    End If
End Sub

Private Sub Metodo_ePAFValidarDados_ECF_Daruma_Click()
Dim Str_Nomeaquivo, Str_Numserie, Str_GT, Str_Chave As String

Str_Nomearquivo = InputBox("DarumaFramework", "Digite o caminho e nome do arquivo onde os dados então gravados:", "c:\PAF.txt")
Str_Numserie = InputBox("DarumaFramework", "Número de série da impressora fiscal", "DR0000000000000")
Str_GT = InputBox("DarumaFramework", "GT atual da impressora fiscal", 741239)
Str_Chave = "1234"

iRetorno = ePAFValidarDados_ECF_Daruma(Str_Nomearquivo, Str_Chave, Str_Numserie, Str_GT)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

Private Sub MetodorLerArqRegistroPAF_ECF_Daruma_Click()
Dim Str_Chave As String
Dim Str_Caminho As String
Dim Str_Return As String
Dim iRetorno As Integer

Str_Return = Space(40)




    
    Str_Caminho = InputBox("Patch do arquivo PAF onde as informações estão salvas:", "Método confModoPAF_ECF_Daruma", "c:\PAF.txt")
    Str_Chave = InputBox("Texto utilizado para descriptografar o Arquivo:", "Método confModoPAF_ECF_Daruma", "123")
    
    
            If (Str_Caminho = "") Or (Str_Chave = "") Then
                MsgBox ("Cancelado pelo usuario.")
                Stop
                 Else
                    iRetorno = rLerArqRegistroPAF_ECF_Daruma(Str_Caminho, Str_Chave, Str_Return)
                    DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
                    
                    txt_retorno.Text = Str_Return
                    
            End If
     
End Sub
