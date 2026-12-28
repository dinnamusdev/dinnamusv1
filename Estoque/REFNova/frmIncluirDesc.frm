VERSION 5.00
Begin VB.Form frmIncluirDesc 
   Caption         =   "Incluir Descrição"
   ClientHeight    =   900
   ClientLeft      =   3885
   ClientTop       =   3705
   ClientWidth     =   2910
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   900
   ScaleWidth      =   2910
   Begin VB.CommandButton btnCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1680
      TabIndex        =   3
      Top             =   480
      Width           =   1095
   End
   Begin VB.CommandButton btnGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   480
      Width           =   855
   End
   Begin VB.TextBox txtDescricao 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1080
      TabIndex        =   1
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Descrição:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   855
   End
End
Attribute VB_Name = "frmIncluirDesc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoDescricao As Integer  ' 0 - incluir <> - editar

Private Sub btnCancelar_Click()
    Unload Me
End Sub

Private Sub btnGravar_Click()
On Error GoTo TratamentoDeErro
    'TESTE QUAL A AÇÃO HA SER REALIZADA (0 - incluir <> - editar)
    If nCodigoDescricao = 0 Then
        'INSERE O CONTEUDO DO CAMPO txtDescricao NO CAMPO DESCRIÇÃO DA TABELA itensgradeproduto_busca_extra_descricao
        If frmDescricao.DDaoDinnamus.ExecutaSQL("insert into itensgradeproduto_busca_extra_descricao (Descricao) values ('" & txtDescricao & "')") Then
           'CHAMA A FUNÇÃO btnLocalizar_Click QUE ESTA LOCALICADA NO FORMULARIO frmDescricao PARA ATUALIZAR O GRIDE
           frmDescricao.btnLocalizar_Click
           MsgBox "Registro inserido com sucesso !! "
        Else
           MsgBox "Nao foi possivel incluir o registro !!!"
        End If
    Else
        'MODIFICA O CONTEUDO DO CAMPO DESCRICAO NA TABELA itensgradeproduto_busca_extra_descricao
        If frmDescricao.DDaoDinnamus.ExecutaSQL("UPDATE itensgradeproduto_busca_extra_descricao SET Descricao='" & txtDescricao & "' WHERE CodigoDescBuscaExtra=" & nCodigoDescricao) Then
           'CHAMA A FUNÇÃO btnLocalizar_Click QUE ESTA LOCALICADA NO FORMULARIO frmDescricao PARA ATUALIZAR O GRIDE
           frmDescricao.btnLocalizar_Click
           MsgBox "Registro ALTERADO com sucesso !! "
        Else
           MsgBox "Nao foi possivel ALTERAR o registro !!!"
        End If
    End If
    txtDescricao = ""
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo TratamentoDeErro
        'TESTE SE O CONTEUDO DO CAMPO NCODIGODESCRICAO
        If nCodigoDescricao <> 0 Then
           'TROCA O CAPTION DO FORMULARIO
           Me.Caption = "Editar descrição"
           'CRIA UMA VARIAVEL DO TIPO RECORDSET
           Dim rstTmp As New ADODB.Recordset
           
           Set rstTmp = frmDescricao.DDaoDinnamus.GerarResultSet("select * from itensgradeproduto_busca_extra_descricao where CodigoDescBuscaExtra=" & nCodigoDescricao)
           'FUNÇÃO USADA PARA NÃO FICAR COLOCANDO A VARIAVEL NA FRENTE DO COMANDO
           With rstTmp
                'ATRIBUI A VARIA VEL DESCRICAO AO CAMPO TXT DESCRICAO
                txtDescricao = !descricao
           End With
           'LINPA RESUTSET TEMPORARIO
           Set rstTmp = Nothing
        Else
           'TROCA O CAPTION DO FORMULARIO
           Me.Caption = "Incluir descrição"
        End If
Exit Sub
TratamentoDeErro:
MsgBox Err.Description
End Sub
