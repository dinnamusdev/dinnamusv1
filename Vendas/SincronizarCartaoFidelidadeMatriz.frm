VERSION 5.00
Begin VB.Form SincronizarCartaoFidelidadeMatriz 
   Caption         =   "Enviar/Receber base CARTÃO FIDELIDADE - Matriz"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7170
   LinkTopic       =   "Form2"
   ScaleHeight     =   6375
   ScaleWidth      =   7170
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H0000FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1155
      Left            =   120
      MultiLine       =   -1  'True
      TabIndex        =   6
      Text            =   "SincronizarCartaoFidelidadeMatriz.frx":0000
      Top             =   60
      Width           =   6825
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   330
      Left            =   5820
      TabIndex        =   4
      Top             =   5820
      Width           =   1110
   End
   Begin VB.Frame Frame1 
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3570
      Left            =   165
      TabIndex        =   0
      Top             =   2085
      Width           =   6780
      Begin VB.TextBox lblStatus 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2985
         Left            =   150
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   1
         Top             =   315
         Width           =   6465
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Funções"
      Height          =   855
      Left            =   150
      TabIndex        =   2
      Top             =   1215
      Width           =   6840
      Begin VB.CommandButton Command3 
         Caption         =   "&Receber"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4095
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   240
         Width           =   1830
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Enviar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   690
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   240
         Width           =   1830
      End
   End
End
Attribute VB_Name = "SincronizarCartaoFidelidadeMatriz"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Option1_Click()

End Sub

Private Sub Command1_Click()
On Error GoTo skdjskj

If MsgBox("Confirma o envio da base do CARTÃO FIDELIDADE ?", vbInformation + vbYesNo, Me.Caption) = vbNo Then Exit Sub

 
If EnviarBaseSincronismo_CartaoFidelidade(1) Then
   MsgBox "Envio realizado com sucesso !!!", vbInformation, Me.Caption
Else
   MsgBox "Falha no envio dos dados. " & cMensagemContateOSuporte, vbInformation, Me.Caption
End If


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
Function EnviarBaseSincronismo_CartaoFidelidade(nTipoEnvio As Integer) As Boolean
On Error GoTo skdjskj


Dim cDestino As String
Dim cNomeArquivo As String


If nTipoEnvio = 1 Then
   cDestino = BuscaDiretorioCPU(Me.hwnd)
   If Len(Trim(cDestino)) = 0 Then
     MsgBox "A opção de envio selecionada requer um caminho válido de armazenamento", vbInformation, Me.Caption
     Exit Function
   End If
   GerarArquivoSincronismo_CartaoFidelidade (cDestino)
    
   
Else
   'EnviarArquivoViaFTP cNomeArquivo
End If


EnviarBaseSincronismo_CartaoFidelidade = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function GerarArquivoSincronismo_CartaoFidelidade(cCaminho As String) As String
On Error GoTo kdjskdjs
Dim cConteudoArquivo As String
Dim cNomeArquivo As String
AbrirConexaoUniversal True

cConteudoArquivo = Recordset_Para_XML(cnConexaoUniversal.Execute("select * from clientes where LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"))

cNomeArquivo = "CARTAOFIDELIDADE" & Format(date, "ddmmyy") & Format(Time, "hhmmss") & ".DIN"

If Not GravaArquivoComConteudo(cCaminho & "\" & cNomeArquivo, cConteudoArquivo) Then Exit Function

FechaConexaoUniversal , True

GerarArquivoSincronismo_CartaoFidelidade = cNomeArquivo

Exit Function
kdjskdjs:
MsgBox Err.Description

End Function
Private Sub Command2_Click()
Unload Me
End Sub

Function ReceberClientes_Matriz(cCaminho As String, nLoja As Integer) As Boolean
On Error GoTo dkjskdjk
Dim bRetorno As Boolean
AbrirConexaoUniversal

bRetorno = ReceberClientes_Matriz_Acao(cCaminho, nLoja)

FechaConexaoUniversal bRetorno

ReceberClientes_Matriz = bRetorno

Exit Function
dkjskdjk:
MsgBox Err.Description

End Function
Function ReceberClientes_Matriz_Acao(cCaminho As String, nLoja As Integer) As Boolean
On Error GoTo dkjskdjk

Dim clListaArquivos As New Collection

Set clListaArquivos = ReceberClientes_Matriz_MontaListadeArquivos(cCaminho)

If clListaArquivos.Count = 0 Then
   MsgBox "Não foi(ram) encontrado(s) arquivo(s) do CARTÃO FIDELIDADE no caminho informado", vbInformation
   Exit Function
Else
   If Not ReceberClientes_Matriz_ProcessarArquivos(clListaArquivos, nLoja) Then Exit Function
End If



ReceberClientes_Matriz_Acao = True

Exit Function
dkjskdjk:
MsgBox Err.Description

End Function
Function ReceberClientes_Matriz_MontaListadeArquivos(cCaminho As String) As Collection
On Error GoTo dkjskdj
Dim clListaArquivo As New Collection

Dim cArquivo As String
cArquivo = Dir(cCaminho & "\Cliente*.din")
     
While Len(Trim(cArquivo)) > 0
     clListaArquivo.Add cCaminho & "\" & cArquivo
     cArquivo = Dir
Wend

Set ReceberClientes_Matriz_MontaListadeArquivos = clListaArquivo

Exit Function
dkjskdj:
MsgBox Err.Description

End Function

Private Sub Command3_Click()
On Error GoTo KDJSK
   Dim cDestino As String
   cDestino = BuscaDiretorioCPU(Me.hwnd)
   mensagem_status ""
   If ReceberClientes_Matriz(cDestino, Form1.lojaAtual.Recordset!Codigo) Then
      MsgBox "Arquivos recebidos com sucesso !!!!", vbInformation, Me.Caption
   Else
      MsgBox "Não foi possível receber os arquivos no caminho informado", vbInformation, Me.Caption
   End If
Exit Sub
KDJSK:
MsgBox Err.Description
End Sub
Function ReceberClientes_Matriz_ProcessarArquivos(clListaArquivos As Collection, nLoja As Integer) As Boolean
On Error GoTo dkjsdkjs
Dim rstOrigem As New ADODB.Recordset
Dim cStringSQL As String
Dim nTotalClienteRecebidos As Integer
For i = 1 To clListaArquivos.Count
    mensagem_status "Processando Arquivo : " & clListaArquivos(i) & vbCrLf
    Set rstOrigem = XML_Para_Recordset(LerArquivo(clListaArquivos(i)))
    With rstOrigem
         If .RecordCount > 0 Then
             .MoveFirst
             While Not .EOF
                        
                       If Not IsNull(!CartaoFidelidade) Then
                           mensagem_status "Recebendo Cliente " & !CartaoFidelidade & " -" & IIf(IsNull(!nome), "", !nome)
                           If cnConexaoUniversal.Execute("select 1 from clientes where CARTAOFIDELIDADE='" & !CartaoFidelidade & "' and loja=" & nLoja).RecordCount > 0 Then
                              cStringSQL = MontaStringUpdate2(rstOrigem, "Clientes", cnConexaoUniversal, "CartaoFidelidade", !CartaoFidelidade)
                              cnConexaoUniversal.Execute cStringSQL
                           Else
                              cStringSQL = MontaStringInsert2(rstOrigem, "Clientes", nLoja, cnConexaoUniversal)
                              cnConexaoUniversal.Execute cStringSQL
                              cnConexaoUniversal.Execute "update clientes set codigo=idunico where CartaoFidelidade='" & !CartaoFidelidade & "'"
                           End If
                           mensagem_status " - OK" & vbCrLf
                           
                           nTotalClienteRecebidos = nTotalClienteRecebidos + 1
                       End If
                       
                       .MoveNext
             Wend
         End If
    End With
    mensagem_status vbCrLf
Next
mensagem_status "=====================================" & vbCrLf
mensagem_status "Foi(ram) Recebido(s) :" & nTotalClienteRecebidos & " Cliente(s)" & vbCrLf
mensagem_status "=====================================" & vbCrLf

ReceberClientes_Matriz_ProcessarArquivos = True



Exit Function
dkjsdkjs:
MsgBox Err.Description
Resume Next

End Function

Sub mensagem_status(cMensagem)
    If cMensagem = "" Then
       lblStatus = ""
    Else
       lblStatus = lblStatus & cMensagem
    End If
    lblStatus.SetFocus
    SendKeys "^{end}"
End Sub

