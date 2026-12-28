VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmGerarBaseFilial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerar Base Filial - Inicial"
   ClientHeight    =   5775
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6105
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   6105
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Filial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   105
      TabIndex        =   3
      Top             =   165
      Width           =   5910
      Begin VB.CommandButton cmdGerarArquivo 
         Caption         =   "&Gerar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4860
         TabIndex        =   5
         Top             =   210
         Width           =   915
      End
      Begin MSDataListLib.DataCombo dcFilial 
         Height          =   315
         Left            =   195
         TabIndex        =   4
         Top             =   225
         Width           =   4620
         _ExtentX        =   8149
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   "DataCombo1"
      End
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "F&echar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4500
      TabIndex        =   1
      Top             =   5085
      Width           =   1545
   End
   Begin VB.Frame Frame1 
      Caption         =   "Log "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3945
      Left            =   60
      TabIndex        =   0
      Top             =   1080
      Width           =   6000
      Begin VB.TextBox txtLog 
         Height          =   3645
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   210
         Width           =   5760
      End
   End
End
Attribute VB_Name = "frmGerarBaseFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoFilial As Integer
Public nCodigoLoja As Integer
Public dDaoMulti As New DAO_DinnamuS.conexao

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGerarArquivo_Click()
On Error GoTo sdjsjdk
Dim cLocal As String

nCodigoFilial = dcFilial.BoundText
                                
cLocal = BuscaDiretorioCPU(Me.hWnd, "Informe o local para gravação da base filial")

If Len(Trim(cLocal)) > 0 Then
    txtLog = ""
    If GerarBaseInicialFilial(cLocal, nCodigoFilial, nCodigoLoja) Then
        MensagemAoUsuario "Arquivo Gerado com sucesso"
    Else
        MensagemAoUsuario "Falha na geração do Arquivo"
    End If
End If


Exit Sub
sdjsjdk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdkjskj

If Not InicializarUI(nCodigoLoja) Then
  Exit Sub
End If

MultiLoja_setCnx dDaoMulti

If nCodigoFilial > 0 Then
   dcFilial.BoundText = nCodigoFilial
   cmdGerarArquivo_Click
End If

Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub

Private Sub Form_Load()
On Error GoTo sdkjskj

'dDaoMulti.AbrirConexaoUniversal True

Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub


Function GerarBaseInicialFilial(cLocal As String, nCodigoFilialBase As Integer, nCodigoLojaBase As Integer) As Boolean
On Error GoTo skdjskj

Dim clArquivo As New Collection
Dim cNomeArquivoHeader  As String, cNomeArquivoCRC  As String, cNomeArquivoZIP  As String, cLocalBackup As String
Dim cNomeArquivoBackup As String, cChaveAssinante As String
Dim cNomeArquivoInfo As String, cNomeArquivoEnvio As String, cNomeArquivoBanco As String


cNomeArquivoBackup = "DBASE_FILIAL_" & nCodigoLojaBase & "_" & nCodigoFilialBase & Trim(CStr(nIdAssinante)) & ".DAT"
cNomeArquivoBanco = "DBASE_FILIAL_" & nCodigoLojaBase & "_" & nCodigoFilialBase & Trim(CStr(nIdAssinante)) & ".BAK"
cNomeArquivoInfo = Replace(cNomeArquivoBackup, ".DAT", ".INFO")
cNomeArquivoCRC = Replace(cNomeArquivoBackup, ".DAT", ".CRC")
cNomeArquivoZIP = Replace(cNomeArquivoBackup, ".DTH", ".DTZ")
cNomeArquivoEnvio = Replace(cNomeArquivoBackup, ".DAT", ".ENV")
MensagemAoUsuario "Obtendo o local de gravação dos dados"

cLocalBackup = MultiLoja_BackupBaseProducao_LocalGravacaoBackup()

MensagemAoUsuario "Device backup :" & cLocalBackup

If Len(Trim(cLocalBackup)) = 0 Then
   MensagemAoUsuario "Não foi identificado o dispositivo de backup"
   Exit Function
Else
    If Len(Trim(Dir(cLocalBackup))) > 0 Then
       If Not Exclusao_do_Arquivo(cLocalBackup) Then
          MensagemAoUsuario "Não foi possível excluir o arquivo de backup antigo"
        End If
    End If
End If

MensagemAoUsuario "Iniciando backup da base de produção"
'Arquivo de Backup
If Not MultiFilial_BackupBaseProducao(MultiFilial_ServidorProducao) Then Exit Function

MensagemAoUsuario "Backup da base de produção realizado com sucesso"

cNomeArquivoBackup = Dir(cLocalBackup)

FileCopy cLocalBackup, cNomeArquivoBanco

clArquivo.Add cNomeArquivoBanco '

' ARQUIVO DE INFO DA FILIAL
MensagemAoUsuario "Gerando o arquivo de informações da filial"

If Not MultiFilial_GerarArquivoInfo(cNomeArquivoInfo, nCodigoFilialBase, nCodigoLojaBase) Then Exit Function

MensagemAoUsuario "Arquivo de informações da filial gerado com sucesso"

clArquivo.Add cNomeArquivoInfo

' ARQUIVO DE ENVIO
MensagemAoUsuario "Gerando o arquivo de Envio"

If Not MultiFilial_GerarArquivoEnvio(cNomeArquivoEnvio) Then Exit Function

MensagemAoUsuario "Arquivo de envio da filial gerado com sucesso"

clArquivo.Add cNomeArquivoEnvio

' ARQUIVO DE VALIDACAO
MensagemAoUsuario "Gerando Arquivo de Validação"

If MultiFilial_CRC_Arquivos(clArquivo, cNomeArquivoCRC) Then
   MensagemAoUsuario "Arquivo de Validação gerado com sucesso"
Else
   MensagemAoUsuario "Não foi possível gerar Arquivo de Validação"
   Exit Function
End If

clArquivo.Add cNomeArquivoCRC

'Arquivo Zip
MensagemAoUsuario "Compactando Pacote...Aguarde"

If Not ZipArquivo(clArquivo, cNomeArquivoZIP) Then Exit Function

For i = 1 To clArquivo.Count
    If Not Exclusao_do_Arquivo(Replace(clArquivo(i), "\\", "\")) Then
       MensagemAoUsuario "Não foi possível excluir o arquivo " & clArquivo(i)
    End If
Next

FileCopy cNomeArquivoZIP, cLocal & "\" & Dir(cNomeArquivoZIP)

Exclusao_do_Arquivo cNomeArquivoZIP

MensagemAoUsuario "Compactação realizada com sucesso."

dDaoMulti.ExecutaSQL "insert into Sincronismo_Envio(Data,hora,LojaOrigem) values ('" & Format(date, "mm/dd/yy") & "','" & Time & "'," & nCodigoLoja & ")"

GerarBaseInicialFilial = True

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next

End Function


Public Sub MensagemAoUsuario(cMensagem As String, Optional cTipo As String)
On Error GoTo skdjskj

If Len(Trim(cMensagem)) > 0 Then
   txtLog = txtLog & date & ":" & Time & " " & cMensagem & vbCrLf
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
'dDaoMulti.FechaConexaoUniversal , True
End Sub


Function InicializarUI(nCodigoLojaMatriz As Integer) As Boolean
On Error GoTo dkjsk


If Not InicializarUI_DCFilial(nCodigoLojaMatriz) Then Exit Function


InicializarUI = True


Exit Function
dkjsk:
MsgBox Err.Description
End Function

Function InicializarUI_DCFilial(nCodigoLojaMatriz As Integer) As Boolean
On Error GoTo dkjsk

Set dcFilial.RowSource = dDaoMulti.GerarResultSet("select codigo,nome from lojas where codigolojamatriz=" & nCodigoLojaMatriz)
dcFilial.BoundColumn = "codigo"
dcFilial.ListField = "nome"

InicializarUI_DCFilial = True

Exit Function
dkjsk:
MsgBox Err.Description
End Function


