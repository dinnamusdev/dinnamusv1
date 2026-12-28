VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaTransferencia 
   BackColor       =   &H00DDECEE&
   Caption         =   "Consulta de Transferências Realizadas"
   ClientHeight    =   7815
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11010
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7815
   ScaleWidth      =   11010
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btLerRetorno 
      Caption         =   "&Ler Arquivo(s) de Retorno"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5025
      TabIndex        =   7
      Top             =   150
      Width           =   2610
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8835
      TabIndex        =   6
      Top             =   6975
      Width           =   1980
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Tipos de Transferências"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   105
      TabIndex        =   1
      Top             =   30
      Width           =   4860
      Begin VB.OptionButton Op1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Canceladas"
         Height          =   240
         Index           =   2
         Left            =   3090
         TabIndex        =   8
         Top             =   285
         Width           =   1440
      End
      Begin VB.OptionButton Op1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Confirmadas"
         Height          =   240
         Index           =   1
         Left            =   1530
         TabIndex        =   3
         Top             =   285
         Width           =   1440
      End
      Begin VB.OptionButton Op1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Pendentes"
         Height          =   240
         Index           =   0
         Left            =   105
         TabIndex        =   2
         Top             =   285
         Value           =   -1  'True
         Width           =   2025
      End
   End
   Begin MSDataGridLib.DataGrid dbgTransferencia 
      Height          =   3420
      Left            =   105
      TabIndex        =   0
      Top             =   750
      Width           =   10740
      _ExtentX        =   18944
      _ExtentY        =   6033
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "Data"
         Caption         =   "Transf. em"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "nome"
         Caption         =   "Loja de Destino"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "usuarioRecebedor"
         Caption         =   "Usuario Recebedor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "datarecebimento"
         Caption         =   "Recebida Em"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "dataconfirmacao"
         Caption         =   "Confirmada Em"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "situacao"
         Caption         =   "Status"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2160
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2039,811
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1184,882
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1425,26
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1395,213
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgItensTransferidos 
      Height          =   2205
      Left            =   120
      TabIndex        =   4
      Top             =   4545
      Width           =   10740
      _ExtentX        =   18944
      _ExtentY        =   3889
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codigoproduto"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "descricao"
         Caption         =   "Nome"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "quantidade"
         Caption         =   "Quant. Transferida"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "itensconfirmados"
         Caption         =   "Quant. Confirmada"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4889,764
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   2025,071
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            DividerStyle    =   6
            ColumnWidth     =   1860,095
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Consultas"
      Height          =   630
      Left            =   4860
      TabIndex        =   9
      Top             =   2685
      Width           =   5160
      Begin VB.CommandButton Command2 
         Caption         =   "&OK"
         Height          =   315
         Left            =   4515
         TabIndex        =   12
         Top             =   195
         Width           =   435
      End
      Begin VB.TextBox txtBusca 
         Height          =   315
         Left            =   2565
         TabIndex        =   11
         Top             =   225
         Width           =   1950
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "confirmacaotransferencia.frx":0000
         Left            =   165
         List            =   "confirmacaotransferencia.frx":0007
         TabIndex        =   10
         Top             =   225
         Width           =   2415
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00DDECEE&
      Caption         =   "ITENS TRANSFERIDOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   135
      TabIndex        =   5
      Top             =   4260
      Width           =   10215
   End
End
Attribute VB_Name = "ConsultaTransferencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Caminho As String
Public cnConnection As New ADODB.Connection
Const cStringConection As String = "FILE NAME=cnxdinnamus.cnx"

 


Function CarregaDadosTransferencias(nTipo As Integer) As ADODB.Recordset
On Error GoTo dfkjdkj
'nTipo=0 -pendentes
'nTipo=1 -confirmadas
'0 - INICIADA
'1 - ESTOQUE - OK
'2 - ARQUIVOS COPIADOS - OK
'3 - CONFIRMADA TOTAL
'4 - CONFIRMADA PARCIALMENTE
'5 - CANCELADA

Set dbgTransferencia.DataSource = ExecutaSQLRetornaRecordset("select dadostransf.codigo,dadostransf.data,dadostransf.lojadestino,lojas.nome ,   dadostransf.datarecebimento, dadostransf.horarecebimento, dadostransf.dataconfirmacao, dadostransf.horaconfirmacao,dadostransf.usuariorecebedor, dadostransf.datacancelamento,dadostransf.resposavel, case situacao when 0 then 'INICIADA' WHEN 1 THEN 'ESTOQUE OK' WHEN 2 THEN 'ARQUIVOS COPIADOS' WHEN 3 THEN 'CONF.TOTAL' WHEN 4 THEN 'CONF.PARCIAL' WHEN 5 THEN 'CANCELADA' END SITUACAO from dadostransf inner join lojas on lojas.codigo=dadostransf.lojadestino where situacao in (" & IIf(nTipo = 0, "1,2", IIf(nTipo = 1, "3,4", "5")) & ") order by " & IIf(nTipo = 3 Or nTipo = 4, "dadostransf.data,dadostransf.lojadestino", "dadostransf.dataconfirmacao desc,dadostransf.lojadestino"), ConectaAoServidor(cStringConection))
If dbgTransferencia.Row >= 0 Then
   CarregaItensTransferidos (dbgTransferencia.Columns(0).text)
Else
    CarregaItensTransferidos (0)
End If
 

Exit Function
dfkjdkj:
MsgBox Err.Description
Resume Next

End Function
Function ConectaAoServidor(cString As String) As ADODB.Connection
On Error GoTo skdjskdjsk

          If cnConnection.State = 0 Then cnConnection.Open cString
          
          Set ConectaAoServidor = cnConnection
          
Exit Function
skdjskdjsk:
MsgBox Err.Description
Resume Next
 
End Function
Function CarregaItensTransferidos(cCodigoTransferencia As String) As ADODB.Recordset
On Error GoTo skdjskdjsa

 If Len(Trim(cCodigoTransferencia)) > 0 Then
     Set dbgItensTransferidos.DataSource = ExecutaSQLRetornaRecordset("select  ItensMovTrans.*, cadproduto.codigo CodigoProduto from ItensMovTrans inner join itensgradeproduto on itensgradeproduto.chaveunica=itensmovtrans.codprod  inner join cadproduto on cadproduto.chaveunica = itensgradeproduto.codigo where itensmovtrans.codigo=" & cCodigoTransferencia, ConectaAoServidor(cStringConection))
 End If
   
Exit Function
skdjskdjsa:
MsgBox Err.Description
Resume Next

End Function


 

Private Sub btLerRetorno_Click()
        On Error GoTo skdjskj
        SalvarArqMov.vFormulario = "ConfirmarTransferencia"
        SalvarArqMov.Show 1
        If Caminho = "" Then
           MsgBox "Informe um caminho valido!!!", vbInformation
           Exit Sub
        End If
        btLerRetorno.Caption = "Aguarde..."
        
        ConfirmarTransferencias (Caminho)
        
        btLerRetorno.Caption = "&Ler Arquivo(s) de Retorno"
        CarregaDadosTransferencias (0)
        Exit Sub
skdjskj:
        MsgBox Err.Description
        Resume Next
            
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub dbgTransferencia_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
        CarregaItensTransferidos (dbgTransferencia.Columns(0).text)
        
End Sub

Private Sub Form_Load()
        CarregaDadosTransferencias (0)
        
        'CarregaItensTransferidos (dbgTransferencia.Columns(0).Text)
End Sub

Private Sub Op1_GotFocus(Index As Integer)
    
       CarregaDadosTransferencias (Index)
             
       
     
       
     
End Sub
Function ConfirmarTransferencias(cCaminho As String) As Boolean
On Error GoTo dkjfdkjk

Dim cStringMSG As String
Dim cNomeLoja As String
Dim cNumeroTransferencia
Dim clListaDeArquivosMestres As New Collection
Dim clListaDeArquivosDeConfirmacao As New Collection
Dim rst_tmpArquivo As New ADODB.Recordset
Dim rst_ListaDeArquivoConfirmados As New ADODB.Recordset
Dim vrConteudoArquivoMestre As Variant
Dim cNomeArquivoDadosTrans As String: Dim cDataRecebimento As Date: Dim cHoraRecebimento As String: Dim cUsuarioRecebedor As String: Dim cSituacao As String
Dim cConteudoDetalhesRetorno As String
Dim cSituacaoTransferencia As String
Set clListaDeArquivosMestres = ListaDeArquivosMestres(cCaminho)

If clListaDeArquivosMestres.Count = 0 Then
   Exit Function
End If

With rst_ListaDeArquivoConfirmados.Fields
    .Append "Codigo", adVarChar, 20
    .Append "DataRecebimento", adDBDate
    .Append "HoraRecebimento", adVarChar, 10
    .Append "UsuarioRecebedor", adVarChar, 30
    .Append "Situacao", adVarChar, 50
    .Append "Confirmar", adBoolean
End With

rst_ListaDeArquivoConfirmados.Open "", , adOpenStatic, adLockBatchOptimistic


For i = 1 To clListaDeArquivosMestres.Count

    
    vrConteudoArquivoMestre = Split(LerArquivo(cCaminho & "\" & clListaDeArquivosMestres(i)), vbLf & vbCr)
    cNomeArquivoDadosTrans = Left(vrConteudoArquivoMestre(1), InStr(vrConteudoArquivoMestre(1), "=") - 1)
    
    cNumeroTransferencia = XML_Para_Recordset(LerArquivo(cCaminho & "\" & cNomeArquivoDadosTrans))!Codigo
    cSituacaoTransferencia = RetornaSituacaoTransferencia(CDbl(cNumeroTransferencia))
    
   ' cSituacaoTransferencia = IIf(cSituacaoTransferencia = "REC.TOTAL" Or cSituacaoTransferencia = "REC.PARCIAL" Or cSituacaoTransferencia = "CANCELADA", "", cSituacaoTransferencia)
    
    If cSituacaoTransferencia <> "" Then
       If Dir(cCaminho & "\RETORNO_DETALHE" & cNumeroTransferencia & ".DIN") <> "" Then
          'cConteudoDetalhesRetorno
          Set rst_tmpArquivo = XML_Para_Recordset(LerArquivo(cCaminho & "\RETORNO_DETALHE" & cNumeroTransferencia & ".DIN"))
          cDataRecebimento = rst_tmpArquivo!datarecebimento
          cHoraRecebimento = rst_tmpArquivo!horarecebimento
          cUsuarioRecebedor = rst_tmpArquivo!usuariorecebedor
          cSituacao = IIf(rst_tmpArquivo!CodigoConfirmacao Like "*CNFT*", "REC.TOTAL", "REC.PARCIAL")
       Else
          cSituacao = "NÃO RECEBIDA"
          cUsuarioRecebedor = ""
       End If
    
       cSituacao = IIf(cSituacaoTransferencia = "REC.TOTAL" Or cSituacaoTransferencia = "REC.PARCIAL" Or cSituacaoTransferencia = "CANCELADA", cSituacaoTransferencia & "      (JA CONFIRMADA)", cSituacao & "      (AGUARDANDO CONFIRMAÇÃO)")
       
       rst_ListaDeArquivoConfirmados.AddNew
       rst_ListaDeArquivoConfirmados!Codigo = cNumeroTransferencia
       If (cDataRecebimento) <> CDate("00:00:00") Then
          rst_ListaDeArquivoConfirmados!datarecebimento = cDataRecebimento
       End If
       rst_ListaDeArquivoConfirmados!horarecebimento = cHoraRecebimento
       rst_ListaDeArquivoConfirmados!usuariorecebedor = cUsuarioRecebedor
       rst_ListaDeArquivoConfirmados!confirmar = IIf(cSituacaoTransferencia = "REC.TOTAL" Or cSituacaoTransferencia = "REC.PARCIAL" Or cSituacaoTransferencia = "CANCELADA", False, True)
       rst_ListaDeArquivoConfirmados!Situacao = cSituacao
    End If
    
                  
    
    
    
Next
 
Set RealizarConfirmacao.dbgConfirmacao.DataSource = rst_ListaDeArquivoConfirmados
RealizarConfirmacao.Show 1

ConfirmarTransferencias = True

Exit Function
dkjfdkjk:
MsgBox Err.Description
Resume Next
End Function
Function RetornaSituacaoTransferencia(nCodigoTransf As Long) As String
On Error GoTo skjskdjs
Dim nSituacao As Integer
Dim cNomeSituacao As String


Dim rst_tmp_situacao_transf As New ADODB.Recordset
cnConnection.CursorLocation = adUseClient
Set rst_tmp_situacao_transf = cnConnection.Execute("select situacao from dadostransf where codigo=" & nCodigoTransf)

If rst_tmp_situacao_transf.RecordCount > 0 Then
    nSituacao = rst_tmp_situacao_transf!Situacao
    If nSituacao = 0 Then
        cNomeSituacao = "INICIADA"
    ElseIf nSituacao = 1 Then
           cNomeSituacao = "ESTOQUE OK"
    ElseIf nSituacao = 2 Then
           cNomeSituacao = "ARQUIVOS COPIADOS"
    ElseIf nSituacao = 3 Then
           cNomeSituacao = "REC.TOTAL"
    ElseIf nSituacao = 4 Then
           cNomeSituacao = "REC.PARCIAL"
    ElseIf nSituacao = 5 Then
           cNomeSituacao = "CANCELADA"
    End If
End If
RetornaSituacaoTransferencia = cNomeSituacao

Exit Function
skjskdjs:
MsgBox Err.Description
Resume Next

End Function
Function VerificaAExistenciaDaTransferencia(nCodigoTransf As Long) As String
On Error GoTo skjskdjs
Dim nTotalTransferencia As Integer
Dim cNomeSituacao As String


Dim rst_tmp_situacao_transf As New ADODB.Recordset
cnConnection.CursorLocation = adUseClient
nTotalTransferencia = cnConnection.Execute("select count(*)  as total from dadostransf where codigo=" & nCodigoTransf)!Total

VerificaAExistenciaDaTransferencia = nTotalTransferencia
 
Exit Function
skjskdjs:
MsgBox Err.Description
Resume Next

End Function

Function RetornaNumeroTransferencia(cNomeArquivo As String) As String
On Error Resume Next



RetornaNumeroTransferencia = Replace(Replace(cNomeArquivo, "RETORNO_DETALHE", ""), ".DIN", "")


End Function
Function ListaDeArquivosDeConfirmacao(cCaminho As String) As Collection
On Error GoTo kjdskjdks


Dim clListaDeArquivos As New Collection
Dim cArquivo As String

cArquivo = Dir(cCaminho & "\RETORNO*.DIN")

While Len(Trim(cArquivo)) > 0
      clListaDeArquivos.Add (cArquivo)
      cArquivo = Dir()
Wend

Set ListaDeArquivosDeConfirmacao = clListaDeArquivos


Exit Function
kjdskjdks:
MsgBox Err.Description
Resume Next

End Function

Function ListaDeArquivosMestres(cCaminho As String) As Collection
On Error GoTo kjdskjdks


Dim clListaDeArquivos As New Collection
Dim cArquivo As String

cArquivo = Dir(cCaminho & "\MESTRE_CRC*.DIN")

While Len(Trim(cArquivo)) > 0
      clListaDeArquivos.Add (cArquivo)
      cArquivo = Dir()
Wend

Set ListaDeArquivosMestres = clListaDeArquivos


Exit Function
kjdskjdks:
MsgBox Err.Description
Resume Next

End Function

Private Sub Text1_Change()

End Sub
