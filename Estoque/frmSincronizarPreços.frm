VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmSincronizarPreços 
   Caption         =   "Sincronizar Preços"
   ClientHeight    =   2355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8205
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   2355
   ScaleWidth      =   8205
   StartUpPosition =   3  'Windows Default
   Begin Crystal.CrystalReport RelPrecos 
      Left            =   4530
      Top             =   1425
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "tabeladepreço.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin MSComCtl2.DTPicker dtDataCadastro 
      Height          =   345
      Left            =   6420
      TabIndex        =   8
      Top             =   1185
      Width           =   1620
      _ExtentX        =   2858
      _ExtentY        =   609
      _Version        =   393216
      Format          =   16121857
      CurrentDate     =   39328
   End
   Begin VB.TextBox txtTabela 
      Height          =   315
      Left            =   1365
      TabIndex        =   0
      Top             =   405
      Width           =   495
   End
   Begin VB.TextBox txtFabricante 
      Height          =   315
      Left            =   1350
      TabIndex        =   6
      Top             =   1200
      Width           =   495
   End
   Begin VB.CommandButton cmdReceber 
      BackColor       =   &H00D8D8D8&
      Caption         =   "Ler Arquivo de Sincronismo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1800
      Width           =   2565
   End
   Begin VB.CommandButton cmdGerarArquivo 
      BackColor       =   &H00D8D8D8&
      Caption         =   "Gerar Arquivo/Relatório de Sincronismo "
      Height          =   360
      Left            =   60
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1815
      Width           =   2970
   End
   Begin VB.TextBox CODGRUPO 
      Height          =   315
      Left            =   1350
      TabIndex        =   2
      Top             =   760
      Width           =   495
   End
   Begin VB.TextBox CODSUBGRUPO 
      Height          =   315
      Left            =   5310
      TabIndex        =   4
      Top             =   760
      Width           =   495
   End
   Begin MSComctlLib.ProgressBar Progresso1 
      Height          =   345
      Left            =   3000
      TabIndex        =   11
      Top             =   1800
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   609
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin MSDataListLib.DataCombo grupoatual 
      Bindings        =   "frmSincronizarPreços.frx":0000
      Height          =   315
      Left            =   1845
      TabIndex        =   3
      Top             =   765
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      BoundColumn     =   "Codigo"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "frmSincronizarPreços.frx":0014
      Height          =   315
      Left            =   5805
      TabIndex        =   5
      Top             =   765
      Width           =   2265
      _ExtentX        =   3995
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      BoundColumn     =   "Codigo"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcFabricante 
      Bindings        =   "frmSincronizarPreços.frx":002B
      Height          =   315
      Left            =   1845
      TabIndex        =   7
      Top             =   1200
      Width           =   2445
      _ExtentX        =   4313
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Nome"
      BoundColumn     =   "Codigo"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcTabela 
      Bindings        =   "frmSincronizarPreços.frx":0042
      Height          =   315
      Left            =   1860
      TabIndex        =   1
      Top             =   405
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      BoundColumn     =   "Codigo"
      Text            =   ""
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cadastrado Apartir de:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   6
      Left            =   4410
      TabIndex        =   20
      Top             =   1260
      Width           =   1860
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tabela:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   5
      Left            =   255
      TabIndex        =   19
      Top             =   450
      Width           =   585
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "SubGrupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   2
      Left            =   4380
      TabIndex        =   18
      Top             =   825
      Width           =   870
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   1
      Left            =   240
      TabIndex        =   17
      Top             =   810
      Width           =   555
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fabricante:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   0
      Left            =   270
      TabIndex        =   16
      Top             =   1260
      Width           =   900
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2085
      Left            =   0
      TabIndex        =   15
      Top             =   240
      Width           =   8175
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sub Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   4
      Left            =   3960
      TabIndex        =   14
      Top             =   825
      Width           =   915
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Index           =   3
      Left            =   240
      TabIndex        =   13
      Top             =   825
      Width           =   555
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Parâmetros de Sincronização Preços"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   8175
   End
End
Attribute VB_Name = "frmSincronizarPreços"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cnConexaoBanco As ADODB.Connection
Private nCodigoLoja As Integer

Private Sub cmdGerarArquivo_Click()
On Error GoTo kdjdkfj

Dim cCaminho As String


If Not IsNumeric(txtFabricante) Then
   MsgBox "Informe um fabricante válido", vbInformation
   Exit Sub
End If

If Not IsNumeric(txtTabela) Then
   MsgBox "Informe uma tabela válida", vbInformation
   Exit Sub
End If

If Not IsNumeric(CODGRUPO) Then
   MsgBox "Informe um grupo válido", vbInformation
   Exit Sub
End If

If Not IsNumeric(CODSUBGRUPO) Then
   MsgBox "Informe um subgrupo válido", vbInformation
   Exit Sub
End If

cCaminho = BuscaDiretorioCPU(Me.hwnd, "Local para gravação dos arquivos")

If Len(Trim(cCaminho)) = 0 Then
   MsgBox "Não foi informado um caminho válido", vbInformation
   Exit Sub
End If


If Len(Trim(cCaminho)) > 0 Then

    If CriaArquivo(nCodigoLoja, cCaminho, CODGRUPO, CODSUBGRUPO, txtFabricante, txtTabela, dtDataCadastro.Value) Then
       GerarRelatorio nCodigoLoja, txtTabela, CODGRUPO, CODSUBGRUPO, txtFabricante, dtDataCadastro
    End If
    
End If


Exit Sub
kdjdkfj:
MsgBox Err.Description

End Sub
Function GerarRelatorio(nCodigoLoja As Integer, nTabela As Integer, nGrupo As Integer, nSubgrupo As Integer, nFabricante As Integer, dDataCad As Date) As Boolean
On Error GoTo skjskj


RelPrecos.SelectionFormula = " {CADPRODUTO.LOJA}=" & nCodigoLoja & IIf(Val(nGrupo) = 0, "", " and {CADPRODUTO.GRUPO} =" & (nGrupo)) & IIf(Val(nSubgrupo) = 0, "", " and {cadproduto.subgrupo}=" & (nSubgrupo)) & " and {TABELADEPRECO.CODIGO} =" & nTabela & IIf(nFabricante = 0, "", " AND {cadproduto.fabricante}=" & nFabricante & " and {cadproduto.datacad}>=#" & Format(dDataCad, "mm/dd/yy") & "#")
LogarRelatorio RelPrecos
RelPrecos.WindowShowPrintSetupBtn = True
RelPrecos.Destination = crptToWindow
RelPrecos.WindowState = crptMaximized
RelPrecos.Action = 1


GerarRelatorio = True

Exit Function
skjskj:
MsgBox Err.Description
End Function
Private Sub cmdReceber_Click()
On Error GoTo kjksdjsk

Dim clListaArquivos  As New Collection
Dim cCaminho As String

cCaminho = BuscaDiretorioCPU(Me.hwnd, "Local dos Arquivos de Preços")

If Len(Trim(cCaminho)) > 0 Then
  If MsgBox("Confirma o recebimento dos preços ?", vbInformation + vbYesNo) = vbYes Then
     Set clListaArquivos = ListarArquivosTrans(cCaminho)
     If clListaArquivos.Count > 0 Then
        If ProcessarArquivosDePrecos(cCaminho, clListaArquivos, nCodigoLoja) Then
           MsgBox "Arquivo(s) recebido com sucesso", vbInformation
        Else
           MsgBox "Não foi possível realizar o procedimento solicitado", vbInformation
        End If
     End If
  End If
End If


Exit Sub
kjksdjsk:
MsgBox Err.Description


End Sub

Private Sub CODGRUPO_LostFocus()
On Error GoTo sdsjdhj

If IsNumeric(CODGRUPO) Then
   grupoatual.BoundText = CODGRUPO
End If

Exit Sub
sdsjdhj:
MsgBox Err.Description
End Sub

Private Sub CODSUBGRUPO_LostFocus()
On Error GoTo kjdkfjk


If IsNumeric(CODSUBGRUPO) Then
   DataCombo1.BoundText = CODSUBGRUPO
End If

Exit Sub
kjdkfjk:
MsgBox Err.Description
End Sub



Private Sub Command4_Click()

End Sub

Private Sub DataCombo1_LostFocus()
If Not IsNumeric(DataCombo1.BoundText) Then
   CODSUBGRUPO = "0"
   DataCombo1 = "<< TODOS >>"
Else
    CODSUBGRUPO = DataCombo1.BoundText
End If
End Sub

Private Sub dcFabricante_LostFocus()

If Not IsNumeric(dcFabricante.BoundText) Then
   
   txtFabricante = "0"
   dcFabricante = "<< TODOS >>"
Else
   txtFabricante = dcFabricante.BoundText
End If
End Sub



Private Sub dcTabela_LostFocus()
On Error GoTo kjdfkj


If Not IsNumeric(dcTabela.BoundText) Then
   txtTabela = "0"
   dcTabela = "<< TODOS >>"
Else
    txtTabela = dcTabela.BoundText
End If


Exit Sub
kjdfkj:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
On Error GoTo fkjdkfjdk
    
    Set cnConexaoBanco = New ADODB.Connection
    cnConexaoBanco.CursorLocation = adUseClient
    cnConexaoBanco.Open ("FILE NAME=cnxdinnamus.cnx")
   
    InicializaUI
    dtDataCadastro.Value = Date
    
Exit Sub
fkjdkfjdk:
MsgBox Err.Description
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo sdkjskj

cnConexaoBanco.Close

Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub grupoatual_LostFocus()
On Error GoTo skjdskj
If Not IsNumeric(grupoatual.BoundText) Then
   CODGRUPO = 0
   grupoatual = "<< TODOS >>"
Else
   CODGRUPO = grupoatual.BoundText
End If

Exit Sub
skjdskj:
MsgBox Err.Description
End Sub

Function InicializaUI() As Boolean
On Error GoTo skjdksj

nCodigoLoja = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva"))

Set grupoatual.RowSource = cnConexaoBanco.Execute("SELECT CODIGO,DESCRICAO FROM GRUPO WHERE LOJA=" & nCodigoLoja & " order by descricao")

Set dcFabricante.RowSource = cnConexaoBanco.Execute("select codigo,nome from fabricante where loja=" & nCodigoLoja & " order by nome")

Set dcTabela.RowSource = cnConexaoBanco.Execute("select codigo,descricao from tabeladepreco where loja=" & nCodigoLoja & " Order by descricao")


Exit Function
skjdksj:
MsgBox Err.Description
End Function

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf

Dim nCodigoGrupo As Long

nCodigoGrupo = IIf(Not IsNumeric(CODGRUPO), 0, CODGRUPO)

Set DataCombo1.RowSource = cnConexaoBanco.Execute("select s.codigo,s.descricao from subgrupo s  inner join grupo g on g.chaveunica=s.codgrupo where g.codigo=" & nCodigoGrupo & " order by s.descricao")



Exit Sub
dkjfdkjdf:
MsgBox Err.Description

End Sub



Private Sub txtFabricante_Change()
    dcFabricante.BoundText = txtFabricante
End Sub


Function CriaArquivo(nLoja As Integer, cCaminho As String, nCodigoGrupo As Long, nCodigoSubGrupo As Long, nCodigoFabricante As Long, nCodigoTabela As Integer, dDataCad As Date) As Boolean
On Error GoTo dkfjdkfjk

Dim Produto As New ADODB.Recordset
Dim tabeladepreco As ADODB.Recordset
Dim bRetorno As Boolean

Set Produto = cnConexaoBanco.Execute("select distinct c.codigo,tp.codigo CodigoTabela,ISNULL(itp.precovenda,0) PRECOVENDA from cadproduto c " & _
  " inner join itensgradeproduto ig on ig.codigo=c.chaveunica " & _
  " inner join itenstabelapreco itp on itp.codigoproduto=ig.chaveunica " & _
  " inner join tabeladepreco tp on tp.chaveunica=itp.codigo " & _
  " where ISNULL(c.bloqueado,0)=0 and c.loja=" & nLoja & _
 IIf(nCodigoGrupo > 0, " and c.grupo=" & nCodigoGrupo, "") & _
 IIf(nCodigoSubGrupo > 0, " and c.subgrupo=" & nCodigoSubGrupo, "") & _
 IIf(nCodigoFabricante > 0, " and c.fabricante=" & nCodigoFabricante, "") & _
 IIf(nCodigoTabela > 0, " and tp.codigo=" & nCodigoTabela, "") & _
 " and c.datacad>='" & Format(dDataCad, "mm/dd/yy") & "' " & _
 " order by c.codigo")

With Produto
     If .RecordCount > 0 Then
        nIdentificador = CriarArquivo(cCaminho & "\Precos" & Format(Date, "ddmmyyyy") & Format(Time, "hhmmss") & ".din")
        If nIdentificador = 0 Then
           MsgBox "Ocorreu um erro durante o PROCESSO DE GERAÇÃO DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Geração do Arquivo"
           Exit Function
        End If
        .MoveLast
        Progresso1.Max = .RecordCount
        Progresso1.Value = 1
        .MoveFirst
        
        While Not .EOF
               
                cLinha = Trim(Str(nLoja)) & ";" & Trim(!codigo) & ";" & Trim(Str(!codigotabela)) & ";" & Trim(Str(!precovenda))
                
                nRet = GravaLinhaNoArquivo(nIdentificador, cLinha & vbCrLf)
                
                .MoveNext
                If Progresso1.Value + 1 <= Progresso1.Max Then
                    Progresso1.Value = Progresso1.Value + 1
                End If
        Wend
        Close #nIdentificador
        MsgBox "Arquivo Gerado com sucesso !!!!!", vbInformation
        'Unload Me
        bRetorno = True
     Else
        MsgBox "Não existe nenhum produto que satisfaça o critério selecionado", vbInformation
     End If
End With

CriaArquivo = bRetorno

Exit Function
dkfjdkfjk:
MsgBox Err.Description & vbCrLf & vbCrLf & "Ocorreu um erro durante o PROCESSO DE GERAÇÃO DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Geração do Arquivo"

End Function

Private Sub txtTabela_LostFocus()
On Error GoTo KFJDKJ


dcTabela.BoundText = txtTabela

Exit Sub
KFJDKJ:
MsgBox Err.Description
End Sub


Private Function LerdoArquivoPromocao(cNomeArquivo As String, nLoja As Integer) As Boolean
On Error GoTo dkfjdkfjk
Dim nCodigoProduto As Long
Dim nCodigoTabelaDePreco As Long
Dim nPrecoVenda As Currency
     
nArquivoLivre = FreeFile
Open cNomeArquivo For Input As #nArquivoLivre
cConteudoDoArquivo = ""
cLetra = " "
i = 1

While Not EOF(nArquivoLivre)
     Line Input #nArquivoLivre, cLetra
     aDados = Split(cLetra, ";")
     nCodigoProduto = aDados(1)
     nCodigoTabelaDePreco = aDados(2)
     nPrecoVenda = IIf(Left(aDados(3), 1) = ".", "0" & Replace(aDados(3), ",", "."), aDados(3))
     
     cnConexaoBanco.Execute "update itenstabelapreco set precovenda=" & nPrecoVenda & " where chaveunica in " & _
     "(select itp.chaveunica from itenstabelapreco itp " & _
     " inner join tabeladepreco tp on tp.chaveunica=itp.codigo " & _
     " inner join itensgradeproduto ig on ig.chaveunica=itp.codigoproduto " & _
     " inner join cadproduto cp on cp.chaveunica=ig.codigo " & _
     " where cp.codigo=" & nCodigoProduto & " and tp.codigo=" & nCodigoTabelaDePreco & " and cp.loja=" & nLoja & " )"
     
     Me.Caption = "Sincronizar Preços - Produto Codigo :" & nCodigoProduto
Wend

Close #nArquivoLivre

LerdoArquivoPromocao = True

Exit Function
dkfjdkfjk:

MsgBox Err.Description & vbCrLf & vbCrLf & "Ocorreu um erro durante o PROCESSO DE LEITURA DO ARQUIVO. Favor repetir o processo novamente !!!!", vbInformation, "Erro na Leitura do Arquivo"
Resume Next

End Function


Function ListarArquivosTrans(cCaminho As String) As Collection

On Error GoTo dkfjk

Dim clLista As New Collection
Dim cNomeArquivo As String

cNomeArquivo = Dir(cCaminho & "\Precos*.din")

While Len(Trim(cNomeArquivo)) > 0
      clLista.Add cNomeArquivo
      cNomeArquivo = Dir
      
Wend

Set ListarArquivosTrans = clLista

Exit Function
dkfjk:
MsgBox Err.Description

End Function

Function ProcessarArquivosDePrecos(cCaminho As String, clLista As Collection, nLoja As Integer) As Boolean
On Error GoTo skdskdjsk
Dim bRetono As Boolean

cnConexaoBanco.BeginTrans

For i = 1 To clLista.Count
    bRetono = LerdoArquivoPromocao(cCaminho & "\" & clLista(i), nLoja)
    If Not bRetono Then Exit For
Next

If bRetono And cnConexaoBanco.Errors.Count = 0 Then
   cnConexaoBanco.CommitTrans
Else
   MsgBox "Não foi possível receber o arquivo " & clLista(i), vbInformation
   cnConexaoBanco.RollbackTrans
End If

ProcessarArquivosDePrecos = bRetono

Exit Function
skdskdjsk:
MsgBox Err.Description

End Function
