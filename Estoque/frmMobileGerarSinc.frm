VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmMobileGerarSinc 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DinnamuS Mobile"
   ClientHeight    =   5010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7470
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   7470
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   4980
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   8784
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Gerar Arquivos Sinc."
      TabPicture(0)   =   "frmMobileGerarSinc.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "cmdGerarArquivos"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "pbGerarArquivos"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "txtMSGSinc"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Importar Inventário"
      TabPicture(1)   =   "frmMobileGerarSinc.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "cmdImportarArquivo"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "txtLinha"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      Begin VB.TextBox txtLinha 
         Height          =   3675
         Left            =   60
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   1155
         Width           =   7305
      End
      Begin VB.CommandButton cmdImportarArquivo 
         Caption         =   "Importar Arquivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   195
         TabIndex        =   8
         Top             =   660
         Width           =   1785
      End
      Begin VB.TextBox txtMSGSinc 
         Height          =   1980
         Left            =   -74880
         MultiLine       =   -1  'True
         TabIndex        =   7
         Top             =   2730
         Width           =   7185
      End
      Begin MSComctlLib.ProgressBar pbGerarArquivos 
         Height          =   555
         Left            =   -72810
         TabIndex        =   6
         Top             =   2085
         Width           =   5100
         _ExtentX        =   8996
         _ExtentY        =   979
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.CommandButton cmdGerarArquivos 
         Caption         =   "Gerar Arquivos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   -74880
         TabIndex        =   4
         Top             =   2070
         Width           =   2100
      End
      Begin VB.Frame Frame1 
         Caption         =   "Filtrar Produtos"
         Height          =   1560
         Left            =   -74880
         TabIndex        =   10
         Top             =   420
         Width           =   7170
         Begin MSDataListLib.DataCombo cbGrupos 
            Height          =   315
            Left            =   990
            TabIndex        =   0
            Top             =   330
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cbSubGrupos 
            Height          =   315
            Left            =   4470
            TabIndex        =   1
            Top             =   315
            Width           =   2490
            _ExtentX        =   4392
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cbFabricante 
            Height          =   315
            Left            =   990
            TabIndex        =   2
            Top             =   750
            Width           =   6000
            _ExtentX        =   10583
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo dcFornecedor 
            Height          =   315
            Left            =   990
            TabIndex        =   3
            Top             =   1170
            Width           =   6015
            _ExtentX        =   10610
            _ExtentY        =   556
            _Version        =   393216
            Text            =   ""
         End
         Begin VB.Label Label4 
            Caption         =   "Fornecedor"
            Height          =   255
            Left            =   150
            TabIndex        =   14
            Top             =   1230
            Width           =   840
         End
         Begin VB.Label Label3 
            Caption         =   "Fabricante"
            Height          =   255
            Left            =   165
            TabIndex        =   13
            Top             =   810
            Width           =   840
         End
         Begin VB.Label Label2 
            Caption         =   "Sub-Grupo"
            Height          =   255
            Left            =   3555
            TabIndex        =   12
            Top             =   360
            Width           =   840
         End
         Begin VB.Label Label1 
            Caption         =   "Grupo"
            Height          =   255
            Left            =   195
            TabIndex        =   11
            Top             =   390
            Width           =   840
         End
      End
   End
End
Attribute VB_Name = "frmMobileGerarSinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDaoMB As New DAO_DinnamuS.Conexao

Private Sub cbFabricante_LostFocus()
If Len(Trim(cbFabricante)) = 0 Then
    cbFabricante = "<< TODOS >>"
End If

End Sub

Private Sub cbGrupos_LostFocus()
If Len(Trim(cbGrupos)) = 0 Or cbGrupos = "<< TODOS >>" Then
    cbGrupos = "<< TODOS >>"
    cbSubGrupos = "<< TODOS >>"
    cbSubGrupos.Enabled = False
    cbFabricante.SetFocus
Else
    cbSubGrupos.Enabled = True
    cbSubGrupos.SetFocus
End If
End Sub

Private Sub cbSubGrupos_GotFocus()
Set cbSubGrupos.RowSource = dDaoMB.GerarResultSet("select s.codigo,s.descricao from SUBgrupo s inner join grupo g on g.chaveunica=s.codgrupo where  g.codigo=" & IIf(Not IsNumeric(cbGrupos.BoundText), "0", cbGrupos.BoundText) & " AND NOT s.descricao IS NULL  order by s.descricao")
cbSubGrupos.BoundColumn = "codigo"
cbSubGrupos.ListField = "descricao"

End Sub

Private Sub cbSubGrupos_LostFocus()
If Len(Trim(cbSubGrupos)) = 0 Then
cbSubGrupos = "<< TODOS >>"
End If
End Sub

Private Sub cmdGerarArquivos_Click()
On Error GoTo skjdkjsk

Dim cPastaAtual As String

cPastaAtual = CurDir

If MsgBox("Confirma a geração dos arquivos de Sincronismo?", vbQuestion + vbYesNo) = vbYes Then
   Dim cCaminho As String
   Dim nGrupo As Integer, nSubGrupo As Integer, nFabricante As Integer, nFornecedor As Integer
   cCaminho = BuscaDiretorioCPU(Me.hwnd, "Escolher o Caminho")
   If IsNumeric(cbGrupos.BoundText) Then
      nGrupo = CInt(cbGrupos.BoundText)
   End If
   
   If IsNumeric(cbSubGrupos.BoundText) Then
      nSubGrupo = CInt(cbSubGrupos.BoundText)
   End If
      
   If IsNumeric(cbFabricante.BoundText) Then
      nFabricante = CInt(cbFabricante.BoundText)
   End If
   
   If IsNumeric(dcFornecedor.BoundText) Then
      nFornecedor = CInt(dcFornecedor.BoundText)
   End If
   
   If Len(Trim(cCaminho)) > 0 Then
        If GerarArquivosSinc(cCaminho, nGrupo, nSubGrupo, nFabricante, nFornecedor) Then
           MsgBox "Arquivos de sincronismo gerados com sucesso", vbInformation
        End If
   Else
    MsgBox "É necessário informa o local", vbInformation
   End If
   
End If

ChDir cPastaAtual

ChDrive cPastaAtual

Exit Sub
skjdkjsk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdImportarArquivo_Click()
On Error GoTo skjdskjk

Dim cNomeArquivo As String

Dim cPastaAtual As String

cPastaAtual = CurDir

cNomeArquivo = BuscaArquivo(Me, "dadosinv*.din", CurDir, "Arquivos do Coletor", "dadosinv*.din")

ChDir cPastaAtual

ChDrive cPastaAtual

If Len(Trim(cNomeArquivo)) > 0 Then
    Dim nCodigoInvDinnamuS As Integer
    nCodigoInvDinnamuS = ProcessarInventarioColetor(cNomeArquivo)
    If nCodigoInvDinnamuS > 0 Then
        MsgBox "Inventário importando com o código " & nCodigoInvDinnamuS, vbInformation
    Else
        MsgBox "Não foi possível receber o Inventário", vbInformation
    End If

Else
    MsgBox "Não foi informado o arquivo", vbInformation
End If

Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Function ProcessarInventarioColetor(cNomeArquivo As String) As Integer
On Error GoTo adjasdkj

Dim nCodigoInvDinnamuS As Integer
dDaoMB.IniciarTransaction

nCodigoInvDinnamuS = ProcessarInventarioColetor_Acao(cNomeArquivo)
If nCodigoInvDinnamuS > 0 Then
   dDaoMB.GravarTransacao
   
Else
   dDaoMB.DefazerTransacao
End If

ProcessarInventarioColetor = nCodigoInvDinnamuS


Exit Function
adjasdkj:
MsgBox Err.Description

End Function

Function ProcessarInventarioColetor_Acao(cNomeArquivo As String) As Integer
On Error GoTo adjasdkj


ProcessarInventarioColetor_Acao = ProcessarInventarioColetor_DadosInvent(cNomeArquivo)


Exit Function
adjasdkj:
MsgBox Err.Description


End Function

Function ProcessarInventarioColetor_ItensInvent(cNomeDoArquivo As String, nCodigoInventario As Integer, nLoja As Integer) As Boolean
On Error GoTo adjasdkj
Dim nArquivoLivre As Long
Dim vrDados As Variant
Dim nIGChaveuica As Long
Dim nQt As Currency
Dim cCodigoBarra As String
Dim cDescricao As String

nArquivoLivre = FreeFile
    
cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")

Open cNomeDoArquivo For Input As #nArquivoLivre
 
cLetra = " "
nTamanhoArquivo = FileLen(cNomeDoArquivo)
nTotalLido = 0
aNomeArquivoSemCaminho = Split(cNomeDoArquivo, "\")
While Not EOF(nArquivoLivre)
        DoEvents
        Line Input #nArquivoLivre, cLetra
        If Len(Trim(cLetra)) > 0 Then
            vrDados = Split(cLetra, ";")
            nIGChaveuica = vrDados(1)
            nQt = vrDados(2)
            cCodigoBarra = vrDados(3)
            cDescricao = vrDados(4)
        End If
        txtLinha = txtLinha & nQt & " - " & cDescricao & " - " & cCodigoBarra & vbCrLf
        dDaoMB.ExecutaSQL ("insert into itensinvent(idunico,codigoinventario,loja,codigo,descricao,qt,computador,codigobarra) values " & _
        "(" & GerarNovoCodigoTabela(dDaoMB.GetObjetoConexao, "itensinvent") & "," & nCodigoInventario & "," & nLoja & "," & nIGChaveuica & ",'" & cDescricao & "'," & Replace(CStr(nQt), ",", "") & ",1,'" & cCodigoBarra & "')")
        
        
Wend

Close #nArquivoLivre


ProcessarInventarioColetor_ItensInvent = True

Exit Function

adjasdkj:
MsgBox Err.Description

End Function



Function ProcessarInventarioColetor_DadosInvent(cNomeArquivo As String) As Integer
On Error GoTo adjasdkj

Dim nCodigoInvColetor As Integer
Dim nCodigoInvDinnamuS As Integer
Dim dDataInicio As Date
Dim cResponsavel As String
Dim nFilial As Integer
Dim nLoja As Integer
Dim cConteudo As String
Dim vrDados As Variant

cConteudo = LerArquivo(cNomeArquivo)

vrDados = Split(cConteudo, ";")

nCodigoInvColetor = Replace(vrDados(0), "ï»¿", "")
nLoja = vrDados(1)
dDataInicio = CDate(Mid(vrDados(2), 1, Rat(vrDados(2), " ")))
cResponsavel = vrDados(3)
nFilial = vrDados(4)

If dDaoMB.GerarResultSet("select codigo from dadosinvent where CodigoInvColetor=" & nCodigoInvColetor).RecordCount = 0 Then
    nCodigoInvDinnamuS = GerarNovoCodigoTabela(dDaoMB.GetObjetoConexao, "dadosinvent")
    If dDaoMB.ExecutaSQL("insert into dadosinvent(codigo,CodigoInvColetor,loja,filial,datainicio,responsavel,feito) values " & _
                            "(" & nCodigoInvDinnamuS & "," & nCodigoInvColetor & "," & nLoja & "," & nFilial & ",'" & Format(dDataInicio, "mm/dd/yy") & "','" & cResponsavel & "',null)") Then
    
          
        'nCodigoInvDinnamuS = CInt(dDaoMB.GerarResultSet("select codigo from dadosinvent with(nolock) where CodigoInvColetor=" & nCodigoInvColetor)!codigo)
        
        If nCodigoInvDinnamuS > 0 Then
           If Not ProcessarInventarioColetor_ItensInvent(Replace(cNomeArquivo, "dadosinvent", "itensinvent"), nCodigoInvDinnamuS, nLoja) Then Exit Function
        End If
                
        
        ProcessarInventarioColetor_DadosInvent = nCodigoInvDinnamuS
        
    End If
Else
    MsgBox "O inventário [ " & nCodigoInvColetor & " ] já foi importado", vbInformation
End If

Exit Function
adjasdkj:
MsgBox Err.Description

End Function

Private Sub dcFornecedor_LostFocus()
If Len(Trim(dcFornecedor)) = 0 Then
    dcFornecedor = "<< TODOS >>"
End If

End Sub

Private Sub Form_Activate()
If Not InicializarUI() Then
    Unload Me
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub Form_Load()
dDaoMB.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoMB.FechaConexaoUniversal , True
End Sub

Function InicializarUI() As Boolean
On Error GoTo skdswkj

Set cbGrupos.RowSource = dDaoMB.GerarResultSet("select codigo,descricao from grupo where loja = " & RetornaCodigoLojaMatriz & " AND NOT DESCRICAO IS NULL order by descricao")
cbGrupos.BoundColumn = "codigo"
cbGrupos.ListField = "descricao"

Set cbFabricante.RowSource = dDaoMB.GerarResultSet("select codigo,nome from fabricante where loja = " & RetornaCodigoLojaMatriz & " AND NOT NOME IS NULL order by nome")
cbFabricante.ListField = "Nome"
cbFabricante.BoundColumn = "codigo"


Set dcFornecedor.RowSource = dDaoMB.GerarResultSet("select codigo,nome from fornecedores where loja = " & RetornaCodigoLojaMatriz & "AND NOT NOME IS NULL order by nome")
dcFornecedor.ListField = "Nome"
dcFornecedor.BoundColumn = "codigo"

InicializarUI = True
Exit Function
skdswkj:
MsgBox Err.Description
End Function
