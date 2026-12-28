VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmEscolhaBancoPrincipal 
   BorderStyle     =   0  'None
   ClientHeight    =   8205
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9930
   BeginProperty Font 
      Name            =   "Small Fonts"
      Size            =   6.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   ScaleHeight     =   8205
   ScaleWidth      =   9930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCriaBanco 
      Caption         =   "Novo &Banco de Dados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   7275
      TabIndex        =   7
      Top             =   525
      Visible         =   0   'False
      Width           =   2475
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   2430
      Top             =   3045
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   150
      ImageHeight     =   137
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   5
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEscolhaBancoPrincipal.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEscolhaBancoPrincipal.frx":1B59
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEscolhaBancoPrincipal.frx":361B
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEscolhaBancoPrincipal.frx":7664
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEscolhaBancoPrincipal.frx":846E
            Key             =   ""
         EndProperty
      EndProperty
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
      Height          =   570
      Left            =   5205
      TabIndex        =   6
      Top             =   7500
      Width           =   1260
   End
   Begin VB.CommandButton cmdEntrar 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   3420
      TabIndex        =   3
      Top             =   7500
      Width           =   1260
   End
   Begin MSComctlLib.ListView lvBanco 
      Height          =   6555
      Left            =   -30
      TabIndex        =   2
      Top             =   840
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   11562
      Arrange         =   2
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      Icons           =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   2
         Object.Width           =   2540
      EndProperty
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   45
      Left            =   2655
      TabIndex        =   1
      Top             =   2565
      Width           =   45
      _ExtentX        =   79
      _ExtentY        =   79
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Servidor Central Dinnamus 1.0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   60
      TabIndex        =   5
      Top             =   60
      Width           =   3675
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Selecione o Banco de Dados."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   330
      Left            =   0
      TabIndex        =   4
      Top             =   60
      Width           =   3675
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Selecione o Banco de Dados."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   75
      TabIndex        =   0
      Top             =   645
      Width           =   3675
   End
   Begin VB.Image Image1 
      Height          =   525
      Left            =   -90
      Picture         =   "frmEscolhaBancoPrincipal.frx":A178
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   9855
   End
End
Attribute VB_Name = "frmEscolhaBancoPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cModo As String
Private ddaoDinnamus As New ADODB.Connection

Function SetarVariaveis_Globais_ServidorCentral(cBancoLoja As String)
On Error GoTo skdjksj

Dim vrDados As Variant
Dim vrDados2 As Variant
vrDados = Split(cBancoLoja, vbCrLf)

cBancoDinnamus = vrDados(0)

vrDados2 = Split(vrDados(1), "-")

nLojaAtualBancoDinnamus = vrDados2(0)
cNomeLojaAtualBancoDinnamus = vrDados2(1)

Exit Function
skdjksj:
MsgBox Err.Description
End Function

Private Sub cmdEntrar_Click()
On Error GoTo skdjskjk

If Len(Trim(lvBanco.SelectedItem)) > 0 Then
   SetarVariaveis_Globais_ServidorCentral lvBanco.SelectedItem
   Unload Me
End If

Exit Sub

skdjskjk:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub cmdCriaBanco_Click()

On Error GoTo skdjskdjk

Dim cNomeBanco As String

cNomeBanco = InputBox("Digite o nome do Banco", "Novo Banco de Dados")

If Len(Trim(cNomeBanco)) > 0 Then

    For i = 1 To lvBanco.ListItems.Count
        vrNomeBanco = Split(lvBanco.ListItems.Item(i), vbCrLf)
        If UCase(Trim(vrNomeBanco(0))) = UCase(Trim(cNomeBanco)) Then
           MsgBox "O Nome informado já esta sendo utilizado por outro Banco de dados", vbInformation
           Exit Sub
        End If
    Next
    If CriarBanco(cNomeBanco) Then
        Form_Load
        MsgBox "Banco de dados criado com sucesso!!!!", vbInformation
    Else
        MsgBox "Não foi possível cria o banco de dados !!!!", vbInformation
    End If

Else
    MsgBox "Informe um nome para o banco de dados", vbInformation
End If



Exit Sub
skdjskdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo dkfjdkk
            ddaoDinnamus.CursorLocation = adUseClient
            If ddaoDinnamus.State <> 1 Then
              Dim cnxConexao As String
              cnxConexao = StringConexaoPadrao()
              ddaoDinnamus.Open cnxConexao
            End If
            Inicializa_UI
Exit Sub
dkfjdkk:
MsgBox Err.Description
Resume Next
End Sub

Function Inicializa_UI() As Boolean
On Error GoTo djskdjks

Dim clDadosDaLoja As Collection
Dim clListaBancos As Collection
Dim cNomeBanco As String
Set clListaBancos = ListaBancos()
lvBanco.ListItems.Clear
For i = 1 To clListaBancos.Count
    cNomeBanco = clListaBancos(i)
    Set clDadosDaLoja = VerificarLojaAtual(cNomeBanco)
    If clDadosDaLoja.Count > 0 Then
        lvBanco.ListItems.Add i, , cNomeBanco & vbCrLf & clDadosDaLoja.Item(1), 1
    End If
    
Next
lvBanco.SelectedItem.Selected = True

If cModo = "BACKUP" Then
   cmdCriaBanco.Visible = True
End If

Inicializa_UI = True
Exit Function
djskdjks:
MsgBox Err.Description
Resume Next
End Function
Function VerificarLojaAtual(cNomeBanco As String) As Collection
On Error GoTo sdjskjdks
Dim clDados As New Collection
Dim rstTmp As ADODB.Recordset
Dim cnConn As New ADODB.Connection
Dim nLojaAtual As Integer
Dim cNomeLoja As String

cnConn.CursorLocation = adUseClient
cnConn.Open Replace(ddaoDinnamus.ConnectionString, "Initial Catalog=PRINCIPAL", "Initial Catalog=" & cNomeBanco)

If cnConn.Execute("select * from sysobjects where UPPER(name)='USUARIO'").RecordCount > 0 Then
    Set rstTmp = cnConn.Execute("select   top 1 loja_trabalho , lojas.nome  From usuario inner join Lojas on lojas.codigo=usuario.loja_trabalho  group  by loja_trabalho,lojas.nome ORDER BY COUNT(USUARIO.CODIGO) DESC")
    With rstTmp
         If .RecordCount > 0 Then
            cNomeLoja = Trim(Str(!loja_trabalho)) & "-" & !Nome
            clDados.Add cNomeLoja
         End If
    End With
Else
    clDados.Add " 0 - BANCO VAZIO"
End If

cnConn.Close


Set cnConn = Nothing

Set VerificarLojaAtual = clDados


Exit Function
sdjskjdks:
MsgBox Err.Description

End Function
Function ListaBancos() As Collection
On Error GoTo kjskdjsk
Dim cUsuarioServ   As String
cUsuarioServ = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")
Dim clListaBancos As New Collection
Dim rstBancos As ADODB.Recordset
Dim cNomeBanco As String

Set rstBancos = ddaoDinnamus.Execute("sp_helplogins")

Set rstBancos = rstBancos.NextRecordset()

With rstBancos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
        
                  If !LoginName = cUsuarioServ And !UserName = "Usuario_DinnamuS" Then
                     cNomeBanco = !dbname
                     clListaBancos.Add cNomeBanco
                  End If
        
                  .MoveNext
                  
        Wend
     End If
     
End With

Set ListaBancos = clListaBancos


Exit Function
kjskdjsk:
MsgBox Err.Description
'Resume Next
End Function

Private Sub Form_Unload(Cancel As Integer)
ddaoDinnamus.Close
Set ddaoDinnamus = Nothing
End Sub


Function StringConexaoPadrao() As String
On Error GoTo kjskdj
Dim cStringConect  As String
Dim vSource  As String
Dim vCatalog  As String
Dim vID  As String
Dim vPassword  As String

vSource = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Config", "Serv1")
vCatalog = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Banco")
vID = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Login")
vPassword = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Senha")
If vCatalog <> "PRINCIPAL" Then
   vCatalog = "PRINCIPAL"
End If

cStringConect = "Provider=SQLOLEDB.1;Password=" & vPassword & _
                    ";Persist Security Info=True;User ID=" & vID & _
                    ";Initial Catalog=" & vCatalog & _
                    ";Data Source=" & vSource
                    
StringConexaoPadrao = cStringConect

Exit Function
kjskdj:
MsgBox Err.Description
End Function


Function CriarBanco(cNomeBanco As String) As Boolean
On Error GoTo sdkjskdjk
Dim bRetorno As Boolean
Dim cLocal As String
Dim cStringSQL As String
cLocal = BuscaDiretorioCPU(Me.hWnd, "Selecione o local onde deseja criar o banco de dados")

If Len(Trim(cLocal)) > 0 Then
   
   cStringSQL = ScriptCriacaoBanco(cNomeBanco, cLocal)
   
   bRetorno = CriaBanco_SQL(cStringSQL, cNomeBanco)
   
   RedefineDefinirLogin (cNomeBanco)
   
Else
    MsgBox "Não foi informado um local válido para a criação do banco de dados", vbInformation
End If

CriarBanco = bRetorno


Exit Function
sdkjskdjk:
MsgBox Err.Description


End Function
Function CriaBanco_SQL(cString As String, cNomeBanco As String) As Boolean
On Error GoTo sdjksjh


ddaoDinnamus.Execute cString

cString = "use " & cNomeBanco

 ddaoDinnamus.Execute cString

cString = "sp_changedbowner 'sa' "

ddaoDinnamus.Execute cString

CriaBanco_SQL = True

Exit Function
sdjksjh:
MsgBox Err.Description


End Function
Function ScriptCriacaoBanco(cNomeBanco As String, cNomeLocal As String) As String
On Error GoTo kjskdjs

Dim cStringSQL As String

cStringSQL = "CREATE DATABASE <<BANCO>> " & _
"ON " & _
"( NAME = 'principal_Data'," & _
"   FILENAME = '<<LOCAL>>\<<BANCO>>.mdf'," & _
"   SIZE = 5," & _
"   FILEGROWTH = 5 )" & _
"LOG ON" & _
"( NAME = 'principal_Log'," & _
"   FILENAME = '<<LOCAL>>\<<BANCO>>.ldf'," & _
"   SIZE = 5MB," & _
"   FILEGROWTH = 5MB )"
'Seta o Local
cStringSQL = Replace(cStringSQL, "<<LOCAL>>", cNomeLocal)

'Seta o Banco
cStringSQL = Replace(cStringSQL, "<<BANCO>>", cNomeBanco)

ScriptCriacaoBanco = cStringSQL

Exit Function
kjskdjs:
MsgBox Err.Description
End Function

Private Sub lvBanco_DblClick()
            cmdEntrar_Click
End Sub

Private Sub lvBanco_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdEntrar_Click
End Sub
