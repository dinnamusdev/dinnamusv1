VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmNotaFiscalEletronica_CCe 
   BorderStyle     =   0  'None
   Caption         =   "Nota Fiscal Eletrônica - CCe"
   ClientHeight    =   7620
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8265
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   8265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      Height          =   315
      Left            =   7485
      TabIndex        =   11
      Top             =   0
      Width           =   750
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0E0E0&
      Height          =   2925
      Left            =   3435
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   7
      Text            =   "frmNotaFiscalEletronica_CCe.frx":0000
      Top             =   630
      Width           =   4785
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4050
      Left            =   0
      TabIndex        =   3
      Top             =   3555
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   7144
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Enviar CC-e "
      TabPicture(0)   =   "frmNotaFiscalEletronica_CCe.frx":0224
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdEnviarCCe"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "txtCorrecao"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      TabCaption(1)   =   "CC-e Enviadas"
      TabPicture(1)   =   "frmNotaFiscalEletronica_CCe.frx":0240
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "dbgCCeEnviadas"
      Tab(1).Control(1)=   "cmdImprimirCartaCorrecao"
      Tab(1).ControlCount=   2
      Begin VB.CommandButton cmdImprimirCartaCorrecao 
         Caption         =   "&Imprimir"
         Height          =   555
         Left            =   -68160
         TabIndex        =   12
         Top             =   3435
         Width           =   1320
      End
      Begin VB.Frame Frame1 
         Caption         =   "NFE GERADORA DO EVENTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   90
         TabIndex        =   8
         Top             =   405
         Width           =   8040
         Begin Crystal.CrystalReport VISAO 
            Left            =   7335
            Top             =   600
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            ReportFileName  =   "NFE_CCe.rpt"
            WindowTitle     =   "Comprovante CC-e"
            WindowState     =   2
            PrintFileLinesPerPage=   60
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin VB.TextBox txtDadosNota 
            BackColor       =   &H00E0E0E0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1155
            Left            =   60
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   1  'Horizontal
            TabIndex        =   9
            Top             =   270
            Width           =   7920
         End
      End
      Begin VB.TextBox txtCorrecao 
         Height          =   1170
         Left            =   90
         MaxLength       =   1000
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   0
         Top             =   2250
         Width           =   6630
      End
      Begin VB.CommandButton cmdEnviarCCe 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Enviar CC-e"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1230
         Left            =   6735
         Picture         =   "frmNotaFiscalEletronica_CCe.frx":025C
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   2250
         Width           =   1365
      End
      Begin MSDataGridLib.DataGrid dbgCCeEnviadas 
         Height          =   2910
         Left            =   -74925
         TabIndex        =   4
         Top             =   480
         Width           =   8010
         _ExtentX        =   14129
         _ExtentY        =   5133
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "DataHoraEvento"
            Caption         =   "Data do Evento"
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
            DataField       =   "xCorrecao"
            Caption         =   "Correção"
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
            DataField       =   "protocolo"
            Caption         =   "Protocolo Autorização"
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
            DataField       =   "DataRec"
            Caption         =   "Data Hora Autorização"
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
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2459,906
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1725,165
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1739,906
            EndProperty
         EndProperty
      End
      Begin VB.Label Label4 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   $"frmNotaFiscalEletronica_CCe.frx":0635
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   90
         TabIndex        =   6
         Top             =   3510
         Width           =   8055
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TEXTO DA CARTA DE CORREÇÃO ( 15-1000 caracteres )"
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
         Left            =   90
         TabIndex        =   5
         Top             =   1935
         Width           =   8040
      End
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "CARTA DE CORREÇÃO ELETRÔNICA - CC-e"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   7455
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "ORIENTAÇÕES LEGAIS"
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
      Left            =   3435
      TabIndex        =   2
      Top             =   345
      Width           =   4785
   End
   Begin VB.Image Image1 
      Height          =   3285
      Left            =   0
      Picture         =   "frmNotaFiscalEletronica_CCe.frx":06E6
      Stretch         =   -1  'True
      Top             =   255
      Width           =   3435
   End
End
Attribute VB_Name = "frmNotaFiscalEletronica_CCe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public versao_layout As String
Public bFormActive As Boolean
Public nCodigoNFeCCe As Double
Public cChaveAcesso As String
Public cnf As String
Public cCliente As String

Private Sub cmdEnviarCCe_Click()
On Error GoTo dksjdkjs

If Len(Trim(txtCorrecao)) < 15 Or Len(Trim(txtCorrecao)) > 1000 Then
    MsgBox "O tamanho do campo de correção deve estar entre 15-1000", vbExclamation
    Exit Sub
End If

If MsgBox("Confirma o envio a CC-e para a NFE escolhida?", vbQuestion + vbYesNo) = vbYes Then
   Dim nIdCCe As Double
   nIdCCe = EnviarCCe(nCodigoNFeCCe, cChaveAcesso, txtCorrecao, versao_layout)
   If nIdCCe > 0 Then
      If MsgBox("CC-e ENVIADA COM SUCESSO. " & vbCrLf & vbCrLf & "DESEJA IMPRIMIR A CARTA DE CORREÇÃO ?", vbQuestion + vbYesNo, "CC-e Autorizada") = vbYes Then
         'getDaoNFE.IniciarTransaction
         ImprimirCartaCorrecao nIdCCe
      End If
      frmNotaFiscalEletronica.bTrxAberta = False
      cmdFechar_Click
   Else
     MsgBox "CC-e NÃO FOI ENVIADA", vbExclamation
     IniciarDbgCCe nCodigoNFeCCe
   End If
End If




Exit Sub
dksjdkjs:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Me.Hide
bFormActive = False
frmNotaFiscalEletronica.Show
frmNotaFiscalEletronica.cmdCAncelar_Click

End Sub

Private Sub cmdImprimirCartaCorrecao_Click()
On Error GoTo sdksjdksj

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgCCeEnviadas.DataSource
If rstTmp.AbsolutePosition > 0 Then
    ImprimirCartaCorrecao rstTmp.Fields("id").Value
End If

Exit Sub
sdksjdksj:
MsgBox Err.Description

End Sub
Private Sub ImprimirCartaCorrecao(nIdCCe As Double)
On Error GoTo sdksjdksj

LogarRelatorio VISAO
VISAO.ParameterFields(0) = "CodigoIDCCe;" & nIdCCe & ";True"
VISAO.Action = 1

Exit Sub
sdksjdksj:
MsgBox Err.Description

End Sub

Private Sub dbgCCeEnviadas_DblClick()
On Error GoTo sdksjdksj


Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgCCeEnviadas.DataSource
If rstTmp.AbsolutePosition > 0 Then
    MsgBox rstTmp.Fields("xCorrecao").Value, vbInformation, "Texto da Carta de Correção"
End If

Exit Sub
sdksjdksj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not IniciarUI Then cmdFechar_Click
End Sub


Function IniciarUI() As Boolean
On Error GoTo adasds

If Not bFormActive Then

    txtDadosNota = "Chave :" & cChaveAcesso & " - NF: " & cnf & vbCrLf & "CLIENTE : " & cCliente
    
    If Not IniciarDbgCCe(nCodigoNFeCCe) Then Unload Me
    
    txtCorrecao = ""
    txtCorrecao.SetFocus
    bFormActive = True
    
End If
IniciarUI = True

Exit Function
adasds:
MsgBox Err.Description
End Function


Function IniciarDbgCCe(nCodigoNFE As Double) As Boolean
On Error GoTo adasds


Set dbgCCeEnviadas.DataSource = getDao.GerarResultSet("SELECT * FROM NFE_CartaCorrecao where not protocolo is null and codigonfe=" & nCodigoNFE)



IniciarDbgCCe = True

Exit Function
adasds:
MsgBox Err.Description

End Function

Function EnviarCCe(nCodigoNFE As Double, cChaveDEAcessoCCe As String, txtCorrecao As String, versao As String) As Double
On Error GoTo adasds

Dim cSQL As String
Dim nIDNfeCCe As Double
nIDNfeCCe = getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao, "NFE_CartaCorrecao")
cSQL = "insert into NFE_CartaCorrecao(id,codigonfe,xcorrecao,datahoraevento) values " & _
"(" & nIDNfeCCe & "," & nCodigoNFE & _
",'" & txtCorrecao & "',getdate())"

If Not getDao.ExecutaSQL(cSQL) Then
   MsgBox "Não foi possível registrar a correção", vbExclamation
   Exit Function
End If

EnviarCCe = EnviarCCe_ProcessarEvento(nIDNfeCCe, cChaveDEAcessoCCe, txtCorrecao, versao)

Exit Function
adasds:
MsgBox Err.Description

End Function

Function EnviarCCe_ProcessarEvento(nCodigoNFeCCe As Double, cChaveDEAcessoCCe As String, txtCorrecao As String, versao As String) As Double
On Error GoTo adasds

Dim cLocal As String
Dim cNomeArquivoCCe As String
cLocal = CurDir & "\iNFE\temp"

cNomeArquivoCCe = nfeDinnamus.GerarArquivoXML_CCe_NotaFiscal(nCodigoNFeCCe, cLocal, cChaveDEAcessoCCe)
If Len(Trim(cNomeArquivoCCe)) > 0 Then
    If Len(Trim(Dir(cNomeArquivoCCe))) = 0 Then
        MsgBox "Não foi possível gerar o arquivo xml da CCe", vbExclamation
        Exit Function
    End If
Else
    MsgBox "Não foi possível gerar o arquivo xml da CCe", vbExclamation
    Exit Function
End If


Dim arRetorno As Variant
Dim cRetorno As String

cRetorno = NFE_EnviarCartaCorrecao(nCodigoNFeCCe, cNomeArquivoCCe, versao)

arRetorno = Split(cRetorno, "|")

If UBound(arRetorno) > 0 Then
   If arRetorno(0) <> "135" Then
      MsgBox arRetorno(1), vbExclamation, "Carta de Correção Não autorizada"
   Else
      MsgBox "Procolo de Autorização do Evento : " & CStr(arRetorno(2)) & vbCrLf & "Data/Hora Rec : " & CDate(Replace(Left(arRetorno(3), 19), "T", " ")), vbInformation, "Carta de Correção Autorizada"
      
      NFE_Cancelar_GravarDadosCartaCorrecao nCodigoNFeCCe, CStr(arRetorno(2)), CDate(Replace(Left(arRetorno(3), 19), "T", " "))
      
      EnviarCCe_ProcessarEvento = nCodigoNFeCCe
      
   End If
End If

'EnviarCCe_ProcessarEvento = True

Exit Function
adasds:
MsgBox Err.Description

End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Unload(Cancel As Integer)
frmNotaFiscalEletronica.Show 1
End Sub
