VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MsComCtl.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form PlanoDeContas 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Plano de Contas do Caixa"
   ClientHeight    =   5640
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11850
   Icon            =   "PlanoDeContas.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5640
   ScaleWidth      =   11850
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPlano 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Height          =   1320
      Left            =   3960
      TabIndex        =   21
      Top             =   1800
      Visible         =   0   'False
      Width           =   5580
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         Caption         =   "&Cancelar"
         Height          =   510
         Left            =   4335
         TabIndex        =   27
         Top             =   660
         Width           =   1065
      End
      Begin VB.CommandButton FlatBttn1 
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         Caption         =   "&OK"
         Height          =   510
         Left            =   3735
         TabIndex        =   26
         Top             =   660
         Width           =   585
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00404040&
         Caption         =   "Opção de Nível"
         ForeColor       =   &H00FFFFFF&
         Height          =   585
         Left            =   120
         TabIndex        =   23
         Top             =   555
         Width           =   3510
         Begin VB.OptionButton OpNivelSub 
            BackColor       =   &H00404040&
            Caption         =   "Nível Subordinado"
            ForeColor       =   &H00FFFFFF&
            Height          =   225
            Left            =   1635
            TabIndex        =   25
            Top             =   240
            Width           =   1770
         End
         Begin VB.OptionButton opMesmoNivel 
            BackColor       =   &H00404040&
            Caption         =   "Mesmo Nível"
            ForeColor       =   &H00FFFFFF&
            Height          =   225
            Left            =   285
            TabIndex        =   24
            Top             =   240
            Value           =   -1  'True
            Width           =   1950
         End
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "  Plano de Contas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   5400
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Imprimir Plano"
      Height          =   765
      Left            =   3840
      Picture         =   "PlanoDeContas.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   5040
      Picture         =   "PlanoDeContas.frx":298E
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar"
      Height          =   765
      Left            =   2640
      Picture         =   "PlanoDeContas.frx":3590
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar"
      Height          =   765
      Left            =   1440
      Picture         =   "PlanoDeContas.frx":4206
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   255
      Picture         =   "PlanoDeContas.frx":4C7A
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Height          =   4335
      Left            =   80
      TabIndex        =   3
      Top             =   200
      Width           =   6255
      Begin VB.CommandButton cmdSelecionarConta 
         Caption         =   "&Selecionar Contar ->>"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3690
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   3480
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox Text1 
         DataField       =   "origem"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   3
         Left            =   1620
         MaxLength       =   1
         TabIndex        =   12
         Top             =   3360
         Width           =   840
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "tipo"
         DataSource      =   "Plano"
         Height          =   315
         ItemData        =   "PlanoDeContas.frx":5839
         Left            =   1065
         List            =   "PlanoDeContas.frx":5843
         TabIndex        =   10
         Top             =   2400
         Width           =   2505
      End
      Begin VB.TextBox Text1 
         DataField       =   "descricao"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   2
         Left            =   1065
         TabIndex        =   8
         Top             =   1680
         Width           =   5025
      End
      Begin VB.TextBox Text1 
         DataField       =   "conta"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   1
         Left            =   1065
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   960
         Width           =   2205
      End
      Begin VB.TextBox Text1 
         DataField       =   "codigo"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   0
         Left            =   1065
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "( S ) - Sintética"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   14
         Top             =   3240
         Width           =   1230
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "( A ) - Analítica"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   13
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   11
         Top             =   2430
         Width           =   360
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   9
         Top             =   1740
         Width           =   870
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   7
         Top             =   975
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   5
         Top             =   270
         Width           =   585
      End
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   5295
      Left            =   6390
      TabIndex        =   0
      Top             =   270
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   9340
      _Version        =   393217
      Style           =   7
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   9315
      Top             =   750
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PlanoDeContas.frx":5857
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Plano 
      Height          =   330
      Left            =   9840
      Top             =   2760
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from PlanoDeContas where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton command1 
      Caption         =   "Command1"
      Height          =   405
      Left            =   8520
      TabIndex        =   2
      Top             =   3000
      Visible         =   0   'False
      Width           =   1020
   End
   Begin Crystal.CrystalReport relplano 
      Left            =   8880
      Top             =   2640
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "plano.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   75
      TabIndex        =   15
      Top             =   4590
      Width           =   6255
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Estrutura do Plano de Contas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6390
      TabIndex        =   1
      Top             =   0
      Width           =   5265
   End
End
Attribute VB_Name = "PlanoDeContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cForm As String
Public vErroAjuste As Boolean

Public Sub Carrega_Plano_De_Contas()
On Error GoTo AddErr
    
    Dim imgX As ListImage
    Dim nodX As Node
    
    Dim rstPlano As New ADODB.Recordset
    Dim nIndicePai As Integer
    Dim cConta As String
    
    Set rstPlano = cnConexaoUniversal.Execute("select conta,descricao,origem from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY dbo.FormataClassificacaoConta(conta)")
    
 
    With rstPlano
        If .RecordCount > 0 Then
           .MoveFirst
           
           While Not .EOF
                nIndicePai = 0
                For i = 1 To TreeView1.Nodes.Count
                    cConta = Trim(Mid(TreeView1.Nodes(i).Text, 1, InStr(TreeView1.Nodes(i).Text, "-") - 1))
                    If NivelSuperior(!conta) = cConta Then
                       nIndicePai = i
                       Exit For
                    End If
                Next
                cConta = "Conta" & IIf(IsNull(!origem), " ", !origem) & IIf(IsNull(!conta), "", !conta)
                If nIndicePai > 0 Then
                    
                   Set nodX = TreeView1.Nodes.Add(nIndicePai, tvwChild, cConta, Trim(!conta) & " - " & !descricao, 1)
                Else
                   
                   Set nodX = TreeView1.Nodes.Add(, , cConta, Trim(!conta) & " - " & !descricao, 1)
                End If
                .MoveNext
           Wend
        End If
    End With
    
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & "  order by dbo.formataClassificacaoConta(conta)"
    Plano.Refresh

Exit Sub
AddErr:
 
 MsgBox Err.Description
    Resume Next
End Sub

Public Sub Carrega_Plano_Antigo()
On Error GoTo AddErr
    
    Dim imgX As ListImage
    Dim nodX As Node

    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " and not conta is null  order by dbo.FormataClassificacaoConta(conta)"
    Plano.Refresh
    With Plano.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  If Len(Trim(!conta)) = 1 Then
                     Set nodX = TreeView1.Nodes.Add(, , , Trim(!conta) & " - " & !descricao, 1)
                  Else
                      For i = 1 To TreeView1.Nodes.Count
                          cItem = TreeView1.Nodes.Item(i)
                          nPos = InStr(cItem, "-")
                          cPai = Trim(Mid(cItem, 1, nPos - 1))
                          cBusca = NivelSuperior(Trim(!conta))
                          If cPai = cBusca Then
                             Set nodX = TreeView1.Nodes.Add(i, tvwChild, , Trim(!conta) & " - " & !descricao, 1)
                          End If
    
                      Next
                  End If
                .MoveNext
            Wend
         Else
            Exit Sub
         End If
    End With
    
    nodX.EnsureVisible ' Expand tree to show all nodes.
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & "  order by conta"
    Plano.Refresh
    
    cmdAdd.Enabled = False
    cmdUpdate.Enabled = False
    cmdDelete.Enabled = False
    Command2.Enabled = False
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub



Private Sub Check1_GotFocus()
    Check2.Value = 0
End Sub

Private Sub Check2_GotFocus()
    Check1.Value = 0
End Sub



Private Sub Check2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then opMesmoNivel.SetFocus
End Sub

Private Sub cmdSelecionarConta_Click()
On Error GoTo skdjskd

If Plano.Recordset.AbsolutePosition > 0 Then
   If Plano.Recordset.Fields("origem").Value = "A" Then
       aPagar.txtFields(7) = Plano.Recordset.Fields("CONTA").Value
       aPagar.consultarConta
       Unload Me
   Else
       MsgBox "SOMENTE CONTAS ANALÍTICAS PODEM SER ESCOLHIDAS", vbExclamation
     
   End If
End If


Exit Sub
skdjskd:
MsgBox Err.Description
End Sub

Private Sub Command3_Click()
fraPlano.Visible = False
TreeView1.Enabled = True
cmdClose.Enabled = True
Command2.Enabled = True
cmdDelete.Enabled = True
cmdUpdate.Enabled = True
cmdAdd.Enabled = True
Frame1.Enabled = True
End Sub

Private Sub FlatBttn1_Click()
On Error GoTo AddErr

fraPlano.Visible = False
TreeView1.Enabled = True
cmdClose.Enabled = True
Command2.Enabled = True
cmdDelete.Enabled = True
cmdUpdate.Enabled = True
cmdAdd.Enabled = True
Frame1.Enabled = True

    
Dim cTipoContaSelecionada As String
Dim cNovaConta As String
Dim cOrigem As String
Dim cContaSelecionada As String
            
            
If Plano.Recordset.RecordCount > 0 Then
    
    cTipoContaSelecionada = Mid(TreeView1.SelectedItem.Key, 6, 1)
    cContaSelecionada = cTipoContaSelecionada
    If opMesmoNivel.Value = True Then
       cNovaConta = ProximaConta(Right(TreeView1.SelectedItem.Key, Len(TreeView1.SelectedItem.Key) - 6))
    Else
       If Plano.Recordset!origem = "A" Then
          MsgBox "Somente CONTAS SINTÉTICAS , podem possuir contas subordinadas", vbInformation, Me.Caption
          Exit Sub
          
       Else
          cNovaConta = ProximaConta(Right(TreeView1.SelectedItem.Key, Len(TreeView1.SelectedItem.Key) - 6) & ".1")
       End If
    End If
    cOrigem = ""
Else
   cNovaConta = "1"
   cOrigem = "S"
End If
With Plano.Recordset
    .AddNew
    !LOJA = Form1.lojaAtual.Recordset!codigo
    If cOrigem = "" Then
       Text1(3) = ""
    Else
      !origem = cOrigem
    End If
    !conta = cNovaConta
    .Update
End With
nCodProdXX = Plano.Recordset!codigo
Plano.RecordSource = "select * from PlanoDeContas where codigo=" & nCodProdXX & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
Plano.Refresh

Text1(2).SetFocus
 
     
Exit Sub
AddErr:
MsgBox Err.Description
 Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr

If TreeView1.Nodes.Count > 0 Then
        fraPlano.Visible = True
        TreeView1.Enabled = False
        cmdClose.Enabled = False
        Command2.Enabled = False
        cmdDelete.Enabled = False
        cmdUpdate.Enabled = False
        cmdAdd.Enabled = False
        Frame1.Enabled = False
Else
     FlatBttn1_Click
End If
  
Exit Sub
AddErr:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo sksdjksdk

If Plano.Recordset.AbsolutePosition > 0 Then
   If MsgBox("Confirma a exclusão da conta ?", vbYesNo + vbInformation, Me.Caption) = vbYes Then
      If VerificaPosibilidadeExclusaoConta(Plano.Recordset!conta, Form1.lojaAtual.Recordset!codigo) Then
         Plano.Recordset.Delete
         Command1_Click
      End If
   End If
End If

Exit Sub
sksdjksdk:
MsgBox Err.Description
Resume Next
 
End Sub
Function VerificaPosibilidadeExclusaoConta(cConta As String, nLoja As Integer) As Boolean
On Error GoTo dkfdkjk

If cnConexaoUniversal.Execute("select count(*) Total from planodecontas where ltrim(rtrim(conta)) like '" & cConta & ".%' and loja=" & nLoja)!total > 0 Then
   MsgBox "Você não pode excluir conta que possua sub-nível(eis)", vbInformation, Me.Caption
   Exit Function
End If
 
If cnConexaoUniversal.Execute("select count(*) Total from TiposdePagamentos where ltrim(rtrim(grupoforma)) ='" & Plano.Recordset!conta & "' and loja=" & nLoja)!total > 0 Then
   MsgBox "Você não pode excluir conta que esteja atribuida a Forma(s) de pagamento", vbInformation, Me.Caption
   Exit Function
End If
 

VerificaPosibilidadeExclusaoConta = True

Exit Function
dkfdkjk:
MsgBox Err.Description

End Function
Private Sub cmdUpdate_Click()
On Error GoTo sksdjksdk
Dim cContaSelecionada As String
Dim cKey As String
cContaSelecionada = Trim(Text1(1))
cKey = "Conta" & Trim(Text1(3)) & Trim(Text1(1))

If Plano.Recordset.AbsolutePosition > 0 Then
   Plano.Recordset.UpdateBatch adAffectAllChapters
   Plano.Recordset.MoveNext
Else
   Exit Sub
End If

Command1_Click


If Len(Trim(cContaSelecionada)) > 0 Then
   
   Set TreeView1.SelectedItem = TreeView1.Nodes(cKey)
   
   TreeView1.SelectedItem.Selected = True
   Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo & " AND CONTA='" & cContaSelecionada & "'"
   Plano.Refresh
   TreeView1.SetFocus
   
End If
For i = 1 To TreeView1.Nodes.Count
    Debug.Print TreeView1.Nodes(i).Key
Next

Exit Sub
sksdjksdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Text1(3).SetFocus
End If
End Sub

Private Sub Command1_Click()
On Error GoTo SDKJDFKJDF
    
    TreeView1.Nodes.Clear
    TreeView1.ImageList = ImageList1
    
    Plano.RecordSource = ""
    Carrega_Plano_De_Contas
    
Exit Sub
SDKJDFKJDF:
MsgBox Err.Description
Resume Next
End Sub



Function ContaPontos(cContas As String) As Integer
         nPontos = 0
         For i = 1 To Len(cContas)
             cLetra = Mid(cContas, i, 1)
             If cLetra = "." Then
                nPontos = nPontos + 1
             End If
         Next
         ContaPontos = nPontos
End Function

Private Sub Command2_Click()
On Error GoTo sknmfdjkd

LogarRelatorio relplano

relplano.SelectionFormula = "{planodecontas.loja}=" & Form1.lojaAtual.Recordset!codigo
relplano.Action = 1
relplano.RetrieveDataFiles

Exit Sub
sknmfdjkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If


Command1_Click
End Sub


Private Sub Form_Load()
AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub

Private Sub opMesmoNivel_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then FlatBttn1.SetFocus
End Sub

Private Sub OpNivelSub_Click()
If KeyAscii = 13 Then FlatBttn1.SetFocus
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
   If Index <> 3 Then
      SendKeys "{tab}"
   Else
      cmdUpdate.SetFocus
   End If
End If

End Sub

Private Sub Text1_LostFocus(Index As Integer)
If Index = 3 Then
     
   If Trim(UCase(Text1(3))) <> "A" And Trim(UCase(Text1(3))) <> "S" Then
      
      MsgBox "Informação invalida!!!"
      'Text1(3).Locked = False
      Text1(3) = ""
      Text1(3).SetFocus
   End If
End If

End Sub

Private Sub TreeView1_Click()
On Error GoTo sjksdjksd
    Dim cItem As String
   
   cItem = TreeView1.SelectedItem.Text
   If Len(Trim(cItem)) > 0 Then
      AtualizaDetalhes cItem
   End If
Exit Sub
sjksdjksd:
If Err.Number <> 91 Then
    MsgBox Err.Description
Else
    TreeView1.SetFocus
End If
Resume Next
End Sub
Sub AtualizaDetalhes(cConta As String)
On Error GoTo kdjskjdk
   Dim nPos As Integer
   Dim cPai As String
   
   nPos = InStr(cConta, "-")
   cPai = Trim(Mid(cConta, 1, nPos - 1))
   
   Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE CONTA='" & cPai & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
   Plano.Refresh
   
Exit Sub
kdjskjdk:
MsgBox Err.Description
End Sub

Private Sub TreeView1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And cForm = "apagar" Then
  If Text1(3) = "A" Then
     aPagar.txtFields(7) = Text1(1)
     Unload Me
  Else
    MsgBox "Somente contas analíticas são permitidas", vbExclamation
  End If
End If

End Sub

Private Sub TreeView1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo KKDJFKDJ
AtualizaDetalhes TreeView1.SelectedItem.Text
Exit Sub
KKDJFKDJ:
MsgBox Err.Description
End Sub

Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    Set nodX = TreeView1.SelectedItem
    Set TreeView1.DropHighlight = Nothing
End Sub

Private Sub TreeView1_MouseMove _
(Button As Integer, Shift As Integer, X As Single, y As Single)
    If Button = vbLeftButton Then
        indrag = True
    End If
End Sub

Private Sub TreeView1_DragDrop(Source As Control, X As Single, y As Single)
    ' If user didn't move mouse or released it over an invalid area.
    If TreeView1.DropHighlight Is Nothing Then
        indrag = False
        Exit Sub
    Else
        ' Set dragged node's parent property to the target node.
        On Error GoTo checkerror ' To prevent circular errors.

Set nodX.Parent = TreeView1.DropHighlight
        Cls
        Print TreeView1.DropHighlight.Text & _
        " is parent of " & nodX.Text
        ' Release the DropHighlight reference.
        Set TreeView1.DropHighlight = Nothing
        indrag = False
        Exit Sub ' Exit if no errors occured.
    End If
 
checkerror:
    ' Define constants to represent Visual Basic errors code.
    Const CircularError = 35614
    If Err.Number = CircularError Then
        Dim msg As String
        msg = "A node can't be made a child of its own children."

' Display the message box with an exclamation mark icon
        ' and with OK and Cancel buttons.
        If MsgBox(msg, vbExclamation & vbOKCancel) = vbOK Then
            ' Release the DropHighlight reference.
            indrag = False
            Set TreeView1.DropHighlight = Nothing
            Exit Sub
        End If
    End If
End Sub

Private Sub TreeView1_DragOver(Source As Control, X As Single, y As Single, State As Integer)
    Set TreeView1.DropHighlight = TreeView1.HitTest(X, y)
End Sub

Function ProximaConta(cConta As String) As String
On Error GoTo skdjskj
Dim cProximaConta As String
Dim cStringSQL As String
Dim cStringTMP As String
cStringSQL = "select max(dbo.formataClassificacaoConta(Conta)) MaiorConta " & _
                                         "From PlanoDeContas " & _
                                         "where loja=" & Form1.lojaAtual.Recordset!codigo & " and " & _
                                          IIf(cConta Like "*.*", _
                                         "ltrim(rtrim(Conta)) like '" & NivelSuperior(cConta) & ".%' ", _
                                         "NOT CONTA LIKE '%.%' ")

Dim rstPlano As New ADODB.Recordset
Set rstPlano = cnConexaoUniversal.Execute(cStringSQL)

With rstPlano
     If Not IsNull(!MaiorConta) Then
         cStringTMP = CStr(!MaiorConta)
         cProximaConta = Val(Mid(cStringTMP, Rat(cStringTMP, ".") + 1, Len(cStringTMP) - Rat(cStringTMP, ".") + 1)) + 1
         If cConta Like "*.*" Then
            cProximaConta = NivelSuperior(cConta) & "." & cProximaConta
         End If
     Else
         cProximaConta = cConta
     End If
End With



ProximaConta = cProximaConta

Exit Function
skdjskj:
MsgBox Err.Description
End Function
