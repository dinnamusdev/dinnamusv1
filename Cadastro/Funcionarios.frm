VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmFuncionarios 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Funcionários"
   ClientHeight    =   8805
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7485
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8805
   ScaleWidth      =   7485
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Dados do Funcionário"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8700
      Left            =   45
      TabIndex        =   23
      Top             =   45
      Width           =   7380
      Begin VB.TextBox NomeLoja 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   3030
         Locked          =   -1  'True
         TabIndex        =   54
         Top             =   345
         Width           =   4215
      End
      Begin VB.TextBox txtLoja 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2355
         Locked          =   -1  'True
         TabIndex        =   52
         Top             =   345
         Width           =   660
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00DDECEE&
         Height          =   960
         Left            =   150
         TabIndex        =   48
         Top             =   7635
         Width           =   7125
         Begin VB.CommandButton cmdFechar 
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
            Height          =   540
            Left            =   5370
            TabIndex        =   22
            Top             =   225
            Width           =   1590
         End
         Begin VB.CommandButton cmdgravar 
            Caption         =   "&Gravar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   540
            Left            =   285
            TabIndex        =   21
            Top             =   240
            Width           =   1590
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00DDECEE&
         Caption         =   "Dados Profisionais"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3465
         Left            =   150
         TabIndex        =   37
         Top             =   4170
         Width           =   7110
         Begin VB.CommandButton Command1 
            Caption         =   "..."
            Height          =   315
            Left            =   6555
            TabIndex        =   50
            Top             =   1335
            Width           =   375
         End
         Begin VB.CommandButton cmdAddCargo 
            Caption         =   "..."
            Height          =   315
            Left            =   6540
            TabIndex        =   49
            Top             =   870
            Width           =   375
         End
         Begin MSDataListLib.DataCombo dcCargo 
            Height          =   315
            Left            =   3150
            TabIndex        =   15
            Top             =   870
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Style           =   2
            Text            =   ""
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00DDECEE&
            Caption         =   "Demissão"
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
            Left            =   75
            TabIndex        =   43
            Top             =   2115
            Width           =   6870
            Begin VB.TextBox txtMotivo 
               Appearance      =   0  'Flat
               Height          =   345
               Left            =   1110
               TabIndex        =   20
               Top             =   750
               Width           =   5610
            End
            Begin MSMask.MaskEdBox mskDataSaida 
               Height          =   315
               Left            =   1125
               TabIndex        =   19
               Top             =   300
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin VB.Label Label19 
               BackColor       =   &H00DDECEE&
               Caption         =   "Motivo"
               Height          =   255
               Left            =   135
               TabIndex        =   45
               Top             =   825
               Width           =   675
            End
            Begin VB.Label Label18 
               BackColor       =   &H00DDECEE&
               Caption         =   "Data Saída."
               Height          =   255
               Left            =   135
               TabIndex        =   44
               Top             =   360
               Width           =   1215
            End
         End
         Begin MSMask.MaskEdBox mskCPF 
            Height          =   315
            Left            =   1125
            TabIndex        =   11
            Top             =   390
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskRG 
            Height          =   315
            Left            =   3150
            TabIndex        =   12
            Top             =   375
            Width           =   1380
            _ExtentX        =   2434
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskCTPS 
            Height          =   315
            Left            =   5100
            TabIndex        =   13
            Top             =   360
            Width           =   1845
            _ExtentX        =   3254
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskPis 
            Height          =   315
            Left            =   1125
            TabIndex        =   14
            Top             =   840
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDataAdm 
            Height          =   315
            Left            =   1125
            TabIndex        =   16
            Top             =   1320
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yyyy"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskSalario 
            Height          =   315
            Left            =   1110
            TabIndex        =   18
            Top             =   1755
            Width           =   1485
            _ExtentX        =   2619
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo dcDepto 
            Height          =   315
            Left            =   3165
            TabIndex        =   17
            Top             =   1335
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Style           =   2
            Text            =   ""
         End
         Begin VB.Label Label22 
            BackColor       =   &H00DDECEE&
            Caption         =   "Depto"
            Height          =   255
            Left            =   2685
            TabIndex        =   51
            Top             =   1380
            Width           =   510
         End
         Begin VB.Label Label21 
            BackColor       =   &H00DDECEE&
            Caption         =   "Salário"
            Height          =   255
            Left            =   120
            TabIndex        =   47
            Top             =   1785
            Width           =   1215
         End
         Begin VB.Label Label20 
            BackColor       =   &H00DDECEE&
            Caption         =   "Cargo"
            Height          =   255
            Left            =   2670
            TabIndex        =   46
            Top             =   915
            Width           =   510
         End
         Begin VB.Label Label17 
            BackColor       =   &H00DDECEE&
            Caption         =   "Data Adm."
            Height          =   255
            Left            =   135
            TabIndex        =   42
            Top             =   1380
            Width           =   1215
         End
         Begin VB.Label Label16 
            BackColor       =   &H00DDECEE&
            Caption         =   "PIS"
            Height          =   255
            Left            =   165
            TabIndex        =   41
            Top             =   900
            Width           =   510
         End
         Begin VB.Label Label15 
            BackColor       =   &H00DDECEE&
            Caption         =   "CTPS"
            Height          =   255
            Left            =   4620
            TabIndex        =   40
            Top             =   420
            Width           =   510
         End
         Begin VB.Label Label14 
            BackColor       =   &H00DDECEE&
            Caption         =   "RG"
            Height          =   255
            Left            =   2685
            TabIndex        =   39
            Top             =   435
            Width           =   510
         End
         Begin VB.Label Label13 
            BackColor       =   &H00DDECEE&
            Caption         =   "CPF"
            Height          =   255
            Left            =   135
            TabIndex        =   38
            Top             =   450
            Width           =   1215
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Dados Pessoais"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1350
         Left            =   150
         TabIndex        =   32
         Top             =   2745
         Width           =   7110
         Begin VB.ComboBox cbEstadoCivil 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "Funcionarios.frx":0000
            Left            =   1170
            List            =   "Funcionarios.frx":000D
            TabIndex        =   9
            Top             =   795
            Width           =   1305
         End
         Begin MSMask.MaskEdBox mskDataNasc 
            Height          =   315
            Left            =   1170
            TabIndex        =   8
            Top             =   330
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yyyy"
            PromptChar      =   "_"
         End
         Begin VB.TextBox txtConjuge 
            Appearance      =   0  'Flat
            Height          =   345
            Left            =   3345
            TabIndex        =   10
            Top             =   765
            Width           =   3630
         End
         Begin VB.Label Label12 
            BackColor       =   &H00DDECEE&
            Caption         =   "Conjuge"
            Height          =   255
            Left            =   2535
            TabIndex        =   36
            Top             =   825
            Width           =   1215
         End
         Begin VB.Label Label11 
            BackColor       =   &H00DDECEE&
            Caption         =   "Estado Civil"
            Height          =   255
            Left            =   135
            TabIndex        =   35
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label10 
            BackColor       =   &H00DDECEE&
            Caption         =   "Data Nasc."
            Height          =   300
            Left            =   150
            TabIndex        =   34
            Top             =   390
            Width           =   1215
         End
         Begin VB.Label Label9 
            Height          =   255
            Left            =   210
            TabIndex        =   33
            Top             =   420
            Width           =   735
         End
      End
      Begin VB.TextBox txtEmail 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   3465
         TabIndex        =   7
         Top             =   2295
         Width           =   3795
      End
      Begin VB.TextBox txtFone 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   855
         TabIndex        =   6
         Top             =   2280
         Width           =   1920
      End
      Begin VB.TextBox txtCep 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   5580
         TabIndex        =   5
         Top             =   1770
         Width           =   1665
      End
      Begin VB.TextBox txtCidade 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   3465
         TabIndex        =   4
         Top             =   1770
         Width           =   1665
      End
      Begin VB.TextBox txtBairro 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   855
         TabIndex        =   3
         Top             =   1770
         Width           =   1920
      End
      Begin VB.TextBox txtEndereco 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   855
         TabIndex        =   2
         Top             =   1275
         Width           =   6390
      End
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   855
         TabIndex        =   1
         Top             =   795
         Width           =   6390
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   855
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   1005
      End
      Begin VB.Label Label23 
         BackColor       =   &H00DDECEE&
         Caption         =   "Loja"
         Height          =   255
         Left            =   1905
         TabIndex        =   53
         Top             =   405
         Width           =   735
      End
      Begin VB.Label Label8 
         BackColor       =   &H00DDECEE&
         Caption         =   "Email"
         Height          =   255
         Left            =   2910
         TabIndex        =   31
         Top             =   2340
         Width           =   735
      End
      Begin VB.Label Label7 
         BackColor       =   &H00DDECEE&
         Caption         =   "Fone"
         Height          =   255
         Left            =   105
         TabIndex        =   30
         Top             =   2340
         Width           =   735
      End
      Begin VB.Label Label6 
         BackColor       =   &H00DDECEE&
         Caption         =   "Cep"
         Height          =   255
         Left            =   5190
         TabIndex        =   29
         Top             =   1830
         Width           =   705
      End
      Begin VB.Label Label5 
         BackColor       =   &H00DDECEE&
         Caption         =   "Cidade"
         Height          =   255
         Left            =   2895
         TabIndex        =   28
         Top             =   1830
         Width           =   735
      End
      Begin VB.Label Label4 
         BackColor       =   &H00DDECEE&
         Caption         =   "Bairro"
         Height          =   255
         Left            =   105
         TabIndex        =   27
         Top             =   1830
         Width           =   735
      End
      Begin VB.Label Label3 
         BackColor       =   &H00DDECEE&
         Caption         =   "Endereço"
         Height          =   255
         Left            =   105
         TabIndex        =   26
         Top             =   1335
         Width           =   735
      End
      Begin VB.Label Label2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Nome"
         Height          =   255
         Left            =   120
         TabIndex        =   25
         Top             =   855
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Codigo"
         Height          =   255
         Left            =   105
         TabIndex        =   24
         Top             =   420
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmFuncionarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bIgnorarFormActive As Boolean
Public dDao As DAO_DinnamuS.conexao
Public fldDadosFuncionario As Fields
Public cOperacao As String

Private Sub cmdAddCargo_Click()
Set frmCargos.dDao = dDao
frmCargos.Show 1
InicializarCbCargos
End Sub

Private Sub cmdFechar_Click()
Me.Hide
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdjsj

  
If Not PersistirFuncionario(cOperacao) Then
   MsgBox "Não foi possível realizar a operação", vbInformation
Else
   MsgBox "Operação realizada com sucesso", vbInformation
   Me.Hide
   Limpar
End If

Exit Sub
skdjsj:
MsgBox Err.Description
End Sub
Function PersistirFuncionario(cOperacao As String) As Boolean
On Error GoTo skdjskj

If Len(Trim(txtNome)) = 0 Then
   MsgBox "Informe o nome do funcionario", vbInformation
   Exit Function
End If

Dim cStringSQL As String
Dim bRetorno As Boolean

AtualizarFields

If cOperacao = "Insert" Then
   cStringSQL = MontaStringInsert(fldDadosFuncionario, "funcionario", "Codigo")
Else
   cStringSQL = MontaStringUpdate(fldDadosFuncionario, "Funcionario", "Codigo", txtCodigo)
End If

If Len(Trim(cStringSQL)) > 0 Then
   dDao.IniciarTransaction
   
   If dDao.ExecutaSQL(cStringSQL) Then
      dDao.GravarTransacao
      bRetorno = True
   Else
      dDao.DefazerTransacao
   End If
   
End If


PersistirFuncionario = bRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub Command1_Click()

Set frmDepto.dDao = dDao
frmDepto.Show 1
InicializarCbDepto

End Sub

Private Sub Form_Activate()
If Not bIgnorarFormActive Then

    If Not InicializaUI(cOperacao) Then
       MsgBox "Não pode inicializar a UI", vbInformation
       Unload Me
    End If
    txtNome.SetFocus
    
    If cOperacao = "Insert" Then
       Limpar
    End If
    
    bIgnorarFormActive = True
Else
    bIgnorarFormActive = True
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Function InicializaUI(cOperacao As String) As Boolean
On Error GoTo sdjsj
Dim cMasc As String


If Not InicializarCbCargos Then Exit Function

If Not InicializarCbDepto Then Exit Function
If cOperacao = "Update" Then
    For Each c In Me.Controls
        If TypeOf c Is TextBox Then
           
           If c.Name Like "*txt*" Then
              c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "txt", ""))), "", fldDadosFuncionario(Replace(c.Name, "txt", "")))
            End If
        ElseIf TypeOf c Is MaskEdBox Then
               If c.Name Like "*msk*" Then
                   c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "msk", ""))), "", fldDadosFuncionario(Replace(c.Name, "msk", "")))
               End If
        ElseIf TypeOf c Is DataCombo Then
               If c.Name Like "*dc*" Then
                   c.BoundText = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "dc", ""))), "", fldDadosFuncionario(Replace(c.Name, "dc", "")))
               End If
        ElseIf TypeOf c Is ComboBox Then
               If c.Name Like "*cb*" Then
                   c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "cb", ""))), "", fldDadosFuncionario(Replace(c.Name, "cb", "")))
               End If
        End If
    Next
End If

InicializaUI = True

Exit Function
sdjsj:
MsgBox Err.Description
End Function
Function AtualizarFields() As Boolean
On Error GoTo skdjskj

For Each c In Me.Controls
    If TypeOf c Is TextBox Then
       If c.Name <> "txtCodigo" Then
          If c.Name Like "*txt*" Then
             fldDadosFuncionario(Replace(c.Name, "txt", "")).Value = c.Text
          End If
       End If
    ElseIf TypeOf c Is MaskEdBox Then
           If c.Name Like "*msk*" Then
               If Len(Trim(c.Text)) > 0 Then
                  fldDadosFuncionario(Replace(c.Name, "msk", "")).Value = c.Text
               End If
           End If
    ElseIf TypeOf c Is DataCombo Then
           If c.Name Like "*dc*" Then
               If Len(Trim(c.BoundText)) > 0 Then
                  fldDadosFuncionario(Replace(c.Name, "dc", "")).Value = c.BoundText
               End If
           End If
    ElseIf TypeOf c Is ComboBox Then
           If c.Name Like "*cb*" Then
               fldDadosFuncionario(Replace(c.Name, "cb", "")).Value = c.Text
           End If
    End If
Next

AtualizarFields = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function InicializarCbDepto() As Boolean
On Error GoTo sdjsk
 
Set dcDepto.RowSource = dDao.GerarResultSet("select * from funcionarioDepto order by Nome")
dcDepto.ListField = "Nome"
dcDepto.BoundColumn = "Codigo"

InicializarCbDepto = True

Exit Function
sdjsk:
MsgBox Err.Description
End Function

Function InicializarCbCargos() As Boolean
On Error GoTo sdjsk
 
Set dcCargo.RowSource = dDao.GerarResultSet("select * from funcionarioCargo order by Nome")
dcCargo.ListField = "Nome"
dcCargo.BoundColumn = "Codigo"

InicializarCbCargos = True

Exit Function
sdjsk:
MsgBox Err.Description
End Function

Function PreparaQueryInsert() As Boolean
On Error GoTo skjskdj

For Each c In Me.Controls
    If TypeOf c Is TextBox Then
       If c.Name Like "*txt*" Then
          c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "txt", ""))), "", fldDadosFuncionario(Replace(c.Name, "txt", "")))
        End If
    ElseIf TypeOf c Is MaskEdBox Then
           If c.Name Like "*msk*" Then
               c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "msk", ""))), "", fldDadosFuncionario(Replace(c.Name, "msk", "")))
           End If
    ElseIf TypeOf c Is DataCombo Then
           If c.Name Like "*dc*" Then
               c.BoundText = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "dc", ""))), "", fldDadosFuncionario(Replace(c.Name, "dc", "")))
           End If
    ElseIf TypeOf c Is ComboBox Then
           If c.Name Like "*cb*" Then
               c.Text = IIf(IsNull(fldDadosFuncionario(Replace(c.Name, "cb", ""))), "", fldDadosFuncionario(Replace(c.Name, "cb", "")))
           End If
    End If
Next

Exit Function
skjskdj:
MsgBox Err.Description
End Function


Function MontaStringInsert(fldFields As Fields, cNomeTabelaInsert As String, cNomeCampoChaveUnica As String) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String

cStringInsert1 = "insert into " & cNomeTabelaInsert
Dim cCampo As String

For i = 0 To fldFields.Count - 1
    If UCase(cNomeCampoChaveUnica) <> UCase(fldFields(i).Name) Then
        cStringInsert2 = cStringInsert2 & fldFields(i).Name
        If fldFields(i).Type = adVarChar Or _
           fldFields(i).Type = adChar Or _
           fldFields(i).Type = adVarWChar Or _
           fldFields(i).Type = adDate Or _
           fldFields(i).Type = adDBDate Or _
           fldFields(i).Type = adDBTime Or _
           fldFields(i).Type = adLongVarChar Or _
           fldFields(i).Type = adDBTime Or _
           fldFields(i).Type = 135 Then  '135 data
           If fldFields(i).Type = 135 Then
              cCampo = "'" & Format(fldFields(i).Value, "mm/dd/yy") & "'"
           Else
              cCampo = "'" & fldFields(i).Value & "'"
           End If
        Else
           If IsNull(fldFields(i).Value) Then
              cCampo = "Null"
           Else
              If fldFields(i).Type = adBoolean Then
                 cCampo = IIf(fldFields(i).Value = True, 1, 0)
              Else
                 If fldFields(i).Type = adCurrency Or fldFields(i).Type = adDouble Or fldFields(i).Type = adDecimal Then  'troca a (,) pelo (.)
                    cCampo = Replace(fldFields(i).Value, ",", ".")
                 Else
                    cCampo = fldFields(i).Value
                 End If
              End If
           End If
        End If
        
        cStringInsert3 = cStringInsert3 & cCampo
        If i < fldFields.Count - 1 Then ' colocar o separadores
            cStringInsert2 = cStringInsert2 & ","
            cStringInsert3 = cStringInsert3 & ","
        End If
    End If
Next

If Right(Trim(cStringInsert2), 1) = "," Then
  cStringInsert2 = Left(cStringInsert2, Len(cStringInsert2) - 1)
End If
If Right(Trim(cStringInsert3), 1) = "," Then
  cStringInsert3 = Left(cStringInsert3, Len(cStringInsert3) - 1)
End If

MontaStringInsert = cStringInsert1 & " ( " & cStringInsert2 & ") values ( " & cStringInsert3 & " )"

Exit Function

dsdskds:
MsgBox Err.Description

End Function

Function MontaStringUpdate(fldFields As Fields, cNomeTabelaInsert As String, Optional cNomeChaveUnica As String, Optional nValorChaveUnica As String) As String
On Error GoTo dsdskds

Dim cStringInsert1 As String
Dim cStringInsert2 As String
Dim cStringInsert3 As String
Dim cCampo As String

For i = 0 To fldFields.Count - 1
    If UCase(fldFields(i).Name) <> UCase(cNomeChaveUnica) Then
         cStringInsert2 = fldFields(i).Name
         If fldFields(i).Properties(5).Value = True Then  ' Campo auto-incrementavel
            cNomeChaveUnica = fldFields(i).Name
            nValorChaveUnica = fldFields(i).Value
         Else
           If UCase(fldFields(i).Name) <> "LOJA" Or UCase(fldFields(i).Name) = "CODIGOLOJA" Then
                If fldFields(i).Type = adVarChar Or _
                   fldFields(i).Type = adChar Or _
                   fldFields(i).Type = adVarWChar Or _
                   fldFields(i).Type = adDate Or _
                   fldFields(i).Type = adDBDate Or _
                   fldFields(i).Type = adDBTime Or _
                   fldFields(i).Type = adLongVarChar Or _
                   fldFields(i).Type = adDBTime Or _
                   fldFields(i).Type = 135 Then  '135 data
                   If fldFields(i).Type = 135 Then
                      cCampo = "'" & Format(fldFields(i).Value, "mm/dd/yy") & "'"
                   Else
                      cCampo = "'" & fldFields(i).Value & "'"
                   End If
                Else
                    If IsNull(fldFields(i).Value) Then
                       cCampo = "Null"
                    Else
                       If fldFields(i).Type = adBoolean Then
                          cCampo = IIf(fldFields(i).Value = True, 1, 0)
                       ElseIf fldFields(i).Type = adCurrency Then
                             cCampo = Replace(fldFields(i).Value, ",", ".")
                       Else
                           cCampo = fldFields(i).Value
                       End If
                    End If
                 
                End If
                cStringInsert1 = cStringInsert1 & cStringInsert2 & "=" & cCampo & IIf(i <> fldFields.Count - 1, ",", "") ' colocar o separadores
          End If
        End If
    End If
Next

If Right(Trim(cStringInsert1), 1) = "," Then
   cStringInsert1 = Left(cStringInsert1, Len(cStringInsert1) - 1)
End If


MontaStringUpdate = "update " & cNomeTabelaInsert & " set " & cStringInsert1 & " where " & cNomeChaveUnica & "='" & nValorChaveUnica & "'"
 
Exit Function

dsdskds:
MsgBox Err.Description
Resume Next

End Function


Private Sub mskCPF_GotFocus()
mskCPF.Mask = "999.999.999-99"
End Sub

Private Sub mskCPF_LostFocus()
mskCPF.Mask = ""
End Sub

Private Sub mskDataAdm_GotFocus()
mskDataAdm.Mask = "99/99/99"
End Sub

Private Sub mskDataAdm_LostFocus()
mskDataAdm.Mask = ""
If Not IsDate(mskDataAdm) Then
    MsgBox "Informe uma data válida", vbInformation
    mskDataAdm = "01/01/01"
End If
End Sub

Private Sub mskDataNasc_GotFocus()
mskDataNasc.Mask = "99/99/99"
End Sub

Private Sub mskDataNasc_LostFocus()
mskDataNasc.Mask = ""
If Not IsDate(mskDataNasc) Then
    MsgBox "Informe uma data válida", vbInformation
    mskDataNasc = "01/01/01"
End If
End Sub

Private Sub mskDataSaida_GotFocus()
mskDataSaida.Mask = "99/99/99"
End Sub

Private Sub mskDataSaida_LostFocus()
mskDataSaida.Mask = ""
If Not IsDate(mskDataSaida) Then
    MsgBox "Informe uma data válida", vbInformation
    mskDataSaida = "01/01/01"
End If
End Sub

Private Sub mskSalario_LostFocus()
If Not IsNumeric(mskSalario) Then
   MsgBox "Informe um valor válido", vbInformation
   mskSalario.Text = "0"
End If
End Sub


Function Limpar()
On Error GoTo djskjs
For Each c In Me.Controls
    If TypeOf c Is TextBox Then
        If c.Name Like "*txt*" Then
           If UCase(c.Name) <> UCase("txtLoja") Then
              c.Text = ""
           End If
        End If
    ElseIf TypeOf c Is MaskEdBox Then
           If c.Name Like "*msk*" Then
               c.Mask = ""
               c.Text = ""
           End If
    ElseIf TypeOf c Is DataCombo Then
           If c.Name Like "*dc*" Then
               c.BoundText = ""
           End If
    ElseIf TypeOf c Is ComboBox Then
           If c.Name Like "*cb*" Then
               c.Text = ""
           End If
    End If
Next
Exit Function
djskjs:
MsgBox Err.Description

End Function
