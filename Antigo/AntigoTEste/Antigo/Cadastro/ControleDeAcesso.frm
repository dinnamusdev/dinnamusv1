VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ControleDeAcesso 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Controle de Acesso ao Sistema"
   ClientHeight    =   8010
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   11550
   Icon            =   "ControleDeAcesso.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8010
   ScaleWidth      =   11550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame1 
      Caption         =   "Usuário do Sistema"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   5655
      Begin VB.CommandButton Command1 
         Caption         =   "&Consultar"
         Height          =   300
         Left            =   4560
         TabIndex        =   10
         Top             =   450
         Width           =   990
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   450
         Width           =   720
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "ControleDeAcesso.frx":1CFA
         Height          =   315
         Left            =   960
         TabIndex        =   7
         Top             =   450
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codigo"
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
         TabIndex        =   11
         Top             =   240
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Nome do Usuário"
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
         Left            =   960
         TabIndex        =   8
         Top             =   240
         Width           =   1410
      End
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Gravar Informações"
      Height          =   705
      Left            =   7740
      Picture         =   "ControleDeAcesso.frx":1D11
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7140
      Width           =   2325
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ControleDeAcesso.frx":2153
      Height          =   5760
      Left            =   210
      TabIndex        =   3
      Top             =   1290
      Width           =   5700
      _ExtentX        =   10054
      _ExtentY        =   10160
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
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
         DataField       =   "Nome"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4394,835
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Criar Permisão de Acesso"
      Height          =   705
      Left            =   1740
      Picture         =   "ControleDeAcesso.frx":2167
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7140
      Width           =   2325
   End
   Begin MSAdodcLib.Adodc Usuarios 
      Height          =   330
      Left            =   2880
      Top             =   0
      Visible         =   0   'False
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from usuario"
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
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   6795
      Left            =   6000
      TabIndex        =   0
      Top             =   285
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   11986
      _Version        =   393217
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList1"
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   9075
      Top             =   750
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "ControleDeAcesso.frx":25A9
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "ControleDeAcesso.frx":3D3B
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Lojas 
      Height          =   330
      Left            =   2880
      Top             =   0
      Visible         =   0   'False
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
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
   Begin MSAdodcLib.Adodc Modulos 
      Height          =   330
      Left            =   2880
      Top             =   0
      Visible         =   0   'False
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ModulosDisponiveis"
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
   Begin MSAdodcLib.Adodc Permissoes 
      Height          =   330
      Left            =   2880
      Top             =   0
      Visible         =   0   'False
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from AcessoUsuario where CHAVEUNICA=null"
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
   Begin VB.Shape Shape2 
      BackColor       =   &H00008080&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080FFFF&
      Height          =   825
      Left            =   6000
      Top             =   7080
      Width           =   5430
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Caption         =   "Lojas Disponíveis para Acesso"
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
      Left            =   210
      TabIndex        =   4
      Top             =   1005
      Width           =   5685
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   825
      Left            =   240
      Top             =   7080
      Width           =   5650
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H80000008&
      Caption         =   "Arvore de Acesso ao Sistema"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   6000
      TabIndex        =   1
      Top             =   -15
      Width           =   5400
   End
End
Attribute VB_Name = "ControleDeAcesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
  
Private Sub cmdAdd_Click()
 On Error GoTo AddErr
   
 
 
  
  
                 
                 plano.Recordset.AddNew
                 
                 plano.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
            
                 plano.Recordset.Update
                 
                 nCodProdXX = plano.Recordset!codigo
                 
                 plano.RecordSource = "select * from PlanoDeContas where codigo=" & nCodProdXX & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
                 plano.Refresh
                 

                 
  
            
  Exit Sub
AddErr:
  MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo sksdjksdk

If plano.Recordset.AbsolutePosition > 0 Then
   plano.Recordset.Delete
   plano.Refresh
   Command1_Click
End If



Exit Sub
sksdjksdk:
MsgBox Err.Description

End Sub

Private Sub cmdUpdate_Click()
On Error GoTo sksdjksdk

If plano.Recordset.AbsolutePosition > 0 Then
   plano.Recordset.Update
    
End If
Command1_Click
Exit Sub
sksdjksdk:
MsgBox Err.Description
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   
End If
End Sub

Private Sub Command1_Click()
On Error GoTo dfkjdfjk
  
Dim imgX As ListImage

With Usuarios.Recordset

     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("nome='" & DataCombo1 & "'")
        If .EOF Then
            MsgBox "Usuário não cadastrado !!!!", vbInformation, "Nível de Acesso"
            DataCombo1.SetFocus
        Else
            Text1 = !codigo

            TreeView1.Nodes.Clear
            TreeView1.ImageList = ImageList1
              
            Dim nodX As Node
              
            cCriterio = Permissoes.RecordSource
            Permissoes.RecordSource = "select * from acessousuario where codusuario=" & Val(Text1) & "  order by CHAVEUNICA"
            Permissoes.Refresh
            
            With Permissoes.Recordset
                   If .RecordCount > 0 Then
                      .MoveFirst
                      While Not .EOF
                          If Len(Trim(IIf(IsNull(!nivel), "", !nivel))) = 1 Then
                                  Set nodX = TreeView1.Nodes.Add(, , , !nivel & " - " & !Descricao, 1)
                          Else
                              For i = 1 To TreeView1.Nodes.Count
                                  cItem = TreeView1.Nodes.Item(i)
                                  npos = InStr(cItem, "-")
                                  cPai = Trim(Mid(cItem, 1, npos - 1))
                                  cBusca = NivelSuperior(!nivel)
                                  If cPai = cBusca Then
                                      Set nodX = TreeView1.Nodes.Add(i, tvwChild, , !nivel & " - " & !Descricao, 1)
                                  End If
                              Next
                          End If
                          .MoveNext
                      Wend
                   End If
            End With
             
            Permissoes.RecordSource = "select * from acessousuario where codusuario=" & Val(Text1)
            Permissoes.Refresh
            For i = 1 To TreeView1.Nodes.Count
                cTextoPai = TreeView1.Nodes.Item(i)
                npos = InStr(1, cTextoPai, "-")
                cCodigoPai = Trim(Mid(cTextoPai, 1, npos - 1))
                With Permissoes.Recordset
                     .MoveFirst
                     .Find ("nivel='" & Trim(cCodigoPai) & "'")
                     If Not .EOF Then
                        If !Acesso = "N" Then
                           TreeView1.Nodes(i).Image = 1
                        Else
                           TreeView1.Nodes(i).Image = 2
                        End If
                     End If
                End With
            Next
            If Permissoes.Recordset.RecordCount > 0 Then
                nodX.EnsureVisible ' Expand tree to show all nodes.
            End If
            Permissoes.RecordSource = cCriterio
            Permissoes.Refresh

            DataGrid1.SetFocus
        End If
    End If
End With

Exit Sub
dfkjdfjk:
MsgBox Err.Description
Resume Next
End Sub

 Function NivelSuperior(cContas As String) As String
         cNivel = ""
         For i = Len(cContas) To 1 Step -1
             cLetra = Mid(cContas, i, 1)
             If cLetra = "." Then
                npos = i - 1
                cNivel = Left(cContas, npos)
                Exit For
             End If
         Next
         NivelSuperior = cNivel
End Function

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
On Error GoTo dkdfkjf
If Len(Trim(Text1)) = 0 Then
   MsgBox "Informe um usuário para criar o acesso", vbInformation, "Criar Acesso"
   Exit Sub
End If
Permissoes.Refresh
Modulos.Refresh


Permissoes.RecordSource = "select * from acessousuario where nivel='" & lojas.Recordset!codigo & "' and codusuario=" & Val(Text1)
Permissoes.Refresh
If Permissoes.Recordset.RecordCount > 0 Then
   MsgBox "Permissão já foi criada", vbInformation, "Criar Permissão"
   TreeView1.SetFocus
   Exit Sub
End If
Permissoes.RecordSource = "select * from acessousuario where chaveunica=null"
Permissoes.Refresh
With Permissoes.Recordset
     Permissoes.Recordset.AddNew
     Permissoes.Recordset!CodUsuario = Text1
     Permissoes.Recordset!nivel = lojas.Recordset!codigo
     Permissoes.Recordset!Descricao = lojas.Recordset!nome
     
     
     Permissoes.Recordset!Acesso = "N"
     
     Permissoes.Recordset.Update
     With Modulos.Recordset
        
          If .RecordCount > 0 Then
             .MoveFirst
             While Not .EOF
                       Permissoes.Recordset.AddNew
                       Permissoes.Recordset!CodUsuario = Text1
                       Permissoes.Recordset!Descricao = !Descricao
                       Permissoes.Recordset!nivel = lojas.Recordset!codigo & "." & Trim(!nivel)
                       Permissoes.Recordset!nomeopcao = !opcaomenu
                       Permissoes.Recordset!Acesso = "N"
                       Permissoes.Recordset.Update
                       .MoveNext
             Wend
          End If
     End With
      
      Command1_Click
     MsgBox "Acesso a loja criado !!!", vbInformation, "Acesso do Usuário"
     TreeView1.SetFocus
        
End With

Exit Sub
dkdfkjf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_Click()
On Error GoTo sjksdjk
If TreeView1.Nodes.Count = 0 Then
    Exit Sub
End If
If MsgBox("Confirma a modificações no Acesso do usuário " & DataCombo1 & " ?", vbYesNo, "Gravar Modificações") = vbYes Then
   
   
   Permissoes.RecordSource = "select * from acessousuario where codusuario=" & Val(Text1)
   Permissoes.Refresh
   For i = 1 To TreeView1.Nodes.Count
      cTextoPai = TreeView1.Nodes.Item(i)
      npos = InStr(1, cTextoPai, "-")
      cCodigoPai = Trim(Mid(cTextoPai, 1, npos - 1))
      With Permissoes.Recordset
           .MoveFirst
           .Find ("nivel='" & Trim(cCodigoPai) & "'")
           If Not .EOF Then
             If TreeView1.Nodes(i).Image = 1 Then
                !Acesso = "N"
             Else
                !Acesso = "S"
             End If
              .Update
           End If
      End With
   Next
   nTotal = TreeView1.Nodes.Count
   For i = nTotal To 1 Step -1
      TreeView1.Nodes.Remove (i)
   Next
   Text1 = ""
   DataCombo1 = ""
   Text1.SetFocus
End If




Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo kldjkd

    Command1_Click

Exit Sub
kldjkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    Text1.SetFocus
End If
If KeyAscii = 13 Then
    KeyAscii = 0
    TreeView1.SetFocus
End If
End Sub

Private Sub Form_Activate()
On Error GoTo skjdjk

nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
               Unload Me
                Exit Sub
            End If


Text1.SetFocus


Exit Sub
skjdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
    ' Load a bitmap into an Imagelist control.
   ' ChDrive ("c:")
   ' ChDir ("c:\dinnamus\viagem_261102")
End Sub






Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo kldjkd
If KeyAscii = 13 Then
   If Len(Trim(Text1)) > 0 Then
With Usuarios.Recordset

     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("codigo=" & Val(Text1))
        If .EOF Then
            MsgBox "Usuário não cadastrado !!!!", vbInformation, "Nível de Acesso"
            DataCombo1.SetFocus
        Else
            DataCombo1 = !nome
            Command1_Click
           DataGrid1.SetFocus
        End If
        
     End If
     
End With
Else
   DataCombo1.SetFocus
End If
End If

Exit Sub
kldjkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub TreeView1_DblClick()
On Error GoTo sjksdjksd
If TreeView1.Nodes.Item(TreeView1.SelectedItem.Index).Image = 1 Then
If MsgBox("Deseja dar essa permissão ao usuário ?", vbYesNo, "Nível de Acesso") = vbYes Then
   cItem = TreeView1.SelectedItem.Text
   npos = InStr(cItem, "-")
   cPai = Trim(Mid(cItem, 1, npos - 1))
  
      cTextoPai = TreeView1.Nodes(TreeView1.SelectedItem.Index)
      
      npos = InStr(1, cTextoPai, "-")
      Dim cCodigoPai As String
      cCodigoPai = Trim(Mid(cTextoPai, 1, npos - 1))
      nTotalPontos = ContaPontos(cCodigoPai)
      For i = 1 To TreeView1.Nodes.Count
          If TreeView1.Nodes(i) Like cCodigoPai & "*" Then
          
             cTextoPai2 = TreeView1.Nodes(i)
             nPos2 = InStr(1, cTextoPai, "-")
             cCodigoPai2 = Trim(Mid(cTextoPai2, 1, nPos2 - 1))
             If ContaPontos(TreeView1.Nodes(i)) > nTotalPontos Or cCodigoPai2 = cCodigoPai Then
                 TreeView1.Nodes.Item(i).Image = 2
             End If
          End If
      Next
End If
Else
If MsgBox("Deseja Retirar essa permissão do usuário ?", vbYesNo, "Nível de Acesso") = vbYes Then
   cItem = TreeView1.SelectedItem.Text
   npos = InStr(cItem, "-")
   cPai = Trim(Mid(cItem, 1, npos - 1))
  
      cTextoPai = TreeView1.Nodes(TreeView1.SelectedItem.Index)
      
      npos = InStr(1, cTextoPai, "-")
      cCodigoPai = Trim(Mid(cTextoPai, 1, npos - 1))
      nTotalPontos = ContaPontos(cCodigoPai)
      For i = 1 To TreeView1.Nodes.Count
          If TreeView1.Nodes(i) Like cCodigoPai & "*" Then
          
          
          
             cTextoPai2 = TreeView1.Nodes(i)
             nPos2 = InStr(1, cTextoPai, "-")
             cCodigoPai2 = Trim(Mid(cTextoPai2, 1, nPos2 - 1))
             If ContaPontos(TreeView1.Nodes(i)) > nTotalPontos Or cCodigoPai2 = cCodigoPai Then
                 TreeView1.Nodes.Item(i).Image = 1
             End If
       
          End If
      Next
End If
End If
      
   
  
   
   Exit Sub
   
sjksdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub TreeView1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   TreeView1_DblClick
End If
End Sub

Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Exit Sub
    Set nodX = TreeView1.SelectedItem ' Set the item being dragged.
    Set TreeView1.DropHighlight = Nothing
End Sub

Private Sub TreeView1_MouseMove _
(Button As Integer, Shift As Integer, X As Single, Y As Single)
Exit Sub
    If Button = vbLeftButton Then ' Signal a Drag operation.
        indrag = True ' Set the flag to true.
        ' Set the drag icon with the CreateDragImage method.

'TreeView1.DragIcon = TreeView1.SelectedItem.CreateDragImage
        'TreeView1.Drag vbBeginDrag ' Drag operation.
    End If
End Sub

Private Sub TreeView1_DragDrop(Source As Control, X As Single, Y As Single)
Exit Sub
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

Private Sub TreeView1_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
Exit Sub
    Set TreeView1.DropHighlight = TreeView1.HitTest(X, Y)
End Sub

