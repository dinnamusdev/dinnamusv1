VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form AjusteChaves 
   Caption         =   "Ajuste de Chaves Logicas"
   ClientHeight    =   3525
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6915
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3525
   ScaleWidth      =   6915
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Caption         =   "Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2565
      TabIndex        =   5
      Top             =   3165
      Width           =   1395
   End
   Begin VB.TextBox erros 
      Height          =   1785
      Left            =   90
      TabIndex        =   4
      Top             =   1185
      Width           =   6675
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Iniciar Ajuste"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2325
      TabIndex        =   3
      Top             =   450
      Width           =   1695
   End
   Begin MSComDlg.CommonDialog dialogo 
      Left            =   5940
      Top             =   2145
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   285
      Left            =   4830
      TabIndex        =   2
      Top             =   105
      Width           =   420
   End
   Begin VB.TextBox arquivo 
      Height          =   285
      Left            =   1515
      TabIndex        =   1
      Top             =   90
      Width           =   3315
   End
   Begin MSAdodcLib.Adodc grade 
      Height          =   375
      Left            =   1260
      Top             =   2010
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc Produtos 
      Height          =   375
      Left            =   2490
      Top             =   1620
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
      RecordSource    =   "select * from cadproduto where codigo=null"
      Caption         =   "produtos"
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
   Begin VB.Label produto 
      Height          =   255
      Left            =   1620
      TabIndex        =   7
      Top             =   915
      Width           =   4575
   End
   Begin VB.Label Label2 
      Caption         =   "Produto Atual"
      Height          =   270
      Left            =   90
      TabIndex        =   6
      Top             =   915
      Width           =   1410
   End
   Begin VB.Label Label1 
      Caption         =   "Arquivo de Ajuste"
      Height          =   270
      Left            =   195
      TabIndex        =   0
      Top             =   120
      Width           =   1590
   End
End
Attribute VB_Name = "AjusteChaves"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
dialogo.ShowOpen
arquivo = dialogo.filename
End Sub

Private Sub Command2_Click()
 On Error GoTo skdjskdjs
If Len(Trim(arquivo)) = 0 Then
    MsgBox "Informe um arquivo valido!!!!", vbInformation, "Ajuste"
    Exit Sub
End If
 
If MsgBox("Confirma o inicio da operação de ajuste das chaves logicas?", vbYesNo, "Ajuste") = vbYes Then
   
nHandle = FreeFile
Open arquivo For Binary Access Read As #nHandle
nLin = 0
While Not EOF(nHandle)
      cLinhaLida = LerLinhas(nHandle)
      If Len(Trim(cLinhaLida)) > 1 Then
        AJustaProduto (cLinhaLida + ",")
        nLin = nLin + 1
      End If
Wend
Close nHandle
MsgBox "Ajuste Finalizado!!!!"

End If
Exit Sub
skdjskdjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()
Unload Me
End Sub


Private Sub AJustaProduto(cLinhaLida As String)
On Error GoTo skdjskjd

aCampos = SeparaDadosProdutos(cLinhaLida)

Produtos.RecordSource = "select * from CADPRODUTO INNER JOIN ITENSGRADEPRODUTO ON CADPRODUTO.CHAVEUNICA=ITENSGRADEPRODUTO.CODIGO where CADPRODUTO.codigo=" & aCampos(0) & " and CADPRODUTO.loja=" & Form1.lojaAtual.Recordset!codigo
Produtos.Refresh
DoEvents
produto = aCampos(0) & "-" & aCampos(1)
With Produtos.Recordset
     If .RecordCount = 1 Then
        If Val(aCampos(2)) <> !chavelojaorigem Or IsNull(!chavelojaorigem) Then    '1º Caso
           !chavelojaorigem = aCampos(2)
           .Update
        End If
     ElseIf .RecordCount >= 2 Then '2º Caso
            .MoveFirst
            nCodigoASerExcluidoA = 0
            nCodigoNormalA = 0
            While Not .EOF
                     If Val(aCampos(2)) <> !chavelojaorigem Or IsNull(!chavelojaorigem) Then
                        nCodigoASerExcluidoA = !CHAVEUNICA
                     Else
                         nCodigoNormalA = !CHAVEUNICA
                     End If
                     .MoveNext
            Wend
            'mudar referencias da Tabela [ITENSORC]
            nrer = AjusteItensorc(nCodigoNormalA, nCodigoASerExcluidoA)
            nrer2 = AjusteItensDevolvidos(nCodigoNormalA, nCodigoASerExcluidoA)
            re = ExcluiRegistroIncorreto(nCodigoASerExcluidoA)
            
            
            
            
     End If
End With


Exit Sub
skdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Function SeparaDadosProdutos(cLinhaLida As String) As Variant
On Error GoTo tkjjkjytj
aCampos = Array("", "", "")
cCampo = ""
Indice = 0
For i = 1 To Len(cLinhaLida)
    cLetra = Mid(cLinhaLida, i, 1)
    If cLetra = "," Or cLetra = Chr(13) Or cLetra = Chr(10) Then
       aCampos(Indice) = cCampo
       Indice = Indice + 1
       cCampo = ""
    Else
       cCampo = cCampo + cLetra
   End If
Next

SeparaDadosProdutos = aCampos

Exit Function
tkjjkjytj:
MsgBox Err.Description
Resume Next
End Function

Function AjusteItensorc(ByVal nCodigoNormal As Currency, ByVal nCodigoASerExcluido As Currency)
On Error GoTo dkjfdkfj


            Dim Conexao As New ADODB.Connection
            Dim Comando As New ADODB.Command
            Conexao.ConnectionTimeout = 25
            Conexao.Provider = "sqloledb"
            Conexao.Properties("Data Source").Value = "Matriz"
            Conexao.Properties("Initial Catalog").Value = "Principal"
            Conexao.Open "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz", "sa", "sa"
            Comando.ActiveConnection = Conexao
            Comando.CommandText = "update itensorc set codprod=" & nCodigoNormal & " where codprod=" & nCodigoASerExcluido
            Comando.CommandType = adCmdUnknown
            Comando.Execute
            Conexao.Close

Exit Function
dkjfdkfj:
MsgBox Err.Description
Resume Next


End Function

Function AjusteItensDevolvidos(ByVal nCodigoNormal As Currency, ByVal nCodigoASerExcluido As Currency)
On Error GoTo dkjfdkfj


            Dim Conexao As New ADODB.Connection
            Dim Comando As New ADODB.Command
            Conexao.ConnectionTimeout = 25
            Conexao.Provider = "sqloledb"
            Conexao.Properties("Data Source").Value = "Matriz"
            Conexao.Properties("Initial Catalog").Value = "Principal"
            Conexao.Open "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz", "sa", "sa"
            Comando.ActiveConnection = Conexao
            
            Comando.CommandText = "update itensdevolvidos set codprod=" & nCodigoNormal & " where codprod=" & nCodigoASerExcluido
            Comando.CommandType = adCmdUnknown
            Comando.Execute
            Conexao.Close

Exit Function
dkjfdkfj:
MsgBox Err.Description
Resume Next


End Function

Function ExcluiRegistroIncorreto(ByVal nCodigoASerExcluido As Currency)
On Error GoTo dkjfdkfj


            Dim Conexao As New ADODB.Connection
            Dim Comando As New ADODB.Command
            Conexao.ConnectionTimeout = 25
            Conexao.Provider = "sqloledb"
            Conexao.Properties("Data Source").Value = "Matriz"
            Conexao.Properties("Initial Catalog").Value = "Principal"
            Conexao.Open "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz", "sa", "sa"
            Comando.ActiveConnection = Conexao
            Comando.CommandText = "delete from itensgradeproduto where chaveunica=" & nCodigoASerExcluido
            Comando.CommandType = adCmdUnknown
            Comando.Execute
            Conexao.Close

Exit Function
dkjfdkfj:
MsgBox Err.Description
Resume Next
End Function

