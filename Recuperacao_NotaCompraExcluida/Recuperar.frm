VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Begin VB.Form Form1 
   Caption         =   "Restauração de Nota Cancelada"
   ClientHeight    =   4170
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   ScaleHeight     =   4170
   ScaleWidth      =   8310
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Restaurar Nota"
      Height          =   330
      Left            =   4845
      TabIndex        =   3
      Top             =   3690
      Width           =   1725
   End
   Begin MSDataListLib.DataCombo dcFornecedor 
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   3720
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSDataGridLib.DataGrid dbgNotasCanceladas 
      Bindings        =   "Recuperar.frx":0000
      Height          =   3090
      Left            =   45
      TabIndex        =   0
      Top             =   210
      Width           =   7995
      _ExtentX        =   14102
      _ExtentY        =   5450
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "NumeroCompra"
         Caption         =   "Numero/Nota"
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
         Caption         =   "Data"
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
         DataField       =   "CLIENTE"
         Caption         =   "Fornecedor"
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
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   4289,953
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   6075
      Top             =   2835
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
      Connect         =   "file name=cnxdinnamus.cnx"
      OLEDBString     =   "file name=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"Recuperar.frx":0015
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
   Begin VB.Label Label1 
      Caption         =   "Escolher Fornecedor"
      Height          =   270
      Left            =   150
      TabIndex        =   2
      Top             =   3420
      Width           =   2280
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cnConexao As New ADODB.Connection

Private Sub Command1_Click()
On Error GoTo skjdskdj

If Not IsNumeric(dcFornecedor.BoundText) Then
   MsgBox "Informe um fornecedor !!!", vbInformation
   Exit Sub
End If

If Adodc1.Recordset.AbsolutePosition <= 0 Then
   MsgBox "Informe uma nota para executar esta acao!!", vbInformation
   Exit Sub
End If

With Adodc1.Recordset
     Dim cNumeroNota  As String
     cNumeroNota = InputBox("Digite o numero da nota:", "Recuperar nota")
     If Len(Trim(cNumeroNota)) = 0 Then
        MsgBox "Informe o numero da nota !!!!", vbInformation
        Exit Sub
     End If
     If RecuperarNota(!numerocompra, !Data, dcFornecedor.BoundText, dcFornecedor, !codigo, cNumeroNota) Then
        Adodc1.Refresh
        MsgBox "Nota recuperado com sucesso !!!", vbInformation
     Else
        MsgBox "Não foi possivel recuperar a nota!!!", vbInformation
     End If
End With
 


Exit Sub
skjdskdj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

AbrirConexao

Set dcFornecedor.RowSource = cnConexao.Execute("select codigo,nome from fornecedores order by nome")
dcFornecedor.BoundColumn = "codigo"
dcFornecedor.ListField = "nome"

End Sub

Function AbrirConexao()
On Error GoTo kdjskdjsk

cnConexao.CursorLocation = adUseClient
cnConexao.Open "file name=cnxdinnamus.cnx"



Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function


Function RecuperarNota(nNumeroCompras As String, dData As Date, nCodForn As Integer, cNomeForn As String, nCodMoviEst As Long, cNumeroNotaFiscal As String) As Boolean

On Error GoTo kdkjfdkj
Dim bRetorno As Boolean
cnConexao.BeginTrans

bRetorno = RecuperarNota_ACAO(nNumeroCompras, dData, nCodForn, cNomeForn, nCodMoviEst, cNumeroNotaFiscal)

If bRetorno Then
   cnConexao.CommitTrans
Else
   cnConexao.RollbackTrans
End If

RecuperarNota = bRetorno

Exit Function
kdkjfdkj:
MsgBox Err.Description


End Function

Function RecuperarNota_ACAO(nNumeroCompras As String, dData As Date, nCodForn As Integer, cNomeForn As String, nCodigoDadosMovi As Long, cNumeroNotaFiscal As String) As Boolean

On Error GoTo kdkjfdkj


If Not RecuperarNota_SQL1(nNumeroCompras, dData, nCodForn, cNomeForn, nCodigoDadosMovi, cNumeroNotaFiscal) Then Exit Function

If Not RecuperarNota_SQL2(nNumeroCompras, nCodigoDadosMovi) Then Exit Function

RecuperarNota_ACAO = True

Exit Function
kdkjfdkj:
MsgBox Err.Description


End Function

Function RecuperarNota_SQL1(nNumeroCompras As String, dData As Date, nCodForn As Integer, cNomeForn As String, nCodMoviEstoque As Long, cNumeroNotaFiscal As String) As Boolean

On Error GoTo kdkjfdkj
cnConexao.Execute "set identity_insert dadosped on"
cnConexao.Execute " insert dadosped (codigo,codmov,nomemov,tipomov,dataprevdevol,datadevolucao,data,feito,codcliente,cliente,recebido,loja,nrnota) values (" & _
                    nNumeroCompras & ",'1','Entrada por Compra','E','" & Format(dData, "mm/dd/yy") & "','" & Format(dData, "mm/dd/yy") & "','" & Format(dData, "mm/dd/yy") & "'," & _
                     "'S','" & nCodForn & "','" & cNomeForn & "','S',1,'" & cNumeroNotaFiscal & "')"
                
cnConexao.Execute "set identity_insert dadosped off"


RecuperarNota_SQL1 = True
Exit Function
kdkjfdkj:
MsgBox Err.Description


End Function
Function RecuperarNota_SQL2(nNumeroCompras As String, nCodigoDadosMovi As Long) As Boolean

On Error GoTo kdkjfdkj
Dim nCodigoCompra As Long
Dim rstItensCancelados As ADODB.Recordset
Set rstItensCancelados = cnConexao.Execute("select cp.nome , im.codprod,im.quantidade from itensmovestoque im inner join itensgradeproduto ig on ig.chaveunica=im.codprod inner join cadproduto cp on cp.chaveunica=ig.codigo where im.codigo=" & nCodigoDadosMovi)
With rstItensCancelados
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 
                 cnConexao.Execute "insert into itensped (codigo,codprod,descricao,quantidade) values ( " & _
                                    nNumeroCompras & "," & !codprod & ",'" & !nome & "'," & !quantidade & ")"
                    
                  .MoveNext
        Wend
     End If
End With

RecuperarNota_SQL2 = True

Exit Function
kdkjfdkj:
MsgBox Err.Description
Resume Next

End Function


