VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaCores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Cores"
   ClientHeight    =   3300
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3300
   ScaleWidth      =   7425
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Incluir "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2850
      Picture         =   "ConsultaCores.frx":0000
      TabIndex        =   4
      Top             =   2700
      Width           =   1650
   End
   Begin VB.TextBox Text1 
      Height          =   330
      Left            =   900
      TabIndex        =   3
      Top             =   105
      Width           =   3120
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ConsultaCores.frx":0532
      Height          =   1995
      Left            =   15
      TabIndex        =   2
      Top             =   525
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   3519
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      AllowDelete     =   -1  'True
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codigo"
         Caption         =   "Codigo"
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
         Caption         =   "Descrição"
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
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5745,26
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   480
      Left            =   210
      Top             =   1095
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   847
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
      RecordSource    =   "select * from cores ORDER BY DESCRICAO"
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   5340
      Picture         =   "ConsultaCores.frx":054D
      TabIndex        =   1
      Top             =   2700
      Width           =   1650
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Escolhe <Enter>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   360
      Picture         =   "ConsultaCores.frx":098F
      TabIndex        =   0
      Top             =   2700
      Width           =   1650
   End
   Begin MSAdodcLib.Adodc itensgrades 
      Height          =   330
      Left            =   3405
      Top             =   1170
      Visible         =   0   'False
      Width           =   1365
      _ExtentX        =   2408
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
      RecordSource    =   "select * from itensgradeproduto"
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
   Begin VB.Label Label14 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   585
      Left            =   15
      TabIndex        =   6
      Top             =   2610
      Width           =   7230
   End
   Begin VB.Label Label1 
      Caption         =   "Procurar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   120
      TabIndex        =   5
      Top             =   150
      Width           =   900
   End
End
Attribute VB_Name = "ConsultaCores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
 On Error GoTo AddErr

If CadastroProdutos.AcessarExternamenteDaoDinnamus().GerarResultSet("SELECT 1 FROM ITENSGRADEPRODUTO IG WHERE IG.CODIGO=" & CadastroProdutos.CHAVEUNICA & " AND IG.CODICORPROD='" & datPrimaryRs.Recordset!codigo & "'").RecordCount > 0 Then
   MsgBox "Cor já foi incluida na grade !!!", vbInformation, "Inclusão de Cor"
   Exit Sub
End If

Dim bRetorno As Boolean

With CadastroProdutos
    .AcessarExternamenteDaoDinnamus.IniciarTransaction
    If Not IsNumeric(.txtFields(12)) Or Trim(.txtFields(12)) = "0" Then
       
       bRetorno = IncluirItem_comCORsemTAM(.CHAVEUNICA, datPrimaryRs.Recordset!codigo, datPrimaryRs.Recordset!descricao, Form1.lojaAtual.Recordset!codigo)
    Else
       bRetorno = IncluirItem_comCoreouTAM(.CHAVEUNICA, datPrimaryRs.Recordset!codigo, datPrimaryRs.Recordset!descricao, Form1.lojaAtual.Recordset!codigo, .txtFields(12))
    End If
    
    If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value), _
                            False, Form1.lojaAtual.Recordset.Fields("desc_atacado_cor").Value) And _
                .Check2.Value Then
                
                'DescontoAtacado_IncluirCor .dtprod1.Recordset.Fields("chaveunica").Value, datPrimaryRs.Recordset!codigo
                
    End If
    
    
    If bRetorno And Not .AcessarExternamenteDaoDinnamus().ErrosTransacao Then
       .UI_AtualizarGridDescAtacadoCor
       .AcessarExternamenteDaoDinnamus().GravarTransacao
       MsgBox "Cor << " & datPrimaryRs.Recordset!descricao & " >> lançada com sucesso!!!!"
       .tabeladegrades.Refresh
    Else
       .AcessarExternamenteDaoDinnamus().DefazerTransacao
       MsgBox "Não foi possível incluir a cor na grade" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
    End If
           

End With
  Exit Sub
AddErr:
  MsgBox Err.Description

End Sub
Function DescontoAtacado_IncluirCor(Cp_Chaveunica As Long, codCor As String) As Boolean
On Error GoTo skdjskjd


With CadastroProdutos

If .AcessarExternamenteDaoDinnamus().GerarResultSet("select 1 from cadproduto_desc_atacado_cor where cp_chaveunica=" & Cp_Chaveunica & " and codcor='" & codCor & "'").RecordCount = 0 Then
    .AcessarExternamenteDaoDinnamus().ExecutaSQL ("insert into cadproduto_desc_atacado_cor(cp_chaveunica,codcor,quantidade) values (" & Cp_Chaveunica & "," & codCor & ",0)")
End If



End With



DescontoAtacado_IncluirCor = True
Exit Function
skdjskjd:
MsgBox Err.Description
End Function

Function IncluirItem_comCoreouTAM(nIdProduto As Long, nCodigoCor As Integer, cCor As String, nLoja As Integer, nCodigoGrade As Integer) As Boolean
On Error GoTo kdjskdjsk

Dim cStringSQL As String
If nCodigoCor = 0 Then
    cStringSQL = "insert into itensgradeproduto (CODIGO,loja,estoqueinicial,tamanho) " & _
             "(select " & nIdProduto & " , " & nLoja & ",0, Tamanho from itenstabgrade ITG inner join Grade G " & _
             "on G.Chaveunica=ITG.Codigo where g.codigo=" & nCodigoGrade & " and loja=" & Form1.lojaAtual.Recordset!codigo & "  )"
 
Else
    cStringSQL = "insert into itensgradeproduto (CODIGO,codicorprod,cor,loja,estoqueinicial,tamanho) " & _
             "(select " & nIdProduto & " ,'" & nCodigoCor & "','" & cCor & "'," & nLoja & ",0, Tamanho from itenstabgrade ITG inner join Grade G " & _
             "on G.Chaveunica=ITG.Codigo where g.codigo=" & nCodigoGrade & " and loja=" & Form1.lojaAtual.Recordset!codigo & " )"
End If

If Not CadastroProdutos.AcessarExternamenteDaoDinnamus().ExecutaSQL(cStringSQL) Then Exit Function

If Not AtualizarCodbarraInt(nIdProduto) Then Exit Function

IncluirItem_comCoreouTAM = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function IncluirItem_comCORsemTAM(nIdProduto As Long, nCodigoCor As Integer, cCor As String, nLoja As Integer) As Boolean
On Error GoTo kdjskdjsk

If Not CadastroProdutos.AcessarExternamenteDaoDinnamus().ExecutaSQL("insert into itensgradeproduto (codigo,codicorprod,cor,loja,estoqueinicial) values (" & nIdProduto & ",'" & nCodigoCor & "','" & cCor & "'," & nLoja & ",0)") Then Exit Function
 
If Not AtualizarCodbarraInt(nIdProduto) Then Exit Function

IncluirItem_comCORsemTAM = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function
Function AtualizarCodbarraInt(nIdProduto As Long) As Boolean
On Error GoTo kdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = CadastroProdutos.AcessarExternamenteDaoDinnamus().GerarResultSet("select chaveunica from itensgradeproduto with (Nolock) where codigo=" & nIdProduto & " and jafeito is null")

With rstTmp
      If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
                  If Not CadastroProdutos.AcessarExternamenteDaoDinnamus().ExecutaSQL("UPDATE ITENSGRADEPRODUTO SET CODBARRAINT ='" & GerarCodBarraint(!CHAVEUNICA) & "' WHERE CHAVEUNICA=" & !CHAVEUNICA) Then Exit Function
                  .MoveNext
         Wend
         
         'If Not CadastroProdutos.ddaoDinnamus.ExecutaSQL("UPDATE ITENSGRADEPRODUTO SET JAFEITO='S' WHERE CODIGO=" & nIdProduto) Then Exit Function
         
      End If
      
End With

AtualizarCodbarraInt = True

Exit Function
kdjskj:
MsgBox Err.Description
End Function
Function GerarCodBarraint(nChaveUnicaProduto As Long) As String
On Error GoTo skdjsk
Dim cCodBarraInt As String

cCodBarraInt = "789" & Repli("0", 9 - Len(Trim(nChaveUnicaProduto))) & Trim(Str(nChaveUnicaProduto))
cCodBarraInt = cCodBarraInt & Digito13(cCodBarraInt)
GerarCodBarraint = cCodBarraInt

Exit Function
skdjsk:
MsgBox Err.Description
                  
End Function
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()
Unload Me
 
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

 

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

Private Sub Command1_Click()
On Error GoTo kdfjkdf

nNovaCor = InputBox("Digite o nome da Cor :", "Inclusão de Cor")
If datPrimaryRs.Recordset.RecordCount > 0 Then
datPrimaryRs.Recordset.MoveFirst
datPrimaryRs.Recordset.Find ("DESCRICAO='" & nNovaCor & "'")
If Not datPrimaryRs.Recordset.EOF Then
   MsgBox "A Cor " & nNovaCor & " ja existe com nº" & datPrimaryRs.Recordset!codigo, vbInformation, "Inclusão de Cores"
   Exit Sub
End If
End If
If MsgBox("Deseja incluir a cor << " & nNovaCor & " >>", vbYesNo, "Inclusão de Cores") = vbYes Then
   
   datPrimaryRs.RecordSource = "select max(codigo) as nCodigoMaior from cores where loja=" & Form1.lojaAtual.Recordset!codigo
   datPrimaryRs.Refresh
   If IsNull(datPrimaryRs.Recordset!nCodigoMaior) Then
      nCodigoCor = 1
   Else
      nCodigoCor = datPrimaryRs.Recordset!nCodigoMaior + 1
   End If
   
   datPrimaryRs.RecordSource = "select * from cores where loja=" & Form1.lojaAtual.Recordset!codigo & " order by descricao"
   datPrimaryRs.Refresh
   With datPrimaryRs.Recordset
        .AddNew
        !codigo = nCodigoCor
        !loja = Form1.lojaAtual.Recordset!codigo
        !descricao = nNovaCor
        .Update
   End With
   
End If



Exit Sub
kdfjkdf:
MsgBox Err.Description
Resume Next
End Sub


Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
              
               cmdAdd_Click
               
            ElseIf KeyAscii = vbKeyEscape Then
                    KeyAscii = 0
                   cmdClose_Click
            End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 13 Then
            '   cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

Private Sub Form_Activate()
On Error GoTo kjdksjk

nRet = VerificaAcesso("CadastroProdutos")

If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
            dbgrid1.SetFocus
            datPrimaryRs.RecordSource = "select * from cores where loja=" & Form1.lojaAtual.Recordset!codigo & " order by descricao"
            datPrimaryRs.Refresh
Exit Sub
kjdksjk:
MsgBox Err.Description

End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo fkdkjkjk

If KeyCode >= 32 Then

   datPrimaryRs.Recordset.MoveFirst
   datPrimaryRs.Recordset.Find ("descricao LIKE '" & Text1 & "*'")
   If datPrimaryRs.Recordset.EOF Then
      MsgBox "Cor não cadastrada"
      datPrimaryRs.Recordset.MoveFirst
   End If
End If
If KeyCode = 13 Then
   cmdAdd.SetFocus
End If
Exit Sub
fkdkjkjk:
MsgBox Err.Description
Resume Next

End Sub
