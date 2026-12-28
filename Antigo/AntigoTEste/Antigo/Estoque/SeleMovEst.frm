VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form SeleMovEst 
   BackColor       =   &H80000006&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Mercadorias em estoque"
   ClientHeight    =   4230
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11970
   Icon            =   "SeleMovEst.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4230
   ScaleWidth      =   11970
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid Gradedeprodutos 
      Bindings        =   "SeleMovEst.frx":1CFA
      Height          =   3555
      Left            =   6615
      TabIndex        =   4
      Top             =   120
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   6271
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "cor"
         Caption         =   "Cor"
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
         DataField       =   "tamanho"
         Caption         =   "Tamanho"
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
         DataField       =   "estoqueinicial"
         Caption         =   "Estoque"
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
         DataField       =   "referencia"
         Caption         =   "Referencia"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   959,811
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1665,071
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "SeleMovEst.frx":1D17
      Height          =   3555
      Left            =   75
      TabIndex        =   3
      Top             =   120
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   6271
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Codigo"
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
         DataField       =   "nome"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   5100,095
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   390
      Left            =   720
      Top             =   2160
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   688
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
      RecordSource    =   "select * from cadproduto WHERE CODIGO = NULL order by nome"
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
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   8040
      Top             =   2880
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   1785
      TabIndex        =   1
      Top             =   3810
      Width           =   2115
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Selecionar Produto"
      Height          =   360
      Left            =   3960
      TabIndex        =   0
      Top             =   3817
      Width           =   1890
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   390
      Left            =   5145
      Top             =   1560
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   688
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
      RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin VB.TextBox naofaz 
      Height          =   495
      Left            =   6360
      TabIndex        =   6
      Text            =   "S"
      Top             =   1920
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox tipo 
      Height          =   495
      Left            =   1095
      TabIndex        =   7
      Text            =   "M"
      Top             =   1005
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox chaveid 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   1230
      TabIndex        =   5
      Top             =   1260
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar Descrição"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   60
      TabIndex        =   2
      Top             =   3855
      Width           =   1875
   End
End
Attribute VB_Name = "SeleMovEst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public NumRegSele As Currency
Public naoletecla  As Integer
Public FormConsulta As String
Public FormTabela As String

Private Sub chaveid_Change()
On Error GoTo eorork
    tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(chaveid)
    tabeladegrades.Refresh
Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo rorork
If FormConsulta = "MovEstoque" Then
    If tabeladegrades.Recordset.AbsolutePosition > 0 Then
        nQuantEscolhida = InputBox("Informe a quantidade desejada:", "Quantidade em Estoque", "1")
        If Not nQuantEscolhida Like "*#*" Then
           Exit Sub
        End If
        If nQuantEscolhida <= 0 Then
            Exit Sub
        End If
        If tipo = "M" Then
           With MovProdEst.data1.Recordset
                If NumRegSele > 0 Then
                  .AddNew
                Else
                   NumRegSele = 1
                End If
                !codigo = Val(MovProdEst.txtFields(0))
                !codprod = tabeladegrades.Recordset!CHAVEUNICA
                !codigopai = datPrimaryrs.Recordset!codigo
                !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                !codtam = IIf(IsNull(tabeladegrades.Recordset!tamanho) = True, "", tabeladegrades.Recordset!tamanho)
                !descricao = datPrimaryrs.Recordset!Nome
                !nomemov = MovProdEst.dbcombo1
                !tipomov = MovProdEst.tipome
                !codmov = MovProdEst.txtFields(2)
                !Data = MovProdEst.MaskEdBox1
                !Loja = Form1.lojaAtual.Recordset!codigo
                !quantidade = nQuantEscolhida
                !preco = RetornaPrecoVenda(tabeladegrades.Recordset!CHAVEUNICA)
                !total = !preco * nQuantEscolhida
                !ref = tabeladegrades.Recordset!Referencia
                MovProdEst.data1.Recordset.Update
           End With
        ElseIf tipo = "R" Then
            With ReqMercadorias.data1.Recordset
                If NumRegSele > 0 Then
                  .AddNew
                Else
                   NumRegSele = 1
                End If
                 !codigo = Val(ReqMercadorias.txtFields(0))
                 !codprod = tabeladegrades.Recordset!CHAVEUNICA
                 !codigopai = datPrimaryrs.Recordset!codigo
                 !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                 !codtam = IIf(IsNull(tabeladegrades.Recordset!tamanho) = True, "", tabeladegrades.Recordset!tamanho)
                 !descricao = datPrimaryrs.Recordset!Nome
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !quantidade = nQuantEscolhida
                 !preco = RetornaPrecoVenda(tabeladegrades.Recordset!CHAVEUNICA)
                 !total = !preco * nQuantEscolhida
                 !ref = tabeladegrades.Recordset!Referencia
                 ReqMercadorias.data1.Recordset.Update
            End With
        Else
            With Transferencia.data1.Recordset
                If NumRegSele > 0 Then
                  .AddNew
                Else
                   NumRegSele = 1
                End If
                 !codigo = Val(Transferencia.txtFields(0))
                 !codprod = tabeladegrades.Recordset!CHAVEUNICA
                 !codigopai = datPrimaryrs.Recordset!codigo
                 !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                 !codtam = IIf(IsNull(tabeladegrades.Recordset!tamanho) = True, "", tabeladegrades.Recordset!tamanho)
                 !descricao = datPrimaryrs.Recordset!Nome
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !quantidade = nQuantEscolhida
                 !preco = RetornaPrecoVenda(tabeladegrades.Recordset!CHAVEUNICA)
                 !total = !preco * nQuantEscolhida
                 !ref = tabeladegrades.Recordset!Referencia
                 Transferencia.data1.Recordset.Update
            End With
        End If

    End If
ElseIf FormConsulta = "Promoção" Then
    MudarDesconto.CodigoProduto = datPrimaryrs.Recordset!Nome
    Unload Me
End If
Exit Sub
rorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datPrimaryRs_Reposition()
tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & datPrimaryrs.Recordset!codigo & "'"
tabeladegrades.Refresh
naoletecla = 0
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    
 If KeyAscii = 13 Then
    KeyAscii = 0
    Command1_Click
 End If
 If KeyAscii = 27 Then
      KeyAscii = 0
     Timer1.Enabled = False
     Unload Me
 End If

End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjsk
If KeyCode = vbKeyRight Then
   gradedeprodutos.SetFocus
   Exit Sub
End If
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 Exit Sub
skjsk:
 MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo erorlfk
        If FormConsulta = "MovEstoque" Then
            If naofaz = "S" Then
               If tipo = "M" Then
                  Text1 = MovProdEst.data1.Recordset!descricao
               ElseIf tipo = "R" Then
                  Text1 = ReqMercadorias.data1.Recordset!descricao
               Else
                  Text1 = Transferencia.data1.Recordset!descricao
               End If
            Else
               naofaz = "S"
               datPrimaryrs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE codigo=" & Val(Transferencia.data1.Recordset!descricao) & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
               datPrimaryrs.Refresh
               Text1.SetFocus
               NumRegSele = 0
               Exit Sub
            End If
        End If
        datPrimaryrs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
        datPrimaryrs.Refresh
        If datPrimaryrs.Recordset.RecordCount > 0 Then
            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(MovProdEst.TABELAATIVA) & " WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(datPrimaryrs.Recordset!CHAVEUNICA)
            tabeladegrades.Refresh
        End If
        Text1.SetFocus
        SendKeys "{end}"
        NumRegSele = 0
Exit Sub
erorlfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
            If IsNull(MovProdEst.data1.Recordset!descricao) Then
               MovProdEst.data1.Recordset.Delete
               If MovProdEst.data1.Recordset.RecordCount > 0 Then
                 MovProdEst.data1.Recordset.MovePrevious
               End If
            End If
Timer1.Enabled = False

End Sub

Private Sub gradedeprodutos_DblClick()
            Command1_Click
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Command1_Click
            End If
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyLeft Then
               dbgrid1.SetFocus
            End If
          
            If KeyCode = 27 Then
     Unload Me
 End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Command1_Click
            End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)

On Error GoTo RJKRJK
   If KeyCode = vbKeyRight Then
      gradedeprodutos.SetFocus
      Exit Sub
   End If
   If KeyCode >= 32 Then
      datPrimaryrs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
      datPrimaryrs.Refresh
   End If
   If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
      dbgrid1.SetFocus
   End If
 If KeyCode = 27 Then
    Timer1.Enabled = False
    Unload Me
 End If
Exit Sub
RJKRJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Timer1_Timer()
          '  gradedeprodutos.Refresh
          '  Label3 = ""
End Sub
