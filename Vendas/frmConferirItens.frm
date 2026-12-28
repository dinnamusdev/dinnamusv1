VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmConferirItens 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Conferir Itens da Venda"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12090
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   12090
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdReconferir 
      Caption         =   "Re-Conferir - [ F5 ]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   2850
      Picture         =   "frmConferirItens.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   5880
      Width           =   2100
   End
   Begin VB.CommandButton cmdRecontarItem 
      Caption         =   "Re-Contar ITEM - [ F4 ]"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   285
      Picture         =   "frmConferirItens.frx":1082
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   5880
      Width           =   2130
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&FECHAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   990
      Left            =   10080
      Picture         =   "frmConferirItens.frx":2104
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   5865
      Width           =   1725
   End
   Begin VB.Frame Frame2 
      Height          =   120
      Left            =   -45
      TabIndex        =   15
      Top             =   1815
      Width           =   12225
   End
   Begin VB.Frame Frame1 
      Height          =   120
      Left            =   7200
      TabIndex        =   14
      Top             =   -240
      Width           =   11640
   End
   Begin VB.TextBox txtQTFalta 
      Alignment       =   2  'Center
      BackColor       =   &H000000FF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   660
      Left            =   10290
      Locked          =   -1  'True
      TabIndex        =   12
      Text            =   "99"
      Top             =   1005
      Width           =   1545
   End
   Begin VB.TextBox txtQTConf 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   660
      Left            =   8610
      Locked          =   -1  'True
      TabIndex        =   11
      Text            =   "99"
      Top             =   1020
      Width           =   1575
   End
   Begin VB.TextBox txtQTVendida 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   660
      Left            =   6870
      Locked          =   -1  'True
      TabIndex        =   10
      Text            =   "99"
      Top             =   1020
      Width           =   1590
   End
   Begin VB.TextBox txtLocalizar 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3645
      TabIndex        =   3
      Top             =   1020
      Width           =   2985
   End
   Begin MSDataGridLib.DataGrid dbgItens 
      Height          =   3540
      Left            =   150
      TabIndex        =   0
      Top             =   2100
      Width           =   11820
      _ExtentX        =   20849
      _ExtentY        =   6244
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "seq"
         Caption         =   "Seq"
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
         DataField       =   "ref"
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
      BeginProperty Column02 
         DataField       =   "descricao"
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
      BeginProperty Column03 
         DataField       =   "complemento"
         Caption         =   "Complemento"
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
      BeginProperty Column04 
         DataField       =   "quantidade"
         Caption         =   "QT.Vendida"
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
      BeginProperty Column05 
         DataField       =   "qtconf"
         Caption         =   "QtConf"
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
      BeginProperty Column06 
         DataField       =   "QT_DIF_2"
         Caption         =   "Falta"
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
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1665,071
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   4320
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2069,858
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   810,142
         EndProperty
      EndProperty
   End
   Begin VB.Label lblSEQ 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   525
      Left            =   3675
      TabIndex        =   21
      Top             =   270
      Width           =   2985
   End
   Begin VB.Label Label10 
      BackColor       =   &H00E0E0E0&
      Caption         =   "PASSE O PRODUTO >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   450
      Left            =   285
      TabIndex        =   18
      Top             =   1140
      Width           =   3210
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C0FFFF&
      Caption         =   "SEQUENCIA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   345
      TabIndex        =   17
      Top             =   300
      Width           =   2505
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TOTAIS DA VENDA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6750
      TabIndex        =   9
      Top             =   150
      Width           =   5160
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "FALTA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10290
      TabIndex        =   8
      Top             =   645
      Width           =   1560
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CONFERIDO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   8610
      TabIndex        =   7
      Top             =   660
      Width           =   1575
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "VENDIDO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6870
      TabIndex        =   6
      Top             =   660
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1245
      Left            =   6750
      TabIndex        =   5
      Top             =   525
      Width           =   5160
   End
   Begin VB.Label Label3 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   150
      TabIndex        =   4
      Top             =   930
      Width           =   6585
   End
   Begin VB.Label lblVenda 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "9999999999"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   735
      Left            =   4500
      TabIndex        =   1
      Top             =   3810
      Width           =   3165
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   150
      TabIndex        =   2
      Top             =   165
      Width           =   6600
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1215
      Left            =   165
      TabIndex        =   13
      Top             =   5730
      Width           =   11805
   End
End
Attribute VB_Name = "frmConferirItens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public bEntregue As Boolean
Public Seq As String
Private bFormActive As Boolean
Public CodigoVenda As Double

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdReconferir_Click()
On Error GoTo kjaksjak
If bEntregue Then
    MsgBox "NOTA JA ESTÁ ENTREGUE", vbExclamation, "OPERAÇÃO NÃO AUTORIZADA"
    Exit Sub
End If


Dim Tmp As New ADODB.Recordset

Set Tmp = dbgItens.DataSource

If Tmp.AbsolutePosition > 0 Then

    If MsgBox("DESEJA ZERAR ESTA CONFERÊNCIA ?", vbQuestion + vbYesNo) = vbYes Then
        Reconferir lblVenda
        AtualizarGrid
        AtualizarTotais
        txtLocalizar.SetFocus
    End If

End If


Exit Sub
kjaksjak:
MsgBox Err.Description
End Sub

Function Reconferir(CodigoVendaSelecionada As Double) As Boolean
On Error GoTo sdkskj

Reconferir = dDaoDinnamusGeral.ExecutaSQL("update  itensorc set qtconf=0 where codigo=" & CodigoVendaSelecionada)


Exit Function

sdkskj:
MsgBox Err.Description
End Function
Function Reconferir_Item(CodigoVendaSelecionada As Double, IGChaveUnica As Double) As Boolean
On Error GoTo sdkskj

Reconferir_Item = dDaoDinnamusGeral.ExecutaSQL("update  itensorc set qtconf=0 where codprod =" & IGChaveUnica & " AND codigo=" & CodigoVendaSelecionada)


Exit Function

sdkskj:
MsgBox Err.Description
End Function


Private Sub cmdRecontarItem_Click()
On Error GoTo kjaksjak
If bEntregue Then
    MsgBox "NOTA JA ESTÁ ENTREGUE", vbExclamation, "OPERAÇÃO NÃO AUTORIZADA"
    Exit Sub
End If

Dim Tmp As New ADODB.Recordset

Set Tmp = dbgItens.DataSource

If Tmp.AbsolutePosition > 0 Then

    If MsgBox("DESEJA ZERAR A CONFERÊNCIA DESTE ITEM [ " & Tmp.Fields("DESCRICAO").Value & " ]?", vbQuestion + vbYesNo) = vbYes Then
        Reconferir_Item lblVenda, Tmp.Fields("codprod").Value
        AtualizarGrid
        AtualizarTotais
        txtLocalizar.SetFocus
    End If

End If


Exit Sub
kjaksjak:
MsgBox Err.Description

End Sub

Private Sub dbgItens_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    cmdFechar_Click
ElseIf KeyCode = vbKeyF4 Then
    cmdRecontarItem_Click
ElseIf KeyCode = vbKeyF5 Then
    cmdReconferir_Click
End If
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    If Not IniciarUI Then Unload Me
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdjskj

Set cnConexaoUniversal = dDaoDinnamusGeral.GetObjetoConexao

lblVenda = CodigoVenda
lblSEQ = Seq
AtualizarGrid

AtualizarTotais

txtLocalizar.SetFocus

IniciarUI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Sub AtualizarGrid()
Set dbgItens.DataSource = dDaoDinnamusGeral.GerarResultSet("select codprod, idunico,seq,ref,descricao,ltrim(isnull(nomecor,'') + ' ' + isnull(codtam,'')) complemento,quantidade,qtconf , isnull(quantidade,0) - isnull(qtconf,0) qtdif, CASE WHEN isnull(quantidade,0) - isnull(qtconf,0) =0 THEN '* OK *' ELSE CAST(isnull(quantidade,0) - isnull(qtconf,0) AS VARCHAR) END QT_DIF_2 from  itensorc where codigo=" & CodigoVenda)
End Sub

Sub AtualizarTotais()


On Error GoTo skdjskj

Dim rstTmpa As New ADODB.Recordset

Set rstTmpa = dDaoDinnamusGeral.GerarResultSet("select isnull(sum(quantidade),0) qt_venda ,isnull(sum(qtconf),0) qt_conf , isnull(sum(quantidade),0) - isnull(sum(qtconf),0) qt_dif from  itensorc where codigo=" & CodigoVenda)
If rstTmpa.RecordCount > 0 Then
    txtQTVendida = rstTmpa.Fields("qt_venda").Value
    txtQTConf = rstTmpa.Fields("qt_conf").Value
    If (rstTmpa.Fields("qt_dif").Value = 0) Then
        txtQTFalta = "* OK *"
        txtQTFalta.BackColor = ColorConstants.vbBlue
    Else
       txtQTFalta = rstTmpa.Fields("qt_dif").Value
       txtQTFalta.BackColor = ColorConstants.vbRed
    End If
    

End If



Exit Sub
skdjskj:
MsgBox Err.Description




End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    cmdFechar_Click
ElseIf KeyCode = vbKeyF4 Then
    cmdRecontarItem_Click
ElseIf KeyCode = vbKeyF5 Then
    cmdReconferir_Click
End If

End Sub

Private Sub txtLocalizar_KeyPress(KeyAscii As Integer)
On Error GoTo sdshdjh


If KeyAscii = 13 Then
   If bEntregue Then
        MsgBox "NOTA JA ESTÁ ENTREGUE", vbExclamation, "OPERAÇÃO NÃO AUTORIZADA"
        Exit Sub
    End If

   Dim cCodigoLocalizar As String
   If Len(Trim(DeixarSomenteNumero(txtLocalizar))) > 0 Then
       
      If Len(Trim(DeixarSomenteNumero(txtLocalizar))) <= 10 Then
         MsgBox "O código do produto não pode ser menor que 10 dígitos", vbExclamation
         Exit Sub
      End If
      
      cCodigoLocalizar = txtLocalizar
   Else
      MsgBox "A Pesquisa so aceita numeros", vbExclamation
      txtLocalizar = ""
      Exit Sub
   End If
   
   Dim pProduto As New Produto
   Set pProduto = LocalizarProduto(txtLocalizar)
   If pProduto.CP_Codigo > 0 Then
     If LocalizarProduto_Venda(pProduto.IG_ChaveUnica, CodigoVenda) Then
        Dim rstTmp As New ADODB.Recordset
        Set rstTmp = dbgItens.DataSource
        If rstTmp.RecordCount > 0 Then
           If IncluirProduto(pProduto.IG_ChaveUnica, CodigoVenda) Then
              txtLocalizar = ""
           End If
        End If
      Else
         MsgBox "O PRODUTO NÃO FOI LOCALIZADO NESTA VENDA", vbExclamation
      End If
   Else
        MsgBox "O PRODUTO NÃO FOI LOCALIZADO", vbExclamation
        txtLocalizar = ""
   End If
       
   
   
End If


Exit Sub
sdshdjh:
MsgBox Err.Description


End Sub
Function IncluirProduto(IGChaveUnica As Double, CodigoVendaSelecionada As Double) As Boolean
On Error GoTo sdkjsk

Dim tstTmp As New ADODB.Recordset

Set tstTmp = dDaoDinnamusGeral.GerarResultSet("select idunico from itensorc where codigo=" & CodigoVendaSelecionada & " and isnull(quantidade,0) > isnull(qtconf,0) and codprod =" & IGChaveUnica)
If tstTmp.RecordCount > 0 Then
    dDaoDinnamusGeral.ExecutaSQL "UPDATE ITENSORC SET QTCONF = ISNULL(QTCONF,0) +1 WHERE IDUNICO =" & tstTmp.Fields("IDUNICO").Value
    AtualizarTotais
    AtualizarGrid
    IncluirProduto = True
Else
    MsgBox "O PRODUTO JÁ ESTA CONFERIDO", vbExclamation
    txtLocalizar = ""
End If


Exit Function
sdkjsk:
MsgBox Err.Description

End Function

Function LocalizarProduto(txtCodigoProduto As String) As Produto
On Error GoTo sdkjsk
Dim pProduto As New Produto

Set pProduto = brMetodosDeNegocio.ConsultarProdutos(Form1.lojaAtual.Recordset!Codigo, txtCodigoProduto, True, RetornaCodigoTabelaDePreco(dDaoDinnamusGeral.GetObjetoConexao), , , , RetornaCodigoFilialPadrao(Form1.lojaAtual.Recordset.Fields("codigo").Value))

Set LocalizarProduto = pProduto

Exit Function
sdkjsk:
MsgBox Err.Description
End Function


Function LocalizarProduto_Venda(IGChaveUnica As Double, CodigoVendaSelecionada As Double) As Boolean
On Error GoTo sdkjsk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoDinnamusGeral.GerarResultSet("select 1 from itensorc where codprod =" & IGChaveUnica & " and codigo=" & CodigoVendaSelecionada)
If rstTmp.RecordCount > 0 Then
   LocalizarProduto_Venda = True
End If


Exit Function
sdkjsk:
MsgBox Err.Description
End Function

