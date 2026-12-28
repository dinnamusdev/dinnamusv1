VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmProdutosSelecionados 
   Caption         =   "Lista de Produtos Selecionados"
   ClientHeight    =   4125
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7050
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4125
   ScaleWidth      =   7050
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdRemoverItem 
      Caption         =   "&Remover da Lista"
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   3360
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   495
      Left            =   5520
      TabIndex        =   1
      Top             =   3360
      Width           =   1335
   End
   Begin MSDataGridLib.DataGrid dbgProdutosSelecionados 
      Height          =   3015
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   5318
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "Produto"
         Caption         =   "Produto"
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
         DataField       =   "Quantidade"
         Caption         =   "Quantidade"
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
            ColumnWidth     =   4559,811
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmProdutosSelecionados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public clProdutosSelecionados As New Collection
Private adoProduto As New ADODB.Recordset

Private Sub cmdRemoverItem_Click()
On Error GoTo skdjsk

If adoProduto.AbsolutePosition > 0 Then
    If MsgBox("Confirma a remoção do item da Lista de produtos ?", vbYesNo + vbQuestion, "Exclusão de Item") = vbYes Then
       clProdutosSelecionados.Remove adoProduto!Sequencia
       adoProduto.Delete
    End If
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   
   Command1_Click
End If
   
   

End Sub

Private Sub Form_Load()
If Not Inicializar_UI() Then
   MsgBox "Não foi possível inicializar o Grid", vbInformation

End If
End Sub
Function Inicializar_UI() As Boolean
On Error GoTo skdjsk

If Inicializar_Grid() Then
   Inicializar_UI = Popular_Grid()
End If

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function Inicializar_Grid() As Boolean
On Error GoTo skdskjdk
Set adoProduto = New ADODB.Recordset
With adoProduto.Fields
    .Append "Sequencia", adInteger
    .Append "Produto", adVarChar, 100
    .Append "Quantidade", adCurrency
End With

adoProduto.Open , , adOpenStatic, adLockBatchOptimistic

Inicializar_Grid = True

Exit Function
skdskjdk:
 MsgBox Err.Description
End Function

Function Popular_Grid() As Boolean
On Error GoTo skdskjdk
Dim pProduto As New Produto

For i = 1 To clProdutosSelecionados.Count
    Set pProduto = clProdutosSelecionados(i)
    With pProduto
         adoProduto.AddNew
         adoProduto!Sequencia = i
         adoProduto!Produto = pProduto.CP_Nome & " " & IIf(Len(Trim(pProduto.IG_NomeCor)) > 0, pProduto.IG_NomeCor, "") & " " & IIf(Len(Trim(pProduto.IG_CodTam)) > 0, pProduto.IG_CodTam, "")
         adoProduto!Quantidade = pProduto.IG_QuantidadeInformada
    End With
Next

Set dbgProdutosSelecionados.DataSource = adoProduto

Popular_Grid = True

Exit Function
skdskjdk:
 MsgBox Err.Description
 Resume Next
End Function
