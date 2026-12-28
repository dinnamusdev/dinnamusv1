VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Begin VB.Form frmReciboCheque 
   Caption         =   "Recibo de Pagamento de Cheque"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8070
   LinkTopic       =   "Form2"
   ScaleHeight     =   6285
   ScaleWidth      =   8070
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCodCliente 
      Height          =   360
      Left            =   2610
      TabIndex        =   2
      Top             =   1110
      Width           =   1110
   End
   Begin Crystal.CrystalReport crVisao 
      Left            =   2280
      Top             =   5715
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "cheques_recibo.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox txtCliente 
      Height          =   360
      Left            =   3750
      TabIndex        =   3
      Top             =   1110
      Width           =   4155
   End
   Begin VB.TextBox txtCheques 
      Height          =   945
      Left            =   195
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   1860
      Width           =   7710
   End
   Begin MSMask.MaskEdBox mskData 
      Height          =   360
      Left            =   180
      TabIndex        =   0
      Top             =   1110
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   635
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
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
      Height          =   525
      Left            =   6675
      TabIndex        =   7
      Top             =   5580
      Width           =   1260
   End
   Begin VB.Frame Frame1 
      Height          =   45
      Left            =   -75
      TabIndex        =   12
      Top             =   5475
      Width           =   8190
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   165
      TabIndex        =   6
      Top             =   5580
      Width           =   1260
   End
   Begin VB.TextBox txtOBS 
      Height          =   2055
      Left            =   180
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   3180
      Width           =   7710
   End
   Begin MSMask.MaskEdBox mskValor 
      Height          =   360
      Left            =   1410
      TabIndex        =   1
      Top             =   1110
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   635
      _Version        =   393216
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Label Label6 
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   2685
      TabIndex        =   14
      Top             =   765
      Width           =   795
   End
   Begin VB.Label Label5 
      Caption         =   "Cheques"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   165
      TabIndex        =   13
      Top             =   1515
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "Data"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   195
      TabIndex        =   11
      Top             =   795
      Width           =   795
   End
   Begin VB.Label Label3 
      Caption         =   "Observações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   165
      TabIndex        =   10
      Top             =   2805
      Width           =   1695
   End
   Begin VB.Label Label2 
      Caption         =   "Recibo Quitação de Cheque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   225
      TabIndex        =   9
      Top             =   255
      Width           =   4095
   End
   Begin VB.Label Label1 
      Caption         =   "Valor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1455
      TabIndex        =   8
      Top             =   765
      Width           =   795
   End
End
Attribute VB_Name = "frmReciboCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Function ValorTotalCheques() As Currency
On Error GoTo djskdjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Orcamento.dDaoDinnamus.GerarResultSet("select sum(valor) valor from cheques where codcliente ='" & txtCodCliente & "' and numerocheque in " & ListarCheques)
With rstTmp
    If .AbsolutePosition > 0 Then
        mskValor = .Fields("valor").Value
    End If
End With

Exit Function
djskdjk:
MsgBox Err.Description

End Function
Private Function ListarCheques() As String
On Error GoTo djskdjk
Dim cCheques As String
Dim vrLista As Variant
cCheques = ""
vrLista = Split(Replace(txtCheques, "Cheque :", ""), vbCrLf)
For i = 0 To UBound(vrLista) - 1
    cCheques = cCheques & "'" & LTrim(RTrim(vrLista(i))) & "'" & IIf(i < UBound(vrLista) - 1, ",", "")
Next
cCheques = "(" & cCheques & ")"

ListarCheques = cCheques

Exit Function
djskdjk:
MsgBox Err.Description
End Function


Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdImprimir_Click()
On Error GoTo djskdjk
Dim cCheques As String
Dim vrLista As Variant
cCheques = ""
vrLista = Split(Replace(txtCheques, "Cheque :", ""), vbCrLf)
For i = 0 To UBound(vrLista) - 1
    cCheques = cCheques & "'" & LTrim(RTrim(vrLista(i))) & "'" & IIf(i < UBound(vrLista) - 1, ",", "")
Next
cCheques = "[" & cCheques & "]"

LogarRelatorio crVisao
crVisao.ParameterFields(0) = "numerocheques;" & cCheques & ";true"
crVisao.ParameterFields(1) = "obs;" & txtOBS & ";true"
crVisao.ParameterFields(2) = "valor;" & Replace(mskValor, ",", ".") & ";true"
crVisao.ParameterFields(3) = "cliente;" & txtCliente & ";true"
crVisao.ParameterFields(4) = "codcliente;" & txtCodCliente & ";true"
crVisao.Action = 1

Exit Sub
djskdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
ValorTotalCheques
End Sub

