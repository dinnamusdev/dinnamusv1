VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ValoresEmCaixa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resumo de Valores em Caixa"
   ClientHeight    =   4620
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7620
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4620
   ScaleWidth      =   7620
   StartUpPosition =   2  'CenterScreen
   Begin MSDataListLib.DataCombo dcContas 
      Height          =   315
      Left            =   2475
      TabIndex        =   2
      Top             =   3945
      Width           =   3555
      _ExtentX        =   6271
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   330
      Left            =   6150
      TabIndex        =   4
      Top             =   3630
      Width           =   1140
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&OK"
      Height          =   330
      Left            =   6150
      TabIndex        =   3
      Top             =   3990
      Width           =   1140
   End
   Begin VB.ComboBox cbCaixas 
      Height          =   315
      Left            =   2475
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   3615
      Width           =   3570
   End
   Begin VB.TextBox txtValores 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   180
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   285
      Width           =   7260
   End
   Begin VB.Label Label3 
      Caption         =   "Conta de Saida do Caixa"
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
      Left            =   180
      TabIndex        =   7
      Top             =   3960
      Width           =   2280
   End
   Begin VB.Label Label2 
      Caption         =   "Caixas Disponíveis"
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
      Left            =   210
      TabIndex        =   6
      Top             =   45
      Width           =   1740
   End
   Begin VB.Label Label1 
      Caption         =   "Caixa para a Retirada:"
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
      Left            =   195
      TabIndex        =   5
      Top             =   3645
      Width           =   2160
   End
End
Attribute VB_Name = "ValoresEmCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Public clValoreEmCaixa As clValoresCaixa
Public nValorARetirar As Currency



Private Sub Command1_Click()
On Error GoTo SDKJSK

If clValoreEmCaixa(cbCaixas.ListIndex + 1).valor < nValorARetirar Then
   MsgBox "O Valor disponível no caixa selecionado " & vbCrLf & vbCrLf & "NÃO É SUFICIENTE PARA PERMITIR ESTA RETIRADA", vbInformation, "Valor Insuficiente"
   Exit Sub
End If

If Len(Trim(dcContas.BoundText)) = 0 Then
   MsgBox "É obrigatório a escolha de uma conta de saída", vbInformation, "Conta não informada"
   Exit Sub
End If
cContaCaixaSelecionadaRetirada = dcContas.BoundText
cDescContaCaixaSelecionadaRetirada = dcContas
nCaixaSelecionadoRetirada = cbCaixas.ListIndex + 1

Unload Me
 

Exit Sub
SDKJSK:
MsgBox Err.Description

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Activate()
On Error GoTo skdjsk
AbrirConexaoUniversal
Set dcContas.RowSource = cnConexaoUniversal.Execute("select conta,descricao from planodecontas where loja=" & RetornaCodigoLojaMatriz & " and tipo='Saída' and origem='A' order by descricao")
dcContas.BoundColumn = "conta"
dcContas.ListField = "Descricao"


txtValores = "=========================================================" & vbCrLf & _
             "RESUMO DE VALORES DO(S) CAIXA(S) ABERTO(S)" & vbCrLf & _
             "=========================================================" & vbCrLf & _
             "CAIXA                 OPERADOR                      VALOR" & vbCrLf & _
             "=========================================================" & vbCrLf
             


For i = 1 To clValoreEmCaixa.Count

    txtValores = txtValores & Format(clValoreEmCaixa(i).codigo, "00") & "-" & Padr(Left(clValoreEmCaixa(i).NomeCaixa, 16), 19, " ") & _
                 Padr(clValoreEmCaixa(i).NomeOperador, 24, " ") & Padl(Format(clValoreEmCaixa(i).valor, "###,##0.00"), 11, " ") & vbCrLf
                 
    cbCaixas.AddItem Format(clValoreEmCaixa(i).codigo, "00") & "-" & Padr(Left(clValoreEmCaixa(i).NomeCaixa, 16), 19, " ")
     
Next

txtValores = txtValores & "=========================================================" & vbCrLf
cbCaixas.SetFocus
SendKeys "{down}"
Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

 
Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal True
End Sub
