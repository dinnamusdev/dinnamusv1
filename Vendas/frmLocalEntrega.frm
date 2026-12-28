VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmLocalEntrega 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Local Entrega"
   ClientHeight    =   5085
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6810
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5085
   ScaleWidth      =   6810
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   3795
      Picture         =   "frmLocalEntrega.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4230
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar"
      Height          =   765
      Left            =   2010
      Picture         =   "frmLocalEntrega.frx":0C02
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4230
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Endereço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2790
      Left            =   60
      TabIndex        =   16
      Top             =   1365
      Width           =   6675
      Begin VB.TextBox txtOBS 
         DataField       =   "OBS"
         Height          =   885
         Left            =   1170
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   1800
         Width           =   5370
      End
      Begin VB.TextBox txtFone 
         DataField       =   "Entrega_fone"
         Height          =   285
         Left            =   1155
         MaxLength       =   100
         TabIndex        =   8
         Top             =   1425
         Width           =   2175
      End
      Begin VB.TextBox txtUF 
         DataField       =   "Entrega_uf"
         Height          =   285
         Left            =   1155
         MaxLength       =   2
         TabIndex        =   6
         Top             =   1065
         Width           =   510
      End
      Begin VB.TextBox txtCEP 
         DataField       =   "Entrega_cep"
         Height          =   285
         Left            =   4365
         MaxLength       =   20
         TabIndex        =   7
         Top             =   1065
         Width           =   2175
      End
      Begin VB.TextBox txtEnd 
         DataField       =   "Entrega_Endereco"
         Height          =   285
         Left            =   1155
         MaxLength       =   200
         TabIndex        =   3
         Top             =   330
         Width           =   5385
      End
      Begin VB.TextBox txtBairro 
         DataField       =   "Entrega_bairro"
         Height          =   285
         Left            =   1155
         MaxLength       =   100
         TabIndex        =   4
         Top             =   690
         Width           =   2175
      End
      Begin VB.TextBox txtCidade 
         DataField       =   "Entrega_cidade"
         Height          =   285
         Left            =   4365
         MaxLength       =   200
         TabIndex        =   5
         Top             =   690
         Width           =   2175
      End
      Begin VB.Label Label11 
         BackColor       =   &H00D7EBF0&
         Caption         =   "OBS"
         Height          =   195
         Left            =   225
         TabIndex        =   26
         Top             =   1830
         Width           =   945
      End
      Begin VB.Label Label10 
         BackColor       =   &H00D7EBF0&
         Caption         =   "Fone"
         Height          =   195
         Left            =   225
         TabIndex        =   22
         Top             =   1455
         Width           =   945
      End
      Begin VB.Label Label8 
         BackColor       =   &H00D7EBF0&
         Caption         =   "UF"
         Height          =   195
         Left            =   210
         TabIndex        =   21
         Top             =   1095
         Width           =   945
      End
      Begin VB.Label Label7 
         BackColor       =   &H00D7EBF0&
         Caption         =   "CEP"
         Height          =   195
         Left            =   3420
         TabIndex        =   20
         Top             =   1095
         Width           =   945
      End
      Begin VB.Label Label6 
         BackColor       =   &H00D7EBF0&
         Caption         =   "Endereço"
         Height          =   195
         Left            =   210
         TabIndex        =   19
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label5 
         BackColor       =   &H00D7EBF0&
         Caption         =   "Bairro"
         Height          =   195
         Left            =   210
         TabIndex        =   18
         Top             =   720
         Width           =   945
      End
      Begin VB.Label Label4 
         BackColor       =   &H00D7EBF0&
         Caption         =   "Cidade"
         Height          =   195
         Left            =   3420
         TabIndex        =   17
         Top             =   720
         Width           =   945
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1290
      Left            =   60
      TabIndex        =   12
      Top             =   75
      Width           =   6675
      Begin MSDataListLib.DataCombo txtNome 
         DataField       =   "Entrega_nome"
         Height          =   315
         Left            =   1155
         TabIndex        =   2
         Top             =   900
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.CommandButton cmdLimpar 
         Caption         =   "&Limpar Campos"
         Height          =   315
         Left            =   4350
         TabIndex        =   25
         Top             =   540
         Width           =   2175
      End
      Begin VB.CommandButton cmdConsultarCPF 
         Caption         =   "Consultar &CPF"
         Height          =   315
         Left            =   1155
         TabIndex        =   24
         Top             =   540
         Width           =   1845
      End
      Begin VB.TextBox txtRG 
         DataField       =   "Entrega_rg"
         Height          =   285
         Left            =   4350
         MaxLength       =   100
         TabIndex        =   1
         Top             =   255
         Width           =   2175
      End
      Begin VB.TextBox txtCPF 
         DataField       =   "Entrega_cpf"
         Height          =   285
         Left            =   1155
         MaxLength       =   100
         TabIndex        =   0
         Top             =   255
         Width           =   1860
      End
      Begin VB.Label Label3 
         BackColor       =   &H00D7EBF0&
         Caption         =   "RG/IE"
         Height          =   195
         Left            =   3420
         TabIndex        =   15
         Top             =   285
         Width           =   945
      End
      Begin VB.Label Label2 
         BackColor       =   &H00D7EBF0&
         Caption         =   "CNPJ/CPF"
         Height          =   195
         Left            =   210
         TabIndex        =   14
         Top             =   285
         Width           =   945
      End
      Begin VB.Label Label1 
         BackColor       =   &H00D7EBF0&
         Caption         =   "Nome"
         Height          =   195
         Left            =   210
         TabIndex        =   13
         Top             =   930
         Width           =   660
      End
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   30
      TabIndex        =   23
      Top             =   4200
      Width           =   6705
   End
End
Attribute VB_Name = "frmLocalEntrega"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoVenda As Double
Public dDao As New DAO_DinnamuS.conexao
Public rstDadosEntrega As New ADODB.Recordset

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdConsultarCPF_Click()
On Error GoTo skdjsk

    If Len(Trim(txtCPF)) > 0 Then
       CarregarDadosDaUltimoCompra LTrim(RTrim(Replace(Replace(txtCPF, ".", ""), "-", "")))
       
    End If
    
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdLimpar_Click()
txtBairro = ""
txtNome = ""
txtCEP = ""
txtCidade = ""
txtCPF = ""
txtRG = ""
txtEnd = ""
txtRG = ""
txtFone = ""
txtUF = ""
txtOBs = ""
txtCPF.SetFocus

End Sub

Private Sub cmdUpdate_Click()
On Error GoTo skdjsk

rstDadosEntrega.Fields(txtBairro.DataField).Value = txtBairro
rstDadosEntrega.Fields(txtNome.DataField).Value = txtNome
rstDadosEntrega.Fields(txtCPF.DataField).Value = txtCPF
rstDadosEntrega.Fields(txtRG.DataField).Value = txtRG
rstDadosEntrega.Fields(txtEnd.DataField).Value = txtEnd
rstDadosEntrega.Fields(txtCidade.DataField).Value = txtCidade
rstDadosEntrega.Fields(txtUF.DataField).Value = txtUF
rstDadosEntrega.Fields(txtCEP.DataField).Value = txtCEP
rstDadosEntrega.Fields(txtFone.DataField).Value = txtFone
rstDadosEntrega.Fields(txtOBs.DataField).Value = txtOBs
rstDadosEntrega.Update
rstDadosEntrega.MoveLast

Unload Me

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Activate()
On Error GoTo skdjskjdk



If IIf(IsNull(rstDadosEntrega.Fields("codcliente").Value), 0, rstDadosEntrega.Fields("codcliente").Value) > 0 And IsNull(rstDadosEntrega.Fields("entrega_nome").Value) Then
    Dim rstcliente As New ADODB.Recordset
    
    Set rstcliente = dDao.GerarResultSet("select * from clientes where codigo=" & rstDadosEntrega.Fields("codcliente").Value)
    If rstcliente.RecordCount > 0 Then
        txtBairro = IIf(IsNull(rstcliente.Fields("bairro").Value), "", rstcliente.Fields("bairro").Value)
        txtNome = IIf(IsNull(rstcliente.Fields("nome").Value), "", rstcliente.Fields("nome").Value)
        txtCPF = IIf(IsNull(rstcliente.Fields("cpf").Value), "", rstcliente.Fields("cpf").Value)
        txtRG = IIf(IsNull(rstcliente.Fields("rg").Value), "", rstcliente.Fields("rg").Value)
        txtEnd = IIf(IsNull(rstcliente.Fields("endereco").Value), "", rstcliente.Fields("endereco").Value) & " " & IIf(IsNull(rstcliente.Fields("numero").Value), "", rstcliente.Fields("numero").Value)
        txtCidade = IIf(IsNull(rstcliente.Fields("cidade").Value), "", rstcliente.Fields("cidade").Value)
        txtUF = IIf(IsNull(rstcliente.Fields("uf").Value), "", rstcliente.Fields("uf").Value)
        txtCEP = IIf(IsNull(rstcliente.Fields("cep").Value), "", rstcliente.Fields("cep").Value)
        txtFone = IIf(IsNull(rstcliente.Fields("fone1").Value), "", rstcliente.Fields("fone1").Value)
        txtOBs = IIf(IsNull(rstDadosEntrega.Fields(txtOBs.DataField).Value), "", rstDadosEntrega.Fields(txtOBs.DataField).Value)
    End If
    
Else


txtBairro = IIf(IsNull(rstDadosEntrega.Fields(txtBairro.DataField).Value), "", rstDadosEntrega.Fields(txtBairro.DataField).Value)
txtNome = IIf(IsNull(rstDadosEntrega.Fields(txtNome.DataField).Value), "", rstDadosEntrega.Fields(txtNome.DataField).Value)
txtCPF = IIf(IsNull(rstDadosEntrega.Fields(txtCPF.DataField).Value), "", rstDadosEntrega.Fields(txtCPF.DataField).Value)
txtRG = IIf(IsNull(rstDadosEntrega.Fields(txtRG.DataField).Value), "", rstDadosEntrega.Fields(txtRG.DataField).Value)
txtEnd = IIf(IsNull(rstDadosEntrega.Fields(txtEnd.DataField).Value), "", rstDadosEntrega.Fields(txtEnd.DataField).Value)
txtCidade = IIf(IsNull(rstDadosEntrega.Fields(txtCidade.DataField).Value), "", rstDadosEntrega.Fields(txtCidade.DataField).Value)
txtUF = IIf(IsNull(rstDadosEntrega.Fields(txtUF.DataField).Value), "", rstDadosEntrega.Fields(txtUF.DataField).Value)
txtCEP = IIf(IsNull(rstDadosEntrega.Fields(txtCEP.DataField).Value), "", rstDadosEntrega.Fields(txtCEP.DataField).Value)
txtFone = IIf(IsNull(rstDadosEntrega.Fields(txtFone.DataField).Value), "", rstDadosEntrega.Fields(txtFone.DataField).Value)
End If
txtOBs = IIf(IsNull(rstDadosEntrega.Fields(txtOBs.DataField).Value), "", rstDadosEntrega.Fields(txtOBs.DataField).Value)

IniciarUIdcTXTNome


txtCPF.SetFocus

Exit Sub
skdjskjdk:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
Function CarregarDadosDaUltimoCompra(cCPF As String, Optional Codigo As Double) As Boolean
On Error GoTo skjskjd
Dim rstTmp As New ADODB.Recordset

If Len(Trim(cCPF)) > 0 Then
    Set rstTmp = dDao.GerarResultSet("select obs,Entrega_nome,Entrega_cpf,Entrega_rg,Entrega_Endereco,Entrega_bairro,Entrega_cep,Entrega_fone,Entrega_cidade,Entrega_uf from dadosorc where recebido='S' and replace(replace(replace(isnull(entrega_cpf,'') ,'-',''),'.',''),'/','') ='" & cCPF & "' and codigo <> " & nCodigoVenda)
Else
   Set rstTmp = dDao.GerarResultSet("select obs,Entrega_nome,Entrega_cpf,Entrega_rg,Entrega_Endereco,Entrega_bairro,Entrega_cep,Entrega_fone,Entrega_cidade,Entrega_uf from dadosorc where recebido='S' and codigo=" & Codigo)

End If
With rstTmp
     If .RecordCount > 0 Then
        .MoveLast
        If Codigo = 0 Then
            If MsgBox("Foi localizado um endereço de entrega neste CPF. Deseja carrega-lo ?", vbQuestion + vbYesNo) <> vbYes Then
               Exit Function
            End If
        
            txtNome = IIf(IsNull(.Fields("Entrega_Nome").Value), "", .Fields("Entrega_Nome").Value)
        End If
            txtCPF = IIf(IsNull(.Fields("Entrega_cpf").Value), "", .Fields("Entrega_cpf").Value)
            txtRG = IIf(IsNull(.Fields("Entrega_rg").Value), "", .Fields("Entrega_rg").Value)
            txtEnd = IIf(IsNull(.Fields("Entrega_endereco").Value), "", .Fields("Entrega_endereco").Value)
            txtBairro = IIf(IsNull(.Fields("Entrega_bairro").Value), "", .Fields("Entrega_bairro").Value)
            txtCidade = IIf(IsNull(.Fields("Entrega_cidade").Value), "", .Fields("Entrega_cidade").Value)
            txtUF = IIf(IsNull(.Fields("Entrega_uf").Value), "", .Fields("Entrega_uf").Value)
            txtFone = IIf(IsNull(.Fields("Entrega_fone").Value), "", .Fields("Entrega_fone").Value)
            txtCEP = IIf(IsNull(.Fields("Entrega_cep").Value), "", .Fields("Entrega_cep").Value)
            txtOBs = IIf(IsNull(.Fields("OBS").Value), "", .Fields("obs").Value)
            txtOBs.SetFocus
            Exit Function
       
     End If
     txtCPF.SetFocus
End With


Exit Function
skjskjd:
MsgBox Err.Description
End Function

Private Sub txtCPF_LostFocus()
On Error GoTo skjdsjkj



Exit Sub
skjdsjkj:
MsgBox Err.Description
End Sub

Function IniciarUIdcTXTNome(Optional nome As String) As Boolean
On Error GoTo kksjdka

Set txtNome.RowSource = dDao.GerarResultSet("select distinct Entrega_Nome ,max(codigo) codigo from dadosorc where recebido='S' and isnull(Entrega_Nome,'')<>'' " & IIf(Trim(nome) <> "", " and entrega_nome like '" & nome & "%' ", "") & "  group by Entrega_Nome order by entrega_nome")

txtNome.ListField = "entrega_nome"
txtNome.BoundColumn = "codigo"

Exit Function
kksjdka:
MsgBox Err.Description

End Function

Private Sub txtNome_GotFocus()
SendKeys "%{down}"
End Sub

Private Sub txtNome_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskjdks
If KeyAscii = 13 Then
    If IsNumeric(txtNome.BoundText) Then
        KeyAscii = 0
        CarregarDadosDaUltimoCompra "", CDbl(txtNome.BoundText)
    End If
Else
   If KeyAscii >= 32 Then
   IniciarUIdcTXTNome txtNome & Chr(KeyAscii)
   End If
End If
Exit Sub
sdjskjdks:
MsgBox Err.Description
End Sub

 
