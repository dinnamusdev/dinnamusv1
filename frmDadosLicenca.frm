VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form frmDadosLicenca 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "CONTRATO DE LICENÇA"
   ClientHeight    =   7980
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8955
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7980
   ScaleWidth      =   8955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   90
      Top             =   960
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6885
      Left            =   225
      TabIndex        =   0
      Top             =   945
      Width           =   8475
      _ExtentX        =   14949
      _ExtentY        =   12144
      _Version        =   393216
      Style           =   1
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Sobre o Sistema"
      TabPicture(0)   =   "frmDadosLicenca.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label15"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label14"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdFechar"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdConfirmaContrato"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Frame1"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "cmdRenovarContrato"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      Begin VB.CommandButton cmdRenovarContrato 
         Caption         =   "&Renovar Contrato"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   3637
         TabIndex        =   37
         Top             =   5700
         Width           =   2010
      End
      Begin VB.Frame Frame1 
         Caption         =   "DADOS CONTRATANTE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2250
         Left            =   360
         TabIndex        =   22
         Top             =   870
         Width           =   7755
         Begin VB.TextBox txtRazao 
            Height          =   285
            Left            =   1470
            Locked          =   -1  'True
            TabIndex        =   28
            Top             =   300
            Width           =   6120
         End
         Begin VB.TextBox txtCNPJ_CPF 
            Height          =   285
            Left            =   1470
            Locked          =   -1  'True
            TabIndex        =   27
            Top             =   675
            Width           =   2880
         End
         Begin VB.TextBox txtEndereco 
            Height          =   285
            Left            =   1470
            Locked          =   -1  'True
            TabIndex        =   26
            Top             =   1020
            Width           =   6120
         End
         Begin VB.TextBox txtBairro 
            Height          =   285
            Left            =   1470
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   1365
            Width           =   1755
         End
         Begin VB.TextBox txtCidade 
            Height          =   285
            Left            =   4110
            Locked          =   -1  'True
            TabIndex        =   24
            Top             =   1365
            Width           =   1755
         End
         Begin VB.TextBox txtCEP 
            Height          =   285
            Left            =   1470
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   1710
            Width           =   1755
         End
         Begin VB.Label Label1 
            Caption         =   "RAZAO SOCIAL"
            Height          =   270
            Left            =   195
            TabIndex        =   34
            Top             =   345
            Width           =   1500
         End
         Begin VB.Label Label2 
            Caption         =   "ENDEREÇO"
            Height          =   270
            Left            =   165
            TabIndex        =   33
            Top             =   1065
            Width           =   1500
         End
         Begin VB.Label Label3 
            Caption         =   "BAIRRO"
            Height          =   270
            Left            =   165
            TabIndex        =   32
            Top             =   1410
            Width           =   1500
         End
         Begin VB.Label Label4 
            Caption         =   "CIDADE"
            Height          =   270
            Left            =   3345
            TabIndex        =   31
            Top             =   1410
            Width           =   1500
         End
         Begin VB.Label Label5 
            Caption         =   "CEP"
            Height          =   270
            Left            =   195
            TabIndex        =   30
            Top             =   1785
            Width           =   1500
         End
         Begin VB.Label lblCPF_CNPJ 
            Caption         =   "CPF/CNPJ"
            Height          =   270
            Left            =   180
            TabIndex        =   29
            Top             =   720
            Width           =   1500
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "DADOS CONTRATO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1440
         Left            =   360
         TabIndex        =   7
         Top             =   3180
         Width           =   7755
         Begin VB.TextBox txtIDContrato 
            Height          =   285
            Left            =   1455
            Locked          =   -1  'True
            TabIndex        =   14
            Top             =   315
            Width           =   1185
         End
         Begin VB.TextBox txtLicRET 
            Height          =   285
            Left            =   3420
            Locked          =   -1  'True
            TabIndex        =   13
            Top             =   315
            Width           =   870
         End
         Begin VB.TextBox txtLicPdv 
            Height          =   285
            Left            =   5145
            Locked          =   -1  'True
            TabIndex        =   12
            Top             =   315
            Width           =   840
         End
         Begin VB.TextBox txtLicPre 
            Height          =   285
            Left            =   6870
            Locked          =   -1  'True
            TabIndex        =   11
            Top             =   315
            Width           =   810
         End
         Begin VB.TextBox txtInicio 
            Height          =   285
            Left            =   3540
            Locked          =   -1  'True
            TabIndex        =   10
            Top             =   870
            Width           =   1185
         End
         Begin VB.TextBox txtFinal 
            Height          =   285
            Left            =   5730
            Locked          =   -1  'True
            TabIndex        =   9
            Top             =   870
            Width           =   1185
         End
         Begin VB.TextBox txtEmissao 
            Height          =   285
            Left            =   1440
            Locked          =   -1  'True
            TabIndex        =   8
            Top             =   870
            Width           =   1185
         End
         Begin VB.Label Label6 
            Caption         =   "CONTRATO"
            Height          =   270
            Left            =   180
            TabIndex        =   21
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label7 
            Caption         =   "LIC.RET"
            Height          =   270
            Left            =   2670
            TabIndex        =   20
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label8 
            Caption         =   "LIC.PDV"
            Height          =   270
            Left            =   4395
            TabIndex        =   19
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label9 
            Caption         =   "LIC.PRE"
            Height          =   270
            Left            =   6135
            TabIndex        =   18
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label10 
            Caption         =   "DT.INICIAL"
            Height          =   270
            Left            =   2670
            TabIndex        =   17
            Top             =   900
            Width           =   1500
         End
         Begin VB.Label Label11 
            Caption         =   "DT.FINAL"
            Height          =   270
            Left            =   4785
            TabIndex        =   16
            Top             =   885
            Width           =   1500
         End
         Begin VB.Label Label12 
            Caption         =   "EMISSÃO"
            Height          =   270
            Left            =   180
            TabIndex        =   15
            Top             =   900
            Width           =   1500
         End
      End
      Begin VB.CommandButton cmdConfirmaContrato 
         Caption         =   "&Confirma Contrato"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   600
         TabIndex        =   6
         Top             =   5700
         Width           =   2475
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   6180
         TabIndex        =   5
         Top             =   5700
         Width           =   1680
      End
      Begin VB.Frame Frame3 
         Caption         =   "VALIDADE LICENÇA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   885
         Left            =   375
         TabIndex        =   1
         Top             =   4680
         Width           =   7740
         Begin VB.CommandButton cmdLiberar 
            Caption         =   "Liberar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3165
            TabIndex        =   38
            Top             =   345
            Visible         =   0   'False
            Width           =   795
         End
         Begin VB.TextBox txtValidade 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1155
            Locked          =   -1  'True
            TabIndex        =   2
            Top             =   300
            Width           =   1905
         End
         Begin VB.Label Label13 
            Caption         =   "VALIDADE"
            Height          =   270
            Left            =   195
            TabIndex        =   4
            Top             =   375
            Width           =   1500
         End
         Begin VB.Label lblMensagemExpirar 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4065
            TabIndex        =   3
            Top             =   345
            Width           =   3555
         End
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DADOS DA CONTRATO DE LICENCIAMENTO"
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
         Height          =   270
         Left            =   345
         TabIndex        =   36
         Top             =   570
         Width           =   7770
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   780
         Left            =   405
         TabIndex        =   35
         Top             =   5580
         Width           =   7725
      End
   End
   Begin VB.Image Barra_Logo 
      Height          =   525
      Left            =   195
      MouseIcon       =   "frmDadosLicenca.frx":001C
      MousePointer    =   99  'Custom
      Picture         =   "frmDadosLicenca.frx":1D16
      ToolTipText     =   "Sobre o DinnamuS (Duplo Click)"
      Top             =   195
      Width           =   4350
   End
   Begin VB.Image Image1 
      Height          =   1050
      Left            =   7830
      Picture         =   "frmDadosLicenca.frx":2302
      Stretch         =   -1  'True
      Top             =   -60
      Width           =   1185
   End
End
Attribute VB_Name = "frmDadosLicenca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public clDadosContrato As New Collection
Public cDadosContrante As String
Public cDadosContrato As String

Private Sub cmdConfirmaContrato_Click()
On Error GoTo KDSJDKSJ
If MsgBox("DESEJA INICIAR ESTA INSTALAÇÃO COM OS DADOS DESSE CONTRATO?", vbQuestion + vbYesNo, "INICIAR INSTALAÇÃO") = vbYes Then
        
    Dim dDataFinal As Date
    Dim dDataServidor As Date
    dDataFinal = CDate(txtFinal)
    dDataServidor = CDate(Format(Licenca_DataServidor, "dd/mm/yyyy"))
    If dDataServidor < dDataFinal Then
    
        Dim cChaveLiberacaoContrato As String
        Dim cContraSenha As String
        cContraSenha = Licenca_CodigoLiberacaoContrato(txtIDContrato)
        cChaveLiberacaoContrato = InputBox("INFORME ESSE CODIGO [" & cContraSenha & "] AO SUPORTE E RECEBA A LIBERAÇÃO PARA ATIVAR O CONTRATO", "LIBERAÇÃO DO CONTRATO")
        
        If Len(Trim(cChaveLiberacaoContrato)) > 0 Then
           If DesencriptRC4(cContraSenha, txtIDContrato) <> cChaveLiberacaoContrato Then
                MsgBox "A CHAVE DE LIBERAÇÃO DO CONTRATO INVÁLIDA", vbExclamation
                Exit Sub
           End If
        Else
            Exit Sub
        End If
        
        Licenca_IDConfirmaContrato = CDbl(txtIDContrato)
        
        Unload Me
    Else
        MsgBox "O CONTRATO ESTÁ VENCIDO", vbExclamation
    End If
End If
Exit Sub
KDSJDKSJ:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdLiberar_Click()
On Error GoTo ASJDSAK
    Unload Me
    Licenca_LimparPastaTmp True
    frmRenovarLicenca.bNaoFecharAuto = True
    frmRenovarLicenca.Show 1
    
    Licenca_ValidarInstalacao False
    
    Licenca_LimparPastaTmp True
    
    
Exit Sub
ASJDSAK:
MsgBox Err.Description
End Sub

Private Sub cmdRenovarContrato_Click()
On Error GoTo ASJDSAK
    Unload Me
    Licenca_LimparPastaTmp True
    
    Licenca_ValidarInstalacao True
    
    Licenca_LimparPastaTmp True
    
    
Exit Sub
ASJDSAK:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo skdjsk

If Not IniciarUI() Then
    MsgBox "Não foi pissível iniciar a UI", vbExclamation
    Unload Me
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub


Function IniciarUI() As Boolean
On Error GoTo skdjsk


Dim cDadosContrante As String
Dim cDadosContranteColuna As String
Dim cDadosContrato As String
Dim cDadosContratoColina As String

Dim cDadosLiberacao As String
Dim cDadosLiberacaoColuna As String



Dim rstTmpContratante As New ADODB.Recordset
Dim rstTmpContrato As New ADODB.Recordset
Dim rstTmpLiberacao As New ADODB.Recordset


cDadosContrante = clDadosContrato.Item("contratante")
cDadosContranteColuna = clDadosContrato("contratante.colunas")

cDadosContrato = clDadosContrato.Item("contrato")
cDadosContratoColina = clDadosContrato("contrato.colunas")

cDadosLiberacao = clDadosContrato.Item("liberacao")
cDadosLiberacaoColuna = clDadosContrato("liberacao.colunas")


Set rstTmpContratante = Licenca_MontarRST("contratante", cDadosContrante, cDadosContranteColuna)
If rstTmpContratante.AbsolutePosition > 0 Then
    txtRazao = rstTmpContratante.Fields("razao").Value
    txtCNPJ_CPF = rstTmpContratante.Fields("cnpj").Value
    txtEndereco = rstTmpContratante.Fields("endereco").Value & " " & rstTmpContratante.Fields("numero").Value
    txtBairro = rstTmpContratante.Fields("bairro").Value
    txtCEP = rstTmpContratante.Fields("cep").Value
    Dim clRetorno As Collection
    Set clRetorno = CEP_Consultar(txtCEP)
    'If clRetorno.Count > 0 Then
    Dim rstTmpMunicipio As New ADODB.Recordset
    Set rstTmpMunicipio = getDaoLicenca.GerarResultSet("select municipio from cep_municipio where codigo=" & rstTmpContratante.Fields("codmunicipio").Value)
    If rstTmpMunicipio.RecordCount > 0 Then
        txtCidade = rstTmpMunicipio.Fields("municipio").Value
    Else
        txtCidade = ""
    End If
    'Else
    '    MsgBox ""
    'End If
End If

Set rstTmpContrato = Licenca_MontarRST("contrato", cDadosContrato, cDadosContratoColina)
If rstTmpContrato.AbsolutePosition > 0 Then
    txtIDContrato = rstTmpContrato.Fields("idcontrato").Value
    txtLicPdv = rstTmpContrato.Fields("licpdv").Value
    txtLicPre = rstTmpContrato.Fields("licpre").Value
    txtLicRET = rstTmpContrato.Fields("licret").Value
    txtEmissao = CDate(Left(rstTmpContrato.Fields("dataemissao").Value, 10))
    txtInicio = CDate(Left(rstTmpContrato.Fields("iniciocontrato").Value, 10))
    txtFinal = CDate(Left(rstTmpContrato.Fields("termimnocontrato").Value, 10))
    
End If
If Not cmdConfirmaContrato.Visible Then
    Set rstTmpLiberacao = Licenca_MontarRST("liberacao", cDadosLiberacao, cDadosLiberacaoColuna)
    If rstTmpLiberacao.RecordCount > 0 Then
        Dim dDataExpirar As Date
        dDataExpirar = Licenca_Liberacao_DataExpirar_ObterData(rstTmpLiberacao, rstTmpContrato)
        If dDataExpirar <> "00:00:00" Then
            txtValidade = dDataExpirar
            Dim nDiasExpirar As Integer
            nDiasExpirar = CDate(Format(Licenca_DataServidor, "dd/mm/yyyy")) - dDataExpirar
            If nDiasExpirar = 0 Then
                lblMensagemExpirar = "O SISTEMA EXPIRA HOJE ÀS 23:59"
            ElseIf nDiasExpirar > 0 Then
                  MsgBox "O SISTEMA EXPIROU E SERÁ ENCERRADO", vbExclamation
                  End
            
            Else
            
                lblMensagemExpirar = "O SISTEMA EXPIRA EM [" & Abs(nDiasExpirar) & "] DIA(S)"
            End If
            If nDiasExpirar <= 5 Then
                Timer1.Enabled = True
            End If
        End If
    End If
    
Else
    lblMensagemExpirar = ""
    txtValidade = ""
    cmdConfirmaContrato.Visible = True
    cmdRenovarContrato.Visible = False
    
End If

IniciarUI = True



Exit Function
skdjsk:
MsgBox Err.Description
Resume Next

End Function

Private Sub Timer1_Timer()

If lblMensagemExpirar.ForeColor = &H0& Then
    lblMensagemExpirar.ForeColor = &HFF&
ElseIf lblMensagemExpirar.ForeColor = &HFF& Then
    lblMensagemExpirar.ForeColor = &H0&
End If
End Sub
