VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form Form1 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "DinnamuS - Vendas"
   ClientHeight    =   540
   ClientLeft      =   2040
   ClientTop       =   885
   ClientWidth     =   11595
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   DrawWidth       =   100
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Principal.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Palette         =   "Principal.frx":1CFA
   ScaleHeight     =   540
   ScaleWidth      =   11595
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin DevPowerFlatBttn.FlatBttn fltSair 
      Height          =   270
      Left            =   10875
      TabIndex        =   8
      Top             =   0
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   476
      AutoSize        =   0   'False
      BackColor       =   0
      Caption         =   "Fechar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TextColor       =   14737632
      Object.ToolTipText     =   ""
      MousePointer    =   1
   End
   Begin MSAdodcLib.Adodc abrirCX 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from abrirCaixa where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc AUDITORIA 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from AUDITORIA WHERE CODIGO=NULL"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox EoPai 
      Height          =   285
      Left            =   4440
      TabIndex        =   1
      Top             =   510
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSAdodcLib.Adodc Permissoes 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from permissoes where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox CODCAIXA 
      Height          =   285
      Left            =   4440
      TabIndex        =   2
      Top             =   510
      Visible         =   0   'False
      Width           =   435
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   4200
      Top             =   510
   End
   Begin MSAdodcLib.Adodc lojaAtual 
      Height          =   330
      Left            =   4440
      Top             =   510
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox FAZ 
      Height          =   285
      Left            =   4440
      TabIndex        =   0
      Top             =   510
      Visible         =   0   'False
      Width           =   465
   End
   Begin MSAdodcLib.Adodc camposnovos 
      Height          =   330
      Left            =   120
      Top             =   480
      Visible         =   0   'False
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from camposnovostef"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label lbNomeLoja 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9480
      TabIndex        =   7
      Top             =   330
      Width           =   2175
   End
   Begin VB.Label lbNomeUsuario 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6360
      TabIndex        =   5
      Top             =   330
      Width           =   2100
   End
   Begin VB.Label lbLoja 
      BackStyle       =   0  'Transparent
      Caption         =   "Loja Atual:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8475
      TabIndex        =   6
      Top             =   330
      Width           =   885
   End
   Begin VB.Label lbUsuario 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuário:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5640
      TabIndex        =   4
      Top             =   330
      Width           =   735
   End
   Begin VB.Label texto 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0055D7F7&
      Height          =   270
      Left            =   8760
      TabIndex        =   3
      Top             =   80
      Visible         =   0   'False
      Width           =   2850
   End
   Begin VB.Image Barra_Logo 
      Height          =   525
      Left            =   0
      MouseIcon       =   "Principal.frx":6790
      MousePointer    =   99  'Custom
      Picture         =   "Principal.frx":848A
      ToolTipText     =   "Sobre o DinnamuS (Duplo Click)"
      Top             =   0
      Width           =   4350
   End
   Begin VB.Image Barra_Topo 
      Height          =   525
      Left            =   4320
      Picture         =   "Principal.frx":8A76
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7380
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Public cPorta As String
Public vECF As String
Public ControleTEF As String
Public nLetra As Integer
Public CodUsuario As String
Public CodOperadorCaixa As String
Public CodVendaCaixa As String
Public vPrimeiraCarga As String
Public vNomeUsuario As String
Public vNomeUsuarioCaixa As String
Public vNomeLoja As String
Public vCodigoLoja As Integer
Public vTipoUsuario As String
Public vFormulario As String
Public mensagem_usuario As String
Public aberto As Boolean

Public Sub Ajusta_Tela()
    Me.Top = 0
    Me.Left = 0
    Me.Width = Screen.Width
    Barra_Topo.Left = Barra_Logo.Width
    Barra_Topo.Width = Me.Width - Barra_Logo.Width
    fltSair.Left = Me.Width - fltSair.Width - 10
    texto.Left = Me.Width - texto.Width - 200
    lbNomeLoja.Left = Me.Width - lbNomeLoja.Width - 200
    lbLoja.Left = lbNomeLoja.Left - lbLoja.Width
    lbNomeUsuario.Left = lbLoja.Left - lbNomeUsuario.Width
    lbUsuario.Left = lbNomeUsuario.Left - lbUsuario.Width
End Sub

Public Sub Sub_Main()
On Error GoTo ErroGeral

    If Command <> "" Then
        Dim vArr As Variant
        vArr = Split(Command, "|#|", 16)
        If IsNull(vArr(14)) = False Then
            Form1.ControleTEF = vArr(0)
            Form1.EoPai = vArr(1)
            Form1.CODCAIXA = vArr(2)
            Form1.cPorta = vArr(3)
            Form1.vECF = vArr(4)
            Form1.nLetra = vArr(5)
            Form1.CodUsuario = vArr(6)
            Form1.CodOperadorCaixa = vArr(7)
            Form1.vPrimeiraCarga = vArr(8)
            Form1.vNomeUsuario = vArr(9)
            Form1.vNomeUsuarioCaixa = vArr(10)
            Form1.vNomeLoja = vArr(11)
            Form1.vCodigoLoja = vArr(12)
            Form1.vTipoUsuario = vArr(13)
            Form1.vFormulario = vArr(14)
            Form1.CodVendaCaixa = vArr(15)
            
            If Len(Trim(Form1.vFormulario)) <= 0 Then
                MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
                End
            End If
            
            If Form1.vTipoUsuario = "Gerente" Or Form1.vTipoUsuario = "Caixa" Or Form1.vTipoUsuario = "Caixa_Liberado" Then
                UsuarioCaixa = True
                CodUsuarioCaixa = Val(Form1.CodOperadorCaixa)
                CodUsuarioCaixaVenda = Val(Form1.CodVendaCaixa)
            End If
            If Form1.vFormulario = "Venda" Or Form1.vFormulario = "Orçamento" Then
                If Len(Trim(Form1.CODCAIXA)) <= 0 Or Len(Trim(Form1.CodUsuario)) <= 0 Or Len(Trim(Form1.CodOperadorCaixa)) <= 0 Then
                    MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
                    End
                End If
            End If
        Else
            MsgBox "Parâmetros inválidos.", vbCritical, "DinnamuS - Vendas"
            End
        End If
    Else
        MsgBox "Este módulo não pode ser aberto separadamente.", vbCritical, "DinnamuS - Vendas"
        End
    End If

Exit Sub
ErroGeral:
MsgBox "Erro ao executar o módulo de estoque:" & Err.Description, vbCritical, "DinnamuS - Automação"
Resume Next
End Sub

Private Sub fltSair_Click()
    End
End Sub

Private Sub Form_Activate()
On Error GoTo skdfkj

    Ajusta_Tela
    lbNomeUsuario.Caption = vNomeUsuario
    lbNomeLoja.Caption = vNomeLoja
    
    Form1.lojaAtual.RecordSource = "select * from lojas where codigo=" & Form1.vCodigoLoja
    Form1.lojaAtual.Refresh
    
    If Len(Trim(vFormulario)) > 0 And aberto = False Then
        aberto = True
        If vFormulario = "Check_Out" Then
            CheckOut.Show 1
            Dim ValRet
            Dim vStr As String
            vStr = CurDir & "\Dinnamus.exe "
            ValRet = Shell(vStr & " Carregando_pela_segunda_vez", vbNormalFocus)
            End
        Else
            MsgBox "Objeto não encontrado.", vbInformation, "DinnamuS"
            End
        End If
    End If
Exit Sub
skdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo sjksdjk
    Sub_Main
    aberto = False
Exit Sub
sjksdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Terminate()
End
End Sub

Private Sub Form_Resize()
    Ajusta_Tela
End Sub

Function VerPermissao(nIndice As Integer) As Integer
           cUsuario = frmControle.Data1.Recordset!sigla
           Permissoes.Recordset.MoveFirst
           Permissoes.Recordset.Find ("codusuario='" & cUsuario & "' and codmodulo='" & nIndice & "'")
           If Not Permissoes.Recordset.EOF Then
              VerPermissao = 1
           Else
              MsgBox "Usuário não tem permissão de acesso a este modulo", vbInformation
              VerPermissao = 0
           End If
End Function

Public Sub CancelaCupomFiscal()
On Error GoTo asksadjkas

Me.Caption = "Cancelamento de Cupom Fiscal"

If MsgBox("Confirma o Cancelamento do ultimo cupom fiscal?", vbYesNo, "Cupom Fiscal") = vbYes Then
  If Form1.vECF = "Bematech MP20 FII" Or Form1.vECF = "Bematech MP20 FI" Then
     nRet = Bematech_FI_CancelaCupom()
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
     
  If iRetorno = 0 Then
     MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
  End If
     
     
  ElseIf Form1.vECF = "Corisco" Then
            Dim T As String
            Dim status As String
            T = ""
          status = CTV3.CancelarCupom("0", T)
  ElseIf Form1.vECF = "Daruma" Then

        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_CancelaCupom
        nRet3 = Daruma_FI_FechaPortaSerial
        
  ElseIf Form1.vECF = "NCR" Then
           nRet = NCR_AbrePortaSerial()
           nRet = NCR_CancelarUltimoCupomFiscal()
   If iRetorno = 0 Then
      MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
   End If
        
  End If
End If
Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub


Public Sub LeituraX()
On Error GoTo asksadjkas

Me.Caption = "Leitura X"

If MsgBox("Confirma a Emissão da LEITURA X ?", vbYesNo, "Leitura X") = vbYes Then
    If Form1.vECF = "Bematech MP20 FII" Then
        nRet = Bematech_FI_LeituraX()
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    
    ElseIf Form1.vECF = "Bematech MP20 FI" Then
        Dim iRetorno As Integer
        Dim sBuffer As String
        
        iRetorno = IniPortaStr(Trim(Form1.lojaAtual.Recordset!Porta))
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de abrir porta" & Trim(Form1.lojaAtual.Recordset!Porta), vbInformation, "Bematech"
        End If
        sBuffer = Chr(27) + "|06|" + Chr(27)
        iRetorno = FormataTX(sBuffer)
        nRet = B_MensagemErro(iRetorno, sBuffer)
        iRetorno = FechaPorta()
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
        End If
    
    ElseIf Form1.vECF = "Corisco" Then
        Dim cLeituraX As String
        Dim cMens As String

        status = CTV3.LeituraX("0", cLeituraX, cMens)
        MsgBox cLeituraX
          
    ElseIf Form1.vECF = "NCR" Then
        
        nRet = NCR_AbrePortaSerial()
        djkas = NCR_LeituraX()

    ElseIf Form1.vECF = "Daruma" Then
        
        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_LeituraX
        nRet3 = Daruma_FI_FechaPortaSerial
    
    End If
End If
Exit Sub
asksadjkas:
MsgBox Err.Description
Resume Next
End Sub

Public Sub reducaoZ()
On Error GoTo sdsdajsdhasj

Me.Caption = "Redução Z"

If MsgBox("Confirma a Emissão da REDUÇÃO Z ?", vbYesNo, "Redução Z") = vbYes Then
    If Form1.vECF = "Bematech MP20 FII" Then
        nRet = Bematech_FI_ReducaoZ("", "")
        Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    ElseIf Form1.vECF = "Bematech MP20 FI" Then
        Dim iRetorno As Integer
        Dim sBuffer As String
        iRetorno = IniPortaStr(Trim(Form1.lojaAtual.Recordset!Porta))
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de abrir porta" & Trim(Form1.lojaAtual.Recordset!Porta), vbInformation, "Bematech"
        End If
        sBuffer = Chr(27) + "|05|" & Format(Date, "ddMMyy") & Format(Time, "hhmmss") & "|" + Chr(27)
        iRetorno = FormataTX(sBuffer)
        nRet = B_MensagemErro(iRetorno, sBuffer)
        iRetorno = FechaPorta()
        If iRetorno = 0 Then
            MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
        End If
    
    ElseIf Form1.vECF = "Corisco" Then
        Dim cREducaoZ As String
        Dim cMens  As String
        status = CTV3.FecharECF("1", cREducaoZ, cMens)
        MsgBox cREducaoZ
    
    ElseIf Form1.vECF = "NCR" Then
        nRet = NCR_AbrePortaSerial()
        ret = NCR_ReducaoZ(Date, Date)
    
    ElseIf Form1.vECF = "Daruma" Then

        nRet1 = Daruma_FI_AbrePortaSerial
        nRet2 = Daruma_FI_ReducaoZ(Format(Date, "ddmmyy"), Format(Time, "hhmmss"))
        nRet3 = Daruma_FI_FechaPortaSerial

    End If
End If
Exit Sub
sdsdajsdhasj:
MsgBox Err.Description
Resume Next
End Sub

Public Sub EncerraCaixa()
On Error GoTo Erro

Me.Caption = "Encerramento de Caixa"

If MsgBox("Deseja encerra as atividades da impressora Fiscal no dia " & Date, vbYesNo, "Encerramento da Atividades ECF") = vbYes Then
   If Form1.vECF = "NCR" Then
    rere = NCR_FimDia()
   End If
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub lerAliquotas()
On Error GoTo Erro

Me.Caption = "Leitura deAliquotas ECF"

Dim cAliquotas As String
cAliquotas = Space(79)
If MsgBox("Confirma a leitura das Aliquotas da ECF", vbYesNo, "DinnamuS") = vbYes Then
   nRetorno = Bematech_FI_RetornoAliquotas(cAliquotas)
   MsgBox "Aliquotas Lidas do ECF " & cAliqoutas
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Public Sub Carrega_Informacoes_ECF(vCodUsuarioCaixa As Integer)
On Error GoTo Erro

    If vCodUsuarioCaixa <> 0 Then
        With Form1.abrirCX
            .RecordSource = "select * from caixas where loja=" & Form1.lojaAtual.Recordset!Codigo & " AND Status='A' AND OperadorCX=" & vCodUsuarioCaixa
            .Refresh
            If .Recordset.RecordCount > 0 Then
                Form1.vECF = IIf(IsNull(.Recordset!impressorafiscal), "", Trim(.Recordset!impressorafiscal))
                Form1.cPorta = IIf(IsNull(.Recordset!Porta), "", Trim(.Recordset!Porta))
                Form1.ControleTEF = IIf(IsNull(.Recordset!AbilitarTEF) Or .Recordset!AbilitarTEF = 0, "", "S")
            Else
                Form1.vECF = ""
                Form1.cPorta = ""
                Form1.ControleTEF = ""
            End If
        End With
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
