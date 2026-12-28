VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form RecVendas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Receber Movimento de Venda"
   ClientHeight    =   6135
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7485
   Icon            =   "RecVendas.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6135
   ScaleWidth      =   7485
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
      Caption         =   "Andamento do Processo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   105
      TabIndex        =   13
      Top             =   4950
      Width           =   4155
      Begin VB.TextBox mensagem 
         Height          =   690
         Left            =   120
         TabIndex        =   14
         Top             =   285
         Width           =   3885
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Iniciar &Recepção"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   5025
      Picture         =   "RecVendas.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   5070
      Width           =   1995
   End
   Begin VB.FileListBox File1 
      Height          =   3015
      Left            =   4410
      Pattern         =   "TR_DADOSORC*.DIN"
      TabIndex        =   9
      Top             =   1725
      Width           =   2985
   End
   Begin VB.Frame Frame1 
      Caption         =   "Status da Transferencia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2985
      Left            =   75
      TabIndex        =   4
      Top             =   1830
      Width           =   4140
      Begin VB.CheckBox passo1 
         Caption         =   "Filtrando Registro do Periodo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   180
         TabIndex        =   8
         Top             =   450
         Width           =   3600
      End
      Begin VB.CheckBox passo2 
         Caption         =   "Gerando Arquivos para envio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   180
         TabIndex        =   7
         Top             =   1035
         Width           =   3855
      End
      Begin VB.CheckBox Passo3 
         Caption         =   "Enviando Arquivos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   180
         TabIndex        =   6
         Top             =   1605
         Width           =   3855
      End
      Begin VB.CheckBox Passo4 
         Caption         =   "Confirmação de Recebimento do Servidor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   180
         TabIndex        =   5
         Top             =   2160
         Width           =   3855
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Meios de Recepção"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1470
      Left            =   105
      TabIndex        =   0
      Top             =   240
      Width           =   4125
      Begin VB.OptionButton meio1 
         Caption         =   "Disquete"
         Height          =   225
         Left            =   120
         TabIndex        =   3
         Top             =   315
         Width           =   1965
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Proxy ( Requer Conexão Internet )"
         Height          =   225
         Left            =   120
         TabIndex        =   2
         Top             =   675
         Value           =   -1  'True
         Width           =   3210
      End
      Begin VB.OptionButton Option2 
         Caption         =   "E-mail  ( Requer Conexão Internet )"
         Height          =   225
         Left            =   120
         TabIndex        =   1
         Top             =   1050
         Width           =   3210
      End
   End
   Begin MSAdodcLib.Adodc itensorc 
      Height          =   330
      Left            =   5355
      Top             =   5310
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
      RecordSource    =   "select * from itensorc where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   330
      Left            =   5550
      Top             =   5220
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   5415
      Top             =   5325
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
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc itensgradeproduto 
      Height          =   330
      Left            =   5400
      Top             =   5295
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Selecione a Transferencia Desejada logo abaixo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   675
      Left            =   4395
      TabIndex        =   12
      Top             =   405
      Width           =   2970
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Transferencias Disponíveis"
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
      Left            =   4425
      TabIndex        =   10
      Top             =   1470
      Width           =   2940
   End
End
Attribute VB_Name = "RecVendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()
On Error GoTo sdkjsdkj

cNomeDadosorc = File1.List(File1.ListIndex)

cNumeroTransf = NumeroTransf(cNomeDadosorc)

cNomeItensorc = "TR_ITENSORC_" & Trim(cNumeroTransf) & ".DIN"
cNomePagtoOrc = "TR_PAGTOORC_" & Trim(cNumeroTransf) & ".DIN"
cNomeParcorc = "TR_PARCORC_" & Trim(cNumeroTransf) & ".DIN"

nNumDadosorc = FreeFile
Open "a:\" & cNomeDadosorc For Binary Access Read As #nNumDadosorc

nNumItensorc = FreeFile
Open "a:\" & cNomeItensorc For Binary Access Read As #nNumItensorc


nNumParcorc = FreeFile
Open "a:\" & cNomeParcorc For Binary Access Read As #nNumParcorc

nNumPagtoorc = FreeFile
Open "a:\" & cNomeParcorc For Binary Access Read As #nNumPagtoorc
'Recebendo arquivo DADOSORC
While Not EOF(nNumDadosorc)
      aRegistroDadosorc = SeraparCampos(LerLinhas(nNumDadosorc))
      If Not IsNull(aRegistroDadosorc(1)) Then
         nTotalCampos = Val(aRegistroDadosorc(1))
         If nTotalCampos > 0 Then
            nRet = CadastraLinhaDadosorc(aRegistroDadosorc(0))
         End If
      End If
Wend

'Recebendo arquivo ITENSORC
While Not EOF(nNumItensorc)
      aRegistroItensorc = SeraparCampos(LerLinhas(nNumItensorc))
      If Not IsNull(aRegistroItensorc(1)) Then
         nTotalCampos = Val(aRegistroItensorc(1))
         If nTotalCampos > 0 Then
            nRet = CadastraLinhaItensorc(aRegistroItensorc(0))
         End If
      End If
Wend


Reset


Exit Sub
sdkjsdkj:
MsgBox Err.Description & "  " & Err.Number
Resume Next
End Sub
Function CadastraLinhaItensorc(aRegistroItensorc As Variant) As Integer
On Error GoTo skjaskja


'Inclui registro itensorc

nNumeroVenda = Val(aRegistroItensorc(0))

dadosorc.RecordSource = "select codigo from dadosorc where codigovenda =" & nNumeroVenda

With dadosorc.Recordset
     If .RecordCount > 0 Then
        
     End If
End With







Exit Function
skjaskja:
MsgBox Err.Description
Resume Next
End Function


Function CadastraLinhaDadosorc(aRegistroDadosorc As Variant) As Integer
On Error GoTo sahsajh

With dadosorc.Recordset
     .AddNew
     !codigovenda = Val(aRegistroDadosorc(0))
     !Data = CDate(aRegistroDadosorc(1))
     !Hora = CDate(aRegistroDadosorc(2))
     !codcliente = Val(aRegistroDadosorc(3))
     !CODVENDEDOR = Val(aRegistroDadosorc(4))
     !codmov = 2
     !nomemov = "Saida Por Venda"
     !tipomov = "S"
     !Loja = Form1.lojaAtual.Recordset!Codigo
     !recebido = "S"
     !feito = "S"
      .Update
End With





Exit Function
sahsajh:
MsgBox Err.Description & "  " & Err.Number
Resume Next

End Function




Function NumeroTransf(ByVal cDados As String) As String
On Error GoTo sdsdjk

 
cNumero = Mid(cDados, 13, Len(cDados) - 16)

NumeroTransf = cNumero


Exit Function
sdsdjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub Form_Activate()
On Error GoTo dfkjksfjf

dadosorc.Refresh
itensorc.Refresh


Exit Sub
dfkjksfjf:
MsgBox Err.Description
Resume Next


End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
passo1.Enabled = True
passo2.Enabled = True
Passo3.Enabled = True
Passo4.Enabled = True

End Sub

Private Sub Frame1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
passo1.Enabled = False
passo2.Enabled = False
Passo3.Enabled = False
Passo4.Enabled = False

End Sub

Private Sub meio1_GotFocus()
On Error GoTo dkdfjkd



File1.Path = "a:\"
File1.Refresh
File1.SetFocus







Exit Sub

dkdfjkd:
If Err.Number = 68 Then
    MsgBox "Problema na leitura do Disquete!!!", vbInformation, "Receber Movimento"
    File1.Path = CurDir()
Else
    MsgBox Err.Description & " " & Err.Number
End If
Resume Next

End Sub
