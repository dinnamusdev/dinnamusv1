VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Perceptor 
   Caption         =   "Perceptor 1.0"
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9870
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   9870
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Arquivos Identificados/Recebidos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4455
      Left            =   90
      TabIndex        =   1
      Top             =   2250
      Width           =   9675
      Begin VB.Frame Frame2 
         Caption         =   "Exibir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   90
         TabIndex        =   13
         Top             =   3705
         Width           =   5565
         Begin VB.CommandButton cmdFiltrar 
            Caption         =   "&Filtrar"
            Height          =   300
            Left            =   4395
            TabIndex        =   18
            Top             =   195
            Width           =   1050
         End
         Begin MSComCtl2.DTPicker dpDataInicial 
            Height          =   315
            Left            =   1560
            TabIndex        =   15
            Top             =   195
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            _Version        =   393216
            Format          =   16056321
            CurrentDate     =   39087
         End
         Begin MSComCtl2.DTPicker dpDataFinal 
            Height          =   315
            Left            =   3105
            TabIndex        =   17
            Top             =   195
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            _Version        =   393216
            Format          =   16056321
            CurrentDate     =   39087
         End
         Begin VB.Label Label5 
            Caption         =   "á"
            Height          =   210
            Left            =   2880
            TabIndex        =   16
            Top             =   255
            Width           =   315
         End
         Begin VB.Label Label4 
            Caption         =   "Recebidos do Dia"
            Height          =   210
            Left            =   150
            TabIndex        =   14
            Top             =   255
            Width           =   1365
         End
      End
      Begin MSDataGridLib.DataGrid dbgArquivosIdentificados 
         Height          =   3420
         Left            =   90
         TabIndex        =   12
         Top             =   255
         Width           =   9300
         _ExtentX        =   16404
         _ExtentY        =   6033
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "NomeArquivo"
            Caption         =   "Arquivo"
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
            DataField       =   "DataIdentificacao"
            Caption         =   "Data Identificação"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "HoraIdentificacao"
            Caption         =   "Hora Identificação"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "HH:mm:ss"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   4
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "datarecebido"
            Caption         =   "Data Recepção"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "HoraRecebido"
            Caption         =   "Hora Recepção"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "HH:mm:ss"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   4
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   3030,236
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1544,882
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1560,189
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1319,811
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1305,071
            EndProperty
         EndProperty
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   570
      Left            =   0
      TabIndex        =   0
      Top             =   6810
      Width           =   9870
      _ExtentX        =   17410
      _ExtentY        =   1005
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   16907
            Text            =   "Status : Parado"
            TextSave        =   "Status : Parado"
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Frame4 
      Caption         =   "Serviço"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2100
      Left            =   75
      TabIndex        =   2
      Top             =   60
      Width           =   9690
      Begin VB.CommandButton cmdIniciar 
         Height          =   405
         Left            =   1830
         Picture         =   "Form1.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   465
         Width           =   450
      End
      Begin VB.Frame Frame5 
         Caption         =   "Informações sobre o Serviço"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1545
         Left            =   2610
         TabIndex        =   4
         Top             =   255
         Width           =   6945
         Begin VB.TextBox txtArquivoLog 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   9
            Top             =   1050
            Width           =   4050
         End
         Begin VB.TextBox txtPastaLocal 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   7
            Top             =   645
            Width           =   4050
         End
         Begin VB.TextBox txtNomeServidor 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   2760
            Locked          =   -1  'True
            TabIndex        =   5
            Top             =   270
            Width           =   4050
         End
         Begin VB.Label Label3 
            Caption         =   "Arquivo de Log"
            Height          =   210
            Left            =   135
            TabIndex        =   10
            Top             =   1110
            Width           =   2610
         End
         Begin VB.Label Label2 
            Caption         =   "Pasta Local p/ Armazenamento"
            Height          =   210
            Left            =   150
            TabIndex        =   8
            Top             =   705
            Width           =   2610
         End
         Begin VB.Label Label1 
            Caption         =   "Endereço Servidor FTP"
            Height          =   210
            Left            =   150
            TabIndex        =   6
            Top             =   330
            Width           =   2175
         End
      End
      Begin VB.CommandButton cmdParar 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   1815
         Picture         =   "Form1.frx":04C6
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1260
         Width           =   450
      End
      Begin VB.Image ImageStatus 
         Height          =   1320
         Left            =   450
         Top             =   390
         Width           =   1170
      End
   End
End
Attribute VB_Name = "Perceptor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private rstArquivoLog As ADODB.Recordset
Private WithEvents mtMonitor As Monitor_br
Attribute mtMonitor.VB_VarHelpID = -1
Private Const cCaminhoDesenvolvimento As String = "D:\Dinnamus\DinnamuS pre  produção\MonitorFTP"

Private Sub Command1_Click()

End Sub

Private Sub cmdFiltrar_Click()
On Error GoTo kjdskdjk

FiltrarLog dpDataInicial.Value, dpDataFinal.Value



Exit Sub
kjdskdjk:
MsgBox Err.Description

End Sub

Private Sub Form_Unload(Cancel As Integer)
        
        If Not cmdIniciar.Enabled Then
            MsgBox "Pare o serviço antes de fechar o Aplicação", vbInformation
            Cancel = 1
        End If
End Sub

Private Sub mtMonitor_ArquivoEncontradoMonitorFTP(lgArquivo As LogAtividades_vo)
On Error GoTo ksdjksjk

With rstArquivoLog
     .AddNew
     !NomeArquivo = lgArquivo.cArquivo
     !DataIdentificacao = lgArquivo.dDataIdentificacao
     !HoraIdentificacao = lgArquivo.cHoraIdentificacao
     .UpdateBatch adAffectAllChapters
     If mtMonitor.Monitor_ProcessarArquivoRecebido(lgArquivo) Then
       !recebido = True
       !DataRecebido = lgArquivo.dDataRecebido
       !HoraRecebido = lgArquivo.cHoraRecebido
       .UpdateBatch adAffectAllChapters
     End If
     
     If .AbsolutePosition > 0 Then .MoveLast
End With

Set dbgArquivosIdentificados.DataSource = rstArquivoLog
        
Exit Sub
ksdjksjk:
MsgBox Err.Description
 
        
        
End Sub
 
Private Sub cmdIniciar_Click()
On Error GoTo kfjdkfkj

Dim nRetornoMonitor As Integer
Dim cMensagem As String
If mtMonitor Is Nothing Then
   Set mtMonitor = New Monitor_br
End If
DoEvents
MensagemStatusBar "Monitor executando"
cmdIniciar.Enabled = False
cmdParar.Enabled = True
ImageStatus.Picture = LoadPicture("imagens\start.bmp")

nRetornoMonitor = mtMonitor.Monitor_Iniciar()


If nRetornoMonitor = 0 Then
   cMensagem = "Não foi possivel iniciar o serviço"
ElseIf nRetornoMonitor = 1 Then
     cMensagem = "Monitor Parado pelo usuario"
ElseIf nRetornoMonitor = 2 Then
     cMensagem = "Conexao cancelada ... Servidor indisponivel"
ElseIf nRetornoMonitor = 3 Then
        cMensagem = "Não pode conectar o servidor"
ElseIf nRetornoMonitor = 4 Then
        cMensagem = "O Servico já esta executando"
End If

MensagemStatusBar cMensagem

If nRetornoMonitor <> 4 Then
   Set mtMonitor = Nothing
   ImageStatus.Picture = LoadPicture("imagens\stop.bmp")
   cmdIniciar.Enabled = True
   cmdParar.Enabled = False
Else
   cmdIniciar.Enabled = True
End If


Exit Sub
kfjdkfkj:
MsgBox Err.Description

End Sub
Sub MensagemStatusBar(cMensagem As String)
     StatusBar1.Panels(1).Text = "Status : " & cMensagem
End Sub

Private Sub cmdParar_Click()
            cmdParar.Enabled = False
            If Not mtMonitor Is Nothing Then
               mtMonitor.Monitor_Parar
            End If
            

End Sub

Private Sub Form_Load()
           If UCase(Dir("c:\LogFTP.xml")) = UCase("LogFTP.xml") Then
              Kill "c:\LogFTP.xml"
           End If
           'Retirar isso daqui
           ChDrive cCaminhoDesenvolvimento 'Retirar isso daqui
           'Retirar isso daqui
           ChDir cCaminhoDesenvolvimento 'Retirar isso daqui
           'Retirar isso daqui
           
           
           If Not Inicializa_UI Then
              MsgBox "Não foi possível iniciar a interface de usuario", vbInformation
              End
           End If
            
End Sub

Function Inicializa_UI() As Boolean
On Error GoTo kdskjk

Set mtMonitor = New Monitor_br
txtNomeServidor = mtMonitor.NomeServidorFTP
txtPastaLocal = mtMonitor.NomePastaLocal
txtArquivoLog = mtMonitor.NomeArquivoLog
ImageStatus.Picture = LoadPicture("imagens\stop.bmp")
cmdIniciar.Enabled = True
cmdParar.Enabled = False
dpDataInicial.Value = Date
dpDataFinal.Value = Date

IniciarRstLog

FiltrarLog dpDataInicial.Value, dpDataFinal.Value

Inicializa_UI = True

Exit Function
kdskjk:
MsgBox Err.Description
End Function

Sub IniciarRstLog()
    On Error GoTo kdjfkdj
    
    Set rstArquivoLog = mtMonitor.Monitor_ConteudoArquivoLog()
    rstArquivoLog.Sort = "DataIdentificacao"
    
    Set dbgArquivosIdentificados.DataSource = rstArquivoLog
    dbgArquivosIdentificados.Refresh
    
    
    Exit Sub
kdjfkdj:
    MsgBox Err.Description
    Resume Next
End Sub


Sub FiltrarLog(dDataInicial As Date, dDataFinal As Date)
On Error GoTo skdjskj
rstArquivoLog.Filter = adFilterNone
rstArquivoLog.Filter = "dataRecebido>=#" & dDataInicial & "# and dataRecebido<=#" & dDataFinal & "#"



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
