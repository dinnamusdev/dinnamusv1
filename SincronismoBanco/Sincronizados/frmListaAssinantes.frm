VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListaAssinantes 
   Caption         =   "Repositório de Assinantes"
   ClientHeight    =   8235
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10950
   LinkTopic       =   "Form1"
   ScaleHeight     =   8235
   ScaleWidth      =   10950
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      Caption         =   "Log"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3420
      Left            =   60
      TabIndex        =   2
      Top             =   4665
      Width           =   10785
      Begin RichTextLib.RichTextBox rtLog 
         Height          =   3030
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   10470
         _ExtentX        =   18468
         _ExtentY        =   5345
         _Version        =   393217
         ReadOnly        =   -1  'True
         ScrollBars      =   3
         Appearance      =   0
         TextRTF         =   $"frmListaAssinantes.frx":0000
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Listagem"
      ClipControls    =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4515
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   10770
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   9015
         TabIndex        =   5
         Top             =   855
         Width           =   1680
      End
      Begin VB.CommandButton cmdIniciaAssinante 
         Caption         =   "&Iniciar Assinante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   9015
         TabIndex        =   4
         Top             =   285
         Width           =   1680
      End
      Begin MSDataGridLib.DataGrid dbgAssinantes 
         Height          =   3930
         Left            =   105
         TabIndex        =   1
         Top             =   285
         Width           =   8865
         _ExtentX        =   15637
         _ExtentY        =   6932
         _Version        =   393216
         AllowUpdate     =   0   'False
         HeadLines       =   1
         RowHeight       =   15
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
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "CodigoAssinante"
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
            DataField       =   "Nome"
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
         BeginProperty Column02 
            DataField       =   "host"
            Caption         =   "Host"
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
            DataField       =   "banco"
            Caption         =   "Banco"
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
               ColumnWidth     =   810,142
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2624,882
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2250,142
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2520
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmListaAssinantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdConsultar_Click()
On Error GoTo ksdjskj

Dim rstAssinante As ADODB.Recordset

Set rstAssinante = dbgAssinantes.DataSource
With rstAssinante
     If .AbsolutePosition > 0 Then
        frmAssinante.nCodigoAssinante = !CodigoAssinante
        frmAssinante.cNomeAssinante = !nome
        frmAssinante.cChaveAssinante = !ChaveAssinante
        With frmAssinante.sServidorSQLSelecionado
             .Host = rstAssinante!Host
             .Banco = rstAssinante!Banco
             .Usuario = rstAssinante!Usuario
             .Senha = rstAssinante!Senha
        End With
        frmAssinante.Show 1
     End If
End With


Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdIniciaAssinante_Click()
On Error GoTo skdjskj

Dim cLocalPacoteInicial As String
Dim cLocalAtual As String
Dim cPastaBancosAssinantes As String
cPastaBancosAssinantes = Assinante_VerificarParametrosDoServidor_PastaBase()
If Len(Trim(UCase(Dir(cPastaBancosAssinantes, vbDirectory)))) = 0 Then
   If MsgBox("A pasta [ " & cPastaBancosAssinantes & " ] definida nos parametros do sistema para o armazenamento da base do assinante" & vbCrLf & vbCrLf & "NÃO FOI LOCALIZADA. " & vbCrLf & vbCrLf & vbCrLf & "Deseja modificar o caminho?", vbInformation + vbYesNo) = vbYes Then
     cPastaBancosAssinantes = BuscaDiretorioCPU(Me.hwnd, "PASTA DOS BANCOS DOS ASSINANTES")
     If Len(Trim(cPastaBancosAssinantes)) > 0 Then
        If SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\REPLICAGEM\ASSINANTE", "PASTA_BASE", cPastaBancosAssinantes) Then
           MsgBox "Pasta reconfigurada. Você ja pode Reiniciar o processo clicando no botão novamente", vbInformation
        Else
            MsgBox "Não foi possível reconfigurar a pasta", vbInformation
        End If
     Else
        MsgBox "Não foi informado um caminho válido", vbExclamation
     End If
     Exit Sub
   End If
End If

cLocalAtual = CurDir
cLocalPacoteInicial = BuscaArquivo(Me, "*.DTZ", CurDir, "Informe o arquivo de inicialização", "*.DTZ")
ChDir cLocalAtual
ChDrive cLocalAtual

If Len(Trim(cLocalPacoteInicial)) > 0 Then
    If Assinante_IniciarRepositorio(cLocalPacoteInicial, sServidorAssinantes, cPastaBancosAssinantes, "DESENVOLVEDOR", CurDir) Then
       MsgBox "O assinante foi iniciado com sucesso!!!", vbInformation
       Inicializar_Assinantes
    Else
       MsgBox "Não foi possível iniciar o assinante. Verificar Log", vbExclamation
    End If
Else
    MsgBox "Não foi informado um arquivo válido", vbExclamation
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Load()
On Error GoTo KSKDJK


ChDir App.Path
ChDrive App.Path

While Not Assinante_VerificarParametrosDoServidor()
      If MsgBox("Os parâmetros de config. do servidor de Assinantes não poderam ser validados" & String(2, vbCrLf) & "Deseja realizar o processo de configuração ?", vbInformation + vbYesNo) = vbYes Then
         frmConfiguracaoServAssinante.Show 1
      Else
          End
      End If
      
Wend

If Not Inicializar_UI() Then
   MsgBox "Não foi possível iniciar a UI.", vbInformation
   Unload Me
   End
End If

Exit Sub
KSKDJK:
MsgBox Err.Description
End Sub

Function Inicializar_UI() As Boolean
On Error GoTo skdjskj

If Not Assinante_IniciarConexaoServidorAssinantes(sServidorAssinantes) Then
   MsgBox "Não foi possível iniciar a conexão ao repositório de assinantes", vbExclamation
   Exit Function
End If

If Not Inicializar_Assinantes() Then Exit Function

Inicializar_UI = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Inicializar_Assinantes() As Boolean
On Error GoTo skdjskd

Set dbgAssinantes.DataSource = Assinantes_Listar()

Inicializar_Assinantes = True

Exit Function
skdjskd:
MsgBox Err.Description
End Function

