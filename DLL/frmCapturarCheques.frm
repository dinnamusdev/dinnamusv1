VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmCapturarCheques 
   BackColor       =   &H00BDD0D0&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4920
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11700
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   4920
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDadosCheque 
      BackColor       =   &H00BDD0D0&
      Caption         =   "Cadastro de Cheque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3570
      Left            =   5505
      TabIndex        =   8
      Top             =   645
      Visible         =   0   'False
      Width           =   6105
      Begin VB.TextBox txtDados 
         DataField       =   "numero"
         Height          =   315
         Index           =   0
         Left            =   4155
         TabIndex        =   12
         Top             =   930
         Width           =   1665
      End
      Begin VB.TextBox txtDados 
         DataField       =   "agencia"
         Height          =   315
         Index           =   1
         Left            =   1320
         TabIndex        =   16
         Top             =   1755
         Width           =   1665
      End
      Begin VB.TextBox txtDados 
         DataField       =   "conta"
         Height          =   315
         Index           =   2
         Left            =   4200
         TabIndex        =   18
         Top             =   1740
         Width           =   1665
      End
      Begin VB.TextBox txtDados 
         DataField       =   "titular"
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   20
         Top             =   2175
         Width           =   4155
      End
      Begin VB.TextBox txtDados 
         DataField       =   "cpf"
         Height          =   315
         Index           =   4
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   22
         Top             =   2580
         Width           =   3240
      End
      Begin VB.CommandButton cmdGravarDadosCheques 
         Caption         =   "&Gravar"
         Height          =   315
         Left            =   1710
         TabIndex        =   24
         Top             =   3105
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   315
         Left            =   3015
         TabIndex        =   26
         Top             =   3105
         Width           =   1095
      End
      Begin MSDataListLib.DataCombo dlBancos 
         DataField       =   "banco"
         Height          =   315
         Left            =   1335
         TabIndex        =   14
         Top             =   1305
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin MSMask.MaskEdBox mskDados 
         DataField       =   "vencimento"
         Height          =   330
         Index           =   0
         Left            =   1335
         TabIndex        =   9
         Top             =   495
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDados 
         DataField       =   "valor"
         Height          =   330
         Index           =   1
         Left            =   1335
         TabIndex        =   10
         Top             =   915
         Width           =   1650
         _ExtentX        =   2910
         _ExtentY        =   582
         _Version        =   393216
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   5520
         Picture         =   "frmCapturarCheques.frx":0000
         Top             =   2145
         Width           =   480
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Vencimento"
         Height          =   300
         Left            =   225
         TabIndex        =   25
         Top             =   510
         Width           =   1050
      End
      Begin VB.Label Label3 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Valor"
         Height          =   300
         Left            =   225
         TabIndex        =   23
         Top             =   930
         Width           =   1050
      End
      Begin VB.Label Label4 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Nro Cheque"
         Height          =   300
         Left            =   3045
         TabIndex        =   21
         Top             =   930
         Width           =   1050
      End
      Begin VB.Label Label5 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Banco"
         Height          =   315
         Left            =   225
         TabIndex        =   19
         Top             =   1320
         Width           =   1050
      End
      Begin VB.Label Label6 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Agencia"
         Height          =   300
         Left            =   225
         TabIndex        =   17
         Top             =   1770
         Width           =   1050
      End
      Begin VB.Label Label7 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Conta"
         Height          =   300
         Left            =   3060
         TabIndex        =   15
         Top             =   1755
         Width           =   1080
      End
      Begin VB.Label Label8 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Titular"
         Height          =   300
         Left            =   225
         TabIndex        =   13
         Top             =   2205
         Width           =   1050
      End
      Begin VB.Label Label9 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " CPF"
         Height          =   300
         Left            =   225
         TabIndex        =   11
         Top             =   2580
         Width           =   1050
      End
   End
   Begin VB.Frame fraSombra 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Height          =   3510
      Left            =   5385
      TabIndex        =   27
      Top             =   885
      Visible         =   0   'False
      Width           =   6075
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cheque Informados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3330
      Left            =   105
      TabIndex        =   5
      Top             =   675
      Width           =   11460
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   30
         Left            =   2805
         TabIndex        =   6
         Top             =   3975
         Width           =   30
         _ExtentX        =   53
         _ExtentY        =   53
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSDataGridLib.DataGrid dbgCheques 
         Bindings        =   "frmCapturarCheques.frx":0442
         Height          =   2895
         Left            =   120
         TabIndex        =   7
         Top             =   345
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   5106
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   15400445
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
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
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "Vencimento"
            Caption         =   "Vencto."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "valor"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "numero"
            Caption         =   "Nr.Cheque"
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
         BeginProperty Column04 
            DataField       =   "Agencia"
            Caption         =   "Agencia"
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
            DataField       =   "conta"
            Caption         =   "Conta"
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
            DataField       =   "titular"
            Caption         =   "Titular"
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
         BeginProperty Column07 
            DataField       =   "CPF"
            Caption         =   "CPF Titular"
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
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1244,976
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   870,236
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   824,882
            EndProperty
            BeginProperty Column06 
               Locked          =   -1  'True
               ColumnWidth     =   1904,882
            EndProperty
            BeginProperty Column07 
               Locked          =   -1  'True
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame frameBotoes 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   690
      Left            =   120
      TabIndex        =   0
      Top             =   4050
      Width           =   11460
      Begin VB.CommandButton cmdEditar 
         Caption         =   "&Editar"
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
         Left            =   30
         TabIndex        =   30
         Top             =   180
         Width           =   1575
      End
      Begin VB.CommandButton cmdRepetirContaCorrente 
         Caption         =   "&Repetir Dados Bancários"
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
         Left            =   3375
         TabIndex        =   29
         Top             =   165
         Width           =   2340
      End
      Begin VB.CommandButton cmdRepetirTitular 
         Caption         =   "Repetir &Titular"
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
         Left            =   1725
         TabIndex        =   28
         Top             =   165
         Width           =   1575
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
         Height          =   375
         Left            =   7590
         TabIndex        =   2
         Top             =   165
         Width           =   1545
      End
      Begin VB.CommandButton cmdSelecionar 
         Caption         =   "&Confirmar"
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
         Left            =   5865
         TabIndex        =   1
         Top             =   165
         Width           =   1545
      End
   End
   Begin VB.Label lblTitulo 
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "CHEQUES RECEBIDOS"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      Left            =   195
      TabIndex        =   3
      Top             =   60
      Width           =   8835
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11685
   End
End
Attribute VB_Name = "frmCapturarCheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bExecutou_FormActive As Boolean


Private Sub cmdCancelar_Click()
On Error GoTo kdjsk

FrameDetalhesCheque_Ocultar


Exit Sub
kdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdCancelar_GotFocus()
Me.KeyPreview = True
End Sub

Private Sub cmdCancelar_LostFocus()
Me.KeyPreview = False
End Sub

Private Sub cmdEditar_Click()
FrameDetalhesCheque_Exibir
End Sub

Private Sub cmdFechar_Click()
On Error GoTo skdjskj

    Set rstCheque_CapturarCheques_Retorno = rstCheques_Original
        
    Unload Me
    
    
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Private Sub Command1_Click()

End Sub

Private Sub cmdGravarDadosCheques_Click()
On Error GoTo skdjsk
GravarCampos rstCheque_CapturarCheques
With rstCheque_CapturarCheques
    .UpdateBatch
    .MoveNext
    .MovePrevious
    If .AbsolutePosition < .RecordCount Then
       .MoveNext
       AtualizaTituloFrameCheques .AbsolutePosition
       VincularCampos rstCheque_CapturarCheques
       mskDados(0).SetFocus
    Else
       FrameDetalhesCheque_Ocultar
    End If
End With


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Sub AtualizaTituloFrameCheques(nSequencial As Integer)
On Error GoTo skjdskjk

fraDadosCheque.Caption = "Cadastro do Cheque " & nSequencial & "/" & rstCheque_CapturarCheques.RecordCount



Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Private Sub cmdGravarDadosCheques_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub cmdGravarDadosCheques_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub cmdRepetirContaCorrente_Click()
If MsgBox("Deseja repetir os dados bancários para TODOS OS CHEQUES ?", vbYesNo + vbInformation) = vbYes Then
   If Not RepetirDados("Dados Bancarios") Then
     MsgBox "Não foi possível repetir os dados do titular", vbInformation
   End If
End If

End Sub

Private Sub cmdRepetirTitular_Click()

If MsgBox("Deseja repetir o titular para TODOS OS CHEQUES ?", vbYesNo + vbInformation) = vbYes Then
   If Not RepetirDados("Titular") Then
     MsgBox "Não foi possível repetir os dados do titular", vbInformation
   End If
End If


End Sub
Function RepetirDados(cTipo As String) As Boolean
On Error GoTo kjdskdj

Dim rstTmpCheques As ADODB.Recordset

Set rstTmpCheques = dbgCheques.DataSource

With rstTmpCheques
     If .RecordCount > 0 Then
        If .AbsolutePosition > 0 Then
           Dim cNomeTitular As String
           Dim cCPFTitular As String
           Dim cBanco As String
           Dim cConta As String
           Dim cAgencia As String
           
           cNomeTitular = IIf(IsNull(!Titular), "", !Titular)
           cCPFTitular = IIf(IsNull(!CPF), "", !CPF)
           cBanco = IIf(IsNull(!Banco), "", !Banco)
           cConta = IIf(IsNull(!Conta), "", !Conta)
           cAgencia = IIf(IsNull(!Agencia), "", !Agencia)
           
           .MoveFirst
           While Not .EOF
                     If cTipo = "Titular" Then
                       !Titular = cNomeTitular
                       !CPF = cCPFTitular
                     Else
                       !Banco = cBanco
                       !Conta = cConta
                       !Agencia = cAgencia
                     End If
                     .MoveNext
           Wend
        End If
     End If
End With

RepetirDados = True

Exit Function
kjdskdj:
MsgBox Err.Description
End Function

Private Sub cmdSelecionar_Click()
On Error GoTo skjdskj

If Not ValidarDadosCheque_Valores() Then
   MsgBox "Os valores informados não são iguais ao da forma de pagamento", vbInformation
Else
   
   Set rstCheque_CapturarCheques_Retorno = rstCheque_CapturarCheques.Clone(adLockReadOnly)
   
   Unload Me
End If


Exit Sub
skjdskj:
MsgBox Err.Description
End Sub

Private Sub dbgCheques_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgCheques_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsk

If KeyAscii = 13 Then
    cmdEditar_Click
Else
    Form_KeyPress KeyAscii
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub


Private Sub dbgCheques_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dlBancos_GotFocus()
Me.KeyPreview = False
End Sub


Private Sub dlBancos_KeyDown(KeyCode As Integer, Shift As Integer)
EcoaTeclaPressionada KeyCode
End Sub

Private Sub dlBancos_LostFocus()
Me.KeyPreview = True
End Sub

 

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo sdkfjdkj

If KeyAscii = 27 Then
   cmdFechar_Click
End If


Exit Sub
sdkfjdkj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo ksdjskjdk

If Not bExecutou_FormActive Then

    rstCheque_CapturarCheques.MoveFirst
    
    Set dbgCheques.DataSource = rstCheque_CapturarCheques
    dbgCheques.Refresh
    
    dbgCheques.SetFocus
    
    bExecutou_FormActive = True
    
    PreencherComboBanco
    
    Me.Top = nTop_CapturarCheque
    Me.Left = nLeft_CapturarCheque
    
End If
Exit Sub
ksdjskjdk:
MsgBox Err.Description
End Sub

Sub FrameDetalhesCheque_Ocultar()
On Error GoTo sdjsk

fraDadosCheque.Visible = False
fraSombra.Visible = False
dbgCheques.Enabled = True
cmdSelecionar.Enabled = True
cmdFechar.Enabled = True
dbgCheques.SetFocus
cmdRepetirContaCorrente.Enabled = True
cmdRepetirTitular.Enabled = True
cmdEditar.Enabled = True


Exit Sub
sdjsk:
MsgBox Err.Description
End Sub
Sub FrameDetalhesCheque_Exibir()
On Error GoTo skdjskj

Dim rstDadosCheques As New ADODB.Recordset

fraDadosCheque.Visible = True
fraSombra.Visible = True

Set rstDadosCheques = dbgCheques.DataSource

VincularCampos rstDadosCheques

dbgCheques.Enabled = False

cmdSelecionar.Enabled = False

cmdFechar.Enabled = False

cmdRepetirContaCorrente.Enabled = False

cmdRepetirTitular.Enabled = False

cmdEditar.Enabled = False

mskDados(0).SetFocus

AtualizaTituloFrameCheques rstDadosCheques.AbsolutePosition

'VincularCampos False

Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub
Sub VincularCampos(rstDadosCheques_Vincular As ADODB.Recordset)
On Error GoTo sdkjskj


For i = 0 To txtDados.Count - 1
    txtDados(i) = rstDadosCheques_Vincular.Fields(txtDados(i).DataField)
Next

For i = 0 To mskDados.Count - 1
    
    mskDados(i) = rstDadosCheques_Vincular.Fields(mskDados(i).DataField)
    
Next

dlBancos = rstDadosCheques_Vincular.Fields(dlBancos.DataField)



Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub
Sub GravarCampos(rstDadosCheques_Vincular As ADODB.Recordset)
On Error GoTo sdkjskj


For i = 0 To txtDados.Count - 1
     rstDadosCheques_Vincular.Fields(txtDados(i).DataField) = txtDados(i)
Next

For i = 0 To mskDados.Count - 1
    
     rstDadosCheques_Vincular.Fields(mskDados(i).DataField) = mskDados(i)
    
Next

rstDadosCheques_Vincular.Fields(dlBancos.DataField) = dlBancos



Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub
Private Sub Form_Load()
bExecutou_FormActive = False
End Sub

Private Sub mskDados_GotFocus(Index As Integer)
Me.KeyPreview = False
mskDados(Index).SelStart = 0
mskDados(Index).SelLength = Len(mskDados(Index))

End Sub

Private Sub mskDados_KeyPress(Index As Integer, KeyAscii As Integer)
EcoaTeclaPressionada KeyAscii
End Sub

Private Sub mskDados_LostFocus(Index As Integer)
Me.KeyPreview = True
End Sub

Private Sub txtDados_GotFocus(Index As Integer)
Me.KeyPreview = False

txtDados(Index).SelStart = 0
txtDados(Index).SelLength = Len(txtDados(Index))

End Sub

Private Sub txtDados_KeyPress(Index As Integer, KeyAscii As Integer)
'If KeyAscii = 13 Then
'Else
    EcoaTeclaPressionada KeyAscii
'End If
End Sub

Private Sub txtDados_LostFocus(Index As Integer)
On Error GoTo akdjskjdk
If Index = 3 Then
    If Len(Trim(txtDados(Index))) > 0 Then
       Dim rstTmp_Cheques As ADODB.Recordset
       Set rstTmp_Cheques = dbgCheques.DataSource
       If rstTmp_Cheques!Titular <> txtDados(Index) Then
          Dim clDadosCliente As New Collection
          Set clDadosCliente = CapturarCheques_ConsultaCliente_Exibir(txtDados(Index), n_CodigoLoja_CapturarCheque)
          With clDadosCliente
              If .Count > 0 Then
                 txtDados(3) = clDadosCliente("Nome")
                 txtDados(4) = clDadosCliente("CPF")
              Else
                 txtDados(3) = rstTmp_Cheques!Titular
                 txtDados(4) = rstTmp_Cheques!CPF
                 txtDados(3).SetFocus
              End If
          End With
       End If
    End If
End If

Me.KeyPreview = True

Exit Sub
akdjskjdk:
MsgBox Err.Description
End Sub
Sub EcoaTeclaPressionada(KeyAscii As Integer)

If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
    FrameDetalhesCheque_Ocultar
End If

End Sub

Function PreencherComboBanco() As Boolean
On Error GoTo skdjsakj

Set dlBancos.RowSource = dDaoDinnamus.GerarResultSet("SELECT NumeroBanco,Nome FROM Banco")
dlBancos.ListField = "Nome"
PreencherComboBanco = True

Exit Function
skdjsakj:
MsgBox Err.Description
End Function

Function ValidarDadosCheque_Valores() As Boolean
On Error GoTo sdjskj

Dim rstTmp_Cheques As New ADODB.Recordset
Dim nValorTotalChequesInformado As Currency
Dim nValorTotalCheques As Currency
Set rstTmp_Cheques = dbgCheques.DataSource

With rstTmp_Cheques
     .MoveFirst
    While Not .EOF
              nValorTotalChequesInformado = nValorTotalChequesInformado + !Valor
              .MoveNext
    Wend
End With
Dim clDadosCheque As New Collection
For i = 1 To CapturarCheques_clCheques.Count
    Set clDadosCheque = CapturarCheques_clCheques(i)
    nValorTotalCheques = nValorTotalCheques + clDadosCheque("Valor")
Next

If nValorTotalCheques = nValorTotalChequesInformado Then ValidarDadosCheque_Valores = True

Exit Function
sdjskj:
MsgBox Err.Description
End Function
