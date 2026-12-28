VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form apagar_CentroDeCusto 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Centro de Custo"
   ClientHeight    =   5055
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7305
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5055
   ScaleWidth      =   7305
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Height          =   1035
      Left            =   90
      TabIndex        =   1
      Top             =   3930
      Width           =   7170
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   240
         Picture         =   "apagar_CentroDeCusto.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Editar"
         Height          =   765
         Left            =   2055
         Picture         =   "apagar_CentroDeCusto.frx":0BBF
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar"
         Height          =   765
         Left            =   3870
         Picture         =   "apagar_CentroDeCusto.frx":1633
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   5685
         Picture         =   "apagar_CentroDeCusto.frx":22A9
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   180
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Lista de C. de Custo Disponíveis"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3660
      Left            =   90
      TabIndex        =   0
      Top             =   135
      Width           =   7185
      Begin MSDataGridLib.DataGrid dbgCentroCusto 
         Height          =   3075
         Left            =   195
         TabIndex        =   2
         Top             =   390
         Width           =   6840
         _ExtentX        =   12065
         _ExtentY        =   5424
         _Version        =   393216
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Codigo"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4619,906
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "apagar_CentroDeCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cCentroCusto As New CentroDeCusto


Private Sub cmdAdd_Click()
On Error GoTo skdjskj

        
        Set apagar_centrodecusto_form.cCentroDeCusto = New CentroDeCusto
        apagar_centrodecusto_form.Show 1
        Set cCentroCusto = apagar_centrodecusto_form.cCentroDeCusto
        If cCentroCusto.codigo > 0 Then
            cCentroCusto.Loja = Form1.lojaAtual.Recordset!codigo
            If CentroCustoIncluir(cCentroCusto) Then
               InicializarUI
               MsgBox "Centro de Custo Incluido com sucesso !!!", vbInformation
            Else
               MsgBox "Não foi possível incluir o centro de custo !!!", vbInformation
            End If
            
        End If




Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo skdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCentroCusto.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a exclusão do centro de custo?", vbQuestion + vbYesNo) = vbYes Then
           If CentroCusto_VerificarPodeExcluir(!codigo, Form1.lojaAtual.Recordset!codigo) Then
              If CentroCusto_Excluir(!codigo) Then
                 InicializarUI
                 MsgBox "Centro de Custo excluido com sucesso !!!", vbInformation
              Else
                 MsgBox "Não possível excluir o Centro de Custo !!!", vbExclamation
              End If
           Else
              MsgBox "Existem duplicatas vinculadas ao Centro de custo", vbExclamation
           End If
        End If
    End If

End With
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCentroCusto.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
        With cCentroCusto
             .codigo = rstTmp!codigo
             .Nome = rstTmp!Nome
        End With
        
        Set apagar_centrodecusto_form.cCentroDeCusto = cCentroCusto
        apagar_centrodecusto_form.Show 1
        Set cCentroCusto = apagar_centrodecusto_form.cCentroDeCusto
        If cCentroCusto.codigo > 0 Then
            If CentroCustoUpdate(cCentroCusto) Then
               InicializarUI
               MsgBox "Centro de Custo Atualizado com sucesso !!!", vbInformation
            Else
               MsgBox "Não foi possível atualizar o centro de custo !!!", vbInformation
            End If
            
        End If
        
        
    End If
End With



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

If VerificaAcesso(Me.Name) = 0 Then
    MsgBox "Acesso negado", vbExclamation
    Unload Me
End If

End Sub

Private Sub Form_Load()
On Error GoTo kfjskdj

CentroCusto_IniciarDao

If Not InicializarUI() Then
    MsgBox "Não foi possível iniciar a UI", vbInformation
End If

Exit Sub
kfjskdj:
MsgBox Err.Description
End Sub


Function InicializarUI() As Boolean
On Error GoTo skdjskj

Set dbgCentroCusto.DataSource = CentroCusto_Consultar(Form1.lojaAtual.Recordset!codigo)


InicializarUI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)

CentroCusto_DaoFechar

End Sub


