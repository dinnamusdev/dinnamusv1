VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmTemplateSalvos 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Templates Salvos"
   ClientHeight    =   4860
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   7170
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   7170
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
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
      Height          =   915
      Left            =   5730
      Picture         =   "frmTemplateSalvos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3765
      Width           =   1290
   End
   Begin VB.CommandButton cmdExcluirTemplate 
      Caption         =   "&Excluir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   3930
      Picture         =   "frmTemplateSalvos.frx":055C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3765
      Width           =   1290
   End
   Begin VB.CommandButton cmdEditar 
      Caption         =   "&Editar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   2640
      Picture         =   "frmTemplateSalvos.frx":0A91
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3765
      Width           =   1290
   End
   Begin VB.CommandButton cmdSelecionar 
      Caption         =   "&Selecionar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1260
      Left            =   30
      Picture         =   "frmTemplateSalvos.frx":0EDF
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3570
      Width           =   2010
   End
   Begin MSDataGridLib.DataGrid dbgTemplateSalvos 
      Height          =   3570
      Left            =   -15
      TabIndex        =   0
      Top             =   0
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   6297
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   29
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
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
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
            ColumnWidth     =   6375,119
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1260
      Left            =   -15
      TabIndex        =   1
      Top             =   3555
      Width           =   7140
   End
End
Attribute VB_Name = "frmTemplateSalvos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nIDTemplate As Integer
Public nIDTemplate_Salvo As Integer
Public NomeTemplate_Salvo As String
Private bFormActive As Boolean
Private Sub Command1_Click()
Unload Me
End Sub

Function IniciarUI() As Boolean
On Error GoTo SKDJSK

Set dbgTemplateSalvos.DataSource = BI_TemplatesSalvos_Por_Visao(nIDTemplate)


IniciarUI = True
Exit Function
SKDJSK:
MsgBox Err.Description
End Function

Private Sub cmdEditar_Click()
On Error GoTo SKDJSK
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgTemplateSalvos.DataSource
    
    If rstTmp.AbsolutePosition > 0 Then
        frmSalvarTemplate.ID = rstTmp.Fields("id").Value
        frmSalvarTemplate.txtNomeVisao = rstTmp.Fields("nome").Value
        frmSalvarTemplate.bEditar = True
        frmSalvarTemplate.Show 1
        
        If frmSalvarTemplate.OK Then
           If BI_AlterarNomeTemplate(frmSalvarTemplate.ID, frmSalvarTemplate.cNomeVisao) Then
              IniciarUI
              MsgBox "TEMPLATE ALTERADO COM SUCESSO", vbInformation
           End If
        End If
        
    End If
    
    
Exit Sub
SKDJSK:
MsgBox Err.Description
    
End Sub

Private Sub cmdExcluirTemplate_Click()
On Error GoTo SKDJSK
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgTemplateSalvos.DataSource
    
    If rstTmp.AbsolutePosition > 0 Then
        'If frmSalvarTemplate.OK Then
        If MsgBox("CONFIRMA A EXCLUSÃO DO TEMPLATE ?", vbQuestion + vbYesNo) = vbYes Then
           If BI_ExcluirTemplate(rstTmp.Fields("id").Value) Then
              IniciarUI
              MsgBox "TEMPLATE EXCLUIDO COM SUCESSO", vbInformation
           End If
        End If
    End If
    
Exit Sub
SKDJSK:
MsgBox Err.Description
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo kdskdjk

Dim rst As New ADODB.Recordset

Set rst = dbgTemplateSalvos.DataSource

If rst.AbsolutePosition > 0 Then
    nIDTemplate_Salvo = rst.Fields("id").Value
    NomeTemplate_Salvo = rst.Fields("nome").Value
    nIDTemplate = rst.Fields("id_template").Value
End If
Unload Me

Exit Sub
kdskdjk:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    nIDTemplate_Salvo = 0
    If Not IniciarUI Then Unload Me
    bFormActive = True
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    bFormActive = False
    'nIDTemplate_Salvo = 0
End Sub
