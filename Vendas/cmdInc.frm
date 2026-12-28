VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmNFeObs 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Observações NFE"
   ClientHeight    =   5010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7035
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   7035
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEscolher 
      Caption         =   "Escolher OBS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   4605
      TabIndex        =   7
      Top             =   1335
      Width           =   2220
   End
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
      Height          =   585
      Left            =   2010
      TabIndex        =   6
      Top             =   4335
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Height          =   150
      Left            =   0
      TabIndex        =   5
      Top             =   4140
      Width           =   7020
   End
   Begin MSDataGridLib.DataGrid dbgOBS 
      Height          =   1200
      Left            =   90
      TabIndex        =   4
      Top             =   90
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   2117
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
         DataField       =   "id"
         Caption         =   "id"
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
         DataField       =   "obs"
         Caption         =   "OBS"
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
            ColumnWidth     =   5130,142
         EndProperty
      EndProperty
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
      Height          =   585
      Left            =   5115
      TabIndex        =   3
      Top             =   4335
      Width           =   1455
   End
   Begin VB.CommandButton cmdExcluir 
      Caption         =   "E&xcluir"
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
      Left            =   3570
      TabIndex        =   2
      Top             =   4335
      Width           =   1455
   End
   Begin VB.CommandButton cmdIncluir 
      Caption         =   "&Incluir"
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
      Left            =   465
      TabIndex        =   1
      Top             =   4335
      Width           =   1455
   End
   Begin VB.TextBox txtOBs 
      Enabled         =   0   'False
      Height          =   2325
      Left            =   75
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   1815
      Width           =   6840
   End
End
Attribute VB_Name = "frmNFeObs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private nOp As Integer
Public dDaoObs As New DAO_DinnamuS.conexao

Private Sub cmdEditar_Click()
On Error GoTo dhjhjsdh
 Dim RSTtMP As New ADODB.Recordset
   Set RSTtMP = dbgOBS.DataSource
If cmdEditar.Caption = "Cancelar" Then
   nOp = 1
   cmdIncluir.Caption = "&Incluir"
   cmdEditar.Caption = "&Editar"
   'cmdEditar.Enabled = False
   cmdExcluir.Enabled = True
   dbgOBS.Enabled = True
   txtOBS.Enabled = False
  
   If RSTtMP.AbsolutePosition > 0 Then
      txtOBS = RSTtMP.Fields("obs").Value
   End If
   
Else
    If RSTtMP.AbsolutePosition <= 0 Then Exit Sub
    If cmdEditar.Caption = "&Editar" Then
       cmdIncluir.Caption = "Gravar"
       cmdEditar.Caption = "Cancelar"
       cmdExcluir.Enabled = False
       dbgOBS.Enabled = False
       txtOBS.Enabled = True
       txtOBS.SetFocus
       nOp = 2
    End If
End If


Exit Sub
dhjhjsdh:
MsgBox Err.Description
 
End Sub

Private Sub cmdEscolher_Click()
On Error GoTo dhjhjsdh
 Dim RSTtMP As New ADODB.Recordset
  Set RSTtMP = dbgOBS.DataSource
  With RSTtMP
     If .AbsolutePosition > 0 Then
        frmNotaFiscalEletronica.txtInfoAdic = .Fields("obs").Value
     End If
  End With
 

Exit Sub
dhjhjsdh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdExcluir_Click()
On Error GoTo ASKDJKAS

Dim RSTtMP As New ADODB.Recordset
Set RSTtMP = dbgOBS.DataSource
With RSTtMP
    If .AbsolutePosition > 0 Then
         If MsgBox("Confirma a exclusão da OBS?", vbYesNo + vbQuestion) = vbYes Then
            If dDaoObs.ExecutaSQL("delete from nfe_obs where id=" & .Fields("id").Value) Then
               InicializaUI
            End If
         End If
    End If
End With


Exit Sub
ASKDJKAS:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdInc_Click()

End Sub

Private Sub cmdIncluir_Click()
On Error GoTo dhjhjsdh

If cmdIncluir.Caption = "&Incluir" Then
   nOp = 1
   cmdIncluir.Caption = "Gravar"
   cmdEditar.Caption = "Cancelar"
   dbgOBS.Enabled = False
   'cmdEditar.Enabled = False
   cmdExcluir.Enabled = False
   txtOBS.Enabled = True
   txtOBS = ""
   txtOBS.SetFocus
Else
   If Len(Trim(txtOBS)) > 0 Then
        If nOp = 1 Then
            If dDaoObs.ExecutaSQL("insert into nfe_obs(obs) values ('" & txtOBS & "')") Then
                MsgBox "Observação gravada com sucesso !!!", vbInformation
                cmdIncluir.Caption = "&Incluir"
                cmdEditar.Caption = "&Editar"
                txtOBS.Enabled = False
            Else
                MsgBox "Não foi possivel gravar a Observação !!!", vbExclamation
            End If
        Else
            Dim rstTmp2 As New ADODB.Recordset
            Set rstTmp2.DataSource = dbgOBS.DataSource
            If rstTmp2.AbsolutePosition > 0 Then
                dDaoObs.ExecutaSQL "UPDATE nfe_obs SET obs='" & txtOBS & "' WHERE id =" & rstTmp2.Fields("id").Value
                MsgBox "Observação gravada com sucesso !!!", vbInformation
                
            End If
        End If
         cmdIncluir.Caption = "&Incluir"
        cmdEditar.Caption = "&Editar"
        'cmdEditar.Enabled = False
        cmdExcluir.Enabled = True
        txtOBS.Enabled = False
        dbgOBS.Enabled = True
        InicializaUI
        
        
    Else
        MsgBox "Digite uma observação", vbExclamation
    End If
End If


Exit Sub
dhjhjsdh:
MsgBox Err.Description
End Sub

Private Sub dbgOBS_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdjskjj
Dim RSTtMP As New ADODB.Recordset
Set RSTtMP = dbgOBS.DataSource

If RSTtMP.AbsolutePosition > 0 Then
   txtOBS = IIf(IsNull(RSTtMP.Fields("obs").Value), "", RSTtMP.Fields("obs").Value)
End If



'InicializaUI = True

Exit Sub
sdjskjj:
MsgBox Err.Description
End Sub

Function InicializaUI() As Boolean
On Error GoTo sdjskjj

Set dbgOBS.DataSource = dDaoObs.GerarResultSet("select * from NFE_Obs")



InicializaUI = True

Exit Function
sdjskjj:
MsgBox Err.Description
End Function

Private Sub Form_Load()
dDaoObs.AbrirConexaoUniversal True
InicializaUI
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoObs.FechaConexaoUniversal , True
End Sub
