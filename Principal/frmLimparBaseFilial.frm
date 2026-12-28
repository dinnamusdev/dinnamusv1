VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLimparBaseFilial 
   BackColor       =   &H00E7F2F5&
   BorderStyle     =   0  'None
   Caption         =   "Iniciando base filial"
   ClientHeight    =   1755
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7230
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   7230
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E7F2F5&
      Caption         =   "Preparando a base para o acesso Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1590
      Left            =   45
      TabIndex        =   0
      Top             =   75
      Width           =   7125
      Begin MSComctlLib.ProgressBar pbBarra 
         Height          =   645
         Left            =   180
         TabIndex        =   1
         Top             =   315
         Width           =   6825
         _ExtentX        =   12039
         _ExtentY        =   1138
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.Label lblMSg 
         BackColor       =   &H00E7F2F5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   195
         TabIndex        =   2
         Top             =   1020
         Width           =   6780
      End
   End
End
Attribute VB_Name = "frmLimparBaseFilial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cnConexao As New ADODB.Connection

Public Function LimparBaseDaFilial() As Boolean
On Error GoTo skdjskj
Dim rstTabelas As New ADODB.Recordset

Set rstTabelas = cnConexao.Execute("select nometabela,ComandoLimpeza from sincronismo_tabelas where isnull(comandolimpeza,'')<>'' ORDER BY COMANDOLIMPEZA DESC")
With rstTabelas
     If .RecordCount > 0 Then
        pbBarra.Min = 1
        pbBarra.Max = .RecordCount
        .MoveFirst
        While Not .EOF
                   DoEvents
                   
                   lblMSg = " Processando Tabela " & .Fields("nometabela").Value & "....Aguarde"
                   
                   cnConexao.Execute .Fields("comandolimpeza").Value & " " & .Fields("nometabela").Value
                   
                   pbBarra.Value = .AbsolutePosition
                  .MoveNext
        Wend
     End If
End With

LimparBaseDaFilial = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub Form_Activate()
LimparBaseDaFilial
Unload Me
End Sub

