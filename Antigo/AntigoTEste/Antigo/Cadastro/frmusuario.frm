VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmusuario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de usuários"
   ClientHeight    =   7050
   ClientLeft      =   4455
   ClientTop       =   2595
   ClientWidth     =   7185
   Icon            =   "frmusuario.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   7185
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame2 
      Caption         =   "Opções Gerenciais"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   120
      TabIndex        =   31
      Top             =   5880
      Width           =   5505
      Begin VB.CheckBox chkFields 
         Caption         =   "Permitir visualização total de sistema ( SUPER USUÁRIO )"
         DataField       =   "Acesso_Sistema"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   3
         Left            =   90
         TabIndex        =   17
         Top             =   705
         Width           =   4530
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "(Permite ao usuário o acesso a caixas.)"
         DataField       =   "Acesso_Caixa"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   4
         Left            =   2265
         TabIndex        =   16
         Top             =   315
         Width           =   3105
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "(O usuário é um gerente.)"
         DataField       =   "Gerente"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   1
         Left            =   75
         TabIndex        =   15
         Top             =   300
         Width           =   2310
      End
   End
   Begin VB.CommandButton btAlterar 
      Caption         =   "Alterar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2640
      TabIndex        =   37
      Top             =   4275
      Width           =   735
   End
   Begin VB.TextBox txtFields 
      DataField       =   "email"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   7
      Left            =   3240
      TabIndex        =   6
      Top             =   3075
      Width           =   2295
   End
   Begin VB.ComboBox cbLojas 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "frmusuario.frx":1CFA
      Left            =   1440
      List            =   "frmusuario.frx":1CFC
      TabIndex        =   9
      Top             =   3840
      Width           =   4095
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmusuario.frx":1CFE
      Height          =   1725
      Left            =   120
      TabIndex        =   27
      Top             =   120
      Width           =   5550
      _ExtentX        =   9790
      _ExtentY        =   3043
      _Version        =   393216
      BackColor       =   16777215
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "sigla"
         Caption         =   "Sigla"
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
      BeginProperty Column02 
         DataField       =   "departamento"
         Caption         =   "Departamento"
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2715,024
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1365,165
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   120
      Top             =   600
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
      RecordSource    =   "select * from usuario"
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
   Begin VB.TextBox txtFields 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   5
      Left            =   4440
      PasswordChar    =   "*"
      TabIndex        =   12
      Top             =   4275
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.TextBox txtFields 
      DataField       =   "departamento"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   2
      Left            =   1440
      TabIndex        =   4
      Top             =   2700
      Width           =   4080
   End
   Begin VB.TextBox txtFields 
      DataField       =   "senha"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   4
      Left            =   1440
      PasswordChar    =   "*"
      TabIndex        =   10
      Top             =   4275
      Width           =   1140
   End
   Begin VB.TextBox txtFields 
      DataField       =   "motivo"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   3
      Left            =   3225
      TabIndex        =   8
      Top             =   3435
      Width           =   2310
   End
   Begin VB.CheckBox chkFields 
      DataField       =   "bloqueio"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   2
      Left            =   1455
      TabIndex        =   7
      Top             =   3435
      Width           =   300
   End
   Begin VB.TextBox txtFields 
      DataField       =   "nome"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   1
      Left            =   1440
      TabIndex        =   3
      Top             =   2295
      Width           =   4050
   End
   Begin VB.TextBox txtFields 
      BackColor       =   &H00FFFFFF&
      DataField       =   "sigla"
      DataSource      =   "datPrimaryRS"
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   2
      Top             =   1890
      Width           =   795
   End
   Begin VB.TextBox txtFields 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Index           =   6
      Left            =   4440
      PasswordChar    =   "*"
      TabIndex        =   11
      Top             =   4275
      Visible         =   0   'False
      Width           =   1140
   End
   Begin MSAdodcLib.Adodc vendedor 
      Height          =   330
      Left            =   120
      Top             =   210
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
      RecordSource    =   "SELECT * FROM vendedor WHERE (nome IS NOT NULL) ORDER BY nome"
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
   Begin VB.Frame Frame3 
      Height          =   6960
      Left            =   5760
      TabIndex        =   32
      Top             =   0
      Width           =   1335
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo - F2"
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
         Left            =   100
         Picture         =   "frmusuario.frx":1D19
         Style           =   1  'Graphical
         TabIndex        =   0
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   100
         Picture         =   "frmusuario.frx":28D8
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   2220
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   120
         Picture         =   "frmusuario.frx":334C
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   3690
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   100
         Picture         =   "frmusuario.frx":3FC2
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5175
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   6810
         Left            =   30
         TabIndex        =   33
         Top             =   120
         Width           =   1260
      End
   End
   Begin VB.Frame frmOperadorCaixa 
      Caption         =   "Opções para Operadores de Caixa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Left            =   120
      TabIndex        =   28
      Top             =   4680
      Width           =   5500
      Begin VB.CommandButton btVendedor 
         Caption         =   "Cad. Vendedor"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4080
         TabIndex        =   38
         Top             =   720
         Width           =   1335
      End
      Begin VB.CheckBox chkFields 
         Caption         =   "(O usuário possui a função de caixa.)"
         DataField       =   "caixa"
         DataSource      =   "datPrimaryRS"
         Height          =   255
         Index           =   0
         Left            =   2070
         TabIndex        =   13
         Top             =   278
         Width           =   3270
      End
      Begin MSDataListLib.DataCombo codvenda 
         Bindings        =   "frmusuario.frx":4BC4
         Height          =   315
         Left            =   2040
         TabIndex        =   14
         Top             =   713
         Width           =   1980
         _ExtentX        =   3493
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Vendedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   8
         Left            =   150
         TabIndex        =   30
         Top             =   750
         Width           =   1740
      End
      Begin VB.Label lblLabels 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Operador de Caixa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Index           =   7
         Left            =   135
         TabIndex        =   29
         Top             =   285
         Width           =   1740
      End
   End
   Begin MSAdodcLib.Adodc adoLojas 
      Height          =   330
      Left            =   120
      Top             =   960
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
      RecordSource    =   "select * from Lojas"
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
   Begin MSMask.MaskEdBox Data 
      Height          =   300
      Left            =   1440
      TabIndex        =   5
      Top             =   3045
      Width           =   1020
      _ExtentX        =   1799
      _ExtentY        =   529
      _Version        =   393216
      BackColor       =   16777215
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "E-mail:"
      Height          =   195
      Index           =   14
      Left            =   2730
      TabIndex        =   36
      Top             =   3120
      Width           =   465
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Data de Nasc:"
      Height          =   195
      Index           =   13
      Left            =   180
      TabIndex        =   35
      Top             =   3120
      Width           =   1035
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Loja de Atuação:"
      Height          =   195
      Index           =   12
      Left            =   180
      TabIndex        =   34
      Top             =   3885
      Width           =   1215
   End
   Begin VB.Label lblLabels 
      Alignment       =   1  'Right Justify
      Caption         =   "Confirme:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   6
      Left            =   3420
      TabIndex        =   26
      Top             =   4312
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Departamento:"
      Height          =   195
      Index           =   5
      Left            =   180
      TabIndex        =   25
      Top             =   2715
      Width           =   1050
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Senha:"
      Height          =   195
      Index           =   4
      Left            =   180
      TabIndex        =   24
      Top             =   4290
      Width           =   510
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Motivo:"
      Height          =   195
      Index           =   3
      Left            =   2640
      TabIndex        =   23
      Top             =   3480
      Width           =   555
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Bloqueio:"
      Height          =   195
      Index           =   2
      Left            =   180
      TabIndex        =   22
      Top             =   3480
      Width           =   660
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Nome:"
      Height          =   195
      Index           =   1
      Left            =   180
      TabIndex        =   21
      Top             =   2310
      Width           =   465
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      Caption         =   "Sigla:"
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   1
      Top             =   1905
      Width           =   390
   End
End
Attribute VB_Name = "frmusuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private vVolta As Integer
Private bControleFoco As Boolean

Private Sub btAlterar_Click()
If Len(Trim(txtFields(4).Text)) > 0 Then
    lblLabels(6).Visible = True
    lblLabels(6) = "Senha Atual"
    txtFields(5).Visible = True
    txtFields(6).Visible = False
    txtFields(5).SetFocus
Else
    txtFields(4).Enabled = True
End If
End Sub

Private Sub btVendedor_Click()
On Error GoTo Erro
    vVolta = 1
    frmvendedor.Show 1
    vendedor.Refresh
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cbLojas_GotFocus()
cbLojas.BackColor = &HC0FFFF
End Sub

Private Sub cbLojas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       If txtFields(4).Enabled = True Then
            'txtFields(4).SetFocus
       Else
            'cmdUpdate.SetFocus
       End If
    End If
    KeyAscii = 0
End Sub

Private Sub cbLojas_LostFocus()
cbLojas.BackColor = &HFFFFFF
End Sub

Private Sub chkFields_Click(Index As Integer)
On Error GoTo DKDJDKFJD
If chkFields(0).Value = 0 Then
   codvenda.Enabled = False
Else
   codvenda.Enabled = True
End If
    If chkFields(1).Value = 1 And chkFields(3).Enabled = True Then
        chkFields(3).Value = 1
        chkFields(0).Value = 0
        chkFields(3).Enabled = False
        chkFields(0).Enabled = False
        frmOperadorCaixa.Enabled = False
    ElseIf chkFields(1).Value = 0 And chkFields(3).Enabled = False Then
        chkFields(3).Enabled = True
        frmOperadorCaixa.Enabled = True
        chkFields(0).Enabled = True
        chkFields(0).Value = 0
        chkFields(3).Value = 0
    End If

Exit Sub
DKDJDKFJD:
MsgBox Err.Description
Resume Next
End Sub

Private Sub chkFields_GotFocus(Index As Integer)
If Index = 1 And bControleFoco And chkFields(0).Enabled = True Then
    bControleFoco = False
     
    chkFields(0).SetFocus
End If
chkFields(Index).BackColor = &HC0FFFF

End Sub

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               'txtFields(3).SetFocus
            End If
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub chkFields_LostFocus(Index As Integer)
chkFields(Index).BackColor = &H8000000F
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub codvenda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    'chkFields(1).SetFocus
End If
End Sub

Private Sub Data_GotFocus()
Data.BackColor = &HC0FFFF
End Sub

Private Sub Data_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
     '   txtFields(7).SetFocus
    End If
End Sub

Private Sub Data_LostFocus()
Data.BackColor = &HFFFFFF
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Erro
    Dim i As Integer
    If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then Exit Sub
    
    If IsNull(datPrimaryRs.Recordset!Loja_trabalho) = False Or Len(Trim(datPrimaryRs.Recordset!Loja_trabalho)) > 0 Then
        i = datPrimaryRs.Recordset!Loja_trabalho
        cbLojas.Text = cbLojas.List(i)
    Else
        cbLojas.Text = ""
    End If
    If IsNull(datPrimaryRs.Recordset!senha) = True Or Len(Trim(datPrimaryRs.Recordset!Loja_trabalho)) <= 0 Then
        txtFields(4).Text = ""
        txtFields(4).Enabled = True
    Else
        txtFields(4).Enabled = False
    End If
    If IsNull(datPrimaryRs.Recordset!Acesso_Sistema) = True Then
        chkFields(3).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!bloqueio) = True Then
        chkFields(2).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!caixa) = True Then
        chkFields(0).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!Gerente) = True Then
        chkFields(1).Value = 0
    End If
    If IsNull(datPrimaryRs.Recordset!Acesso_Caixa) = True Then
        chkFields(4).Value = 0
    End If
    If Not IsNull(datPrimaryRs.Recordset!nascimento) Then
        Data.Text = datPrimaryRs.Recordset!nascimento
    Else
        Data.Text = "  /  /  "
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
If vVolta = 1 Then
    If codvenda.Enabled = True Then
        codvenda.SetFocus
    Else
        btVendedor.SetFocus
    End If
    Exit Sub
Else
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    adoLojas.Refresh
    With adoLojas.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
            cbLojas.AddItem "0 - TODAS AS LOJAS", 0
            While Not .EOF
                If Not IsNull(!nome) Then
                   cbLojas.AddItem !Codigo & " - " & !nome ', !Codigo
                Else
                   cbLojas.AddItem !Codigo & " - " ', !Codigo
                End If
                .MoveNext
            Wend
             
           .MoveFirst
        End If
    End With
    cbLojas.Refresh
    If datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePage > 0 Then
       If Not IsNull(datPrimaryRs.Recordset!Loja_trabalho) Then
          i = datPrimaryRs.Recordset!Loja_trabalho
          cbLojas.Text = cbLojas.List(i)
       End If
    End If

    cmdAdd.SetFocus
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
   With datPrimaryRs.Recordset
                 .AddNew
                 txtFields(0).SetFocus
                 lblLabels(6) = "Confirme"
                 
            End With
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
     
                 If datPrimaryRs.Recordset.RecordCount > 0 And datPrimaryRs.Recordset.AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do usuário ?", vbYesNo, "Cadastro de usuários")
                    If nRet = 6 Then
                      With datPrimaryRs.Recordset
                            .Delete
                            .MoveNext
                      End With
                      datPrimaryRs.Refresh
                      
                    End If
                    
                 End If
            
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr
   With datPrimaryRs.Recordset
                    
                 If .AbsolutePosition > 0 Then
                     If Len(Trim(cbLojas.Text)) = 0 Then
                        MsgBox "Informe uma LOJA DE ATUAÇÃO para finalizar o cadastro.", vbInformation, "Falta Loja de Atuação"
                        Exit Sub
                     End If
                     If Len(Trim(codvenda)) > 0 Then
                        With vendedor.Recordset
                             If .RecordCount > 0 Then
                                .MoveFirst
                                .Find ("nome='" & codvenda & "'")
                                datPrimaryRs.Recordset!codvenda = !Codigo
                             End If
                        End With
                     End If
                     Dim arr As Variant
                     arr = Split(cbLojas.Text, " - ", 2)
                     !Loja_trabalho = CInt(arr(0))
                     If Len(Trim(Data.Text)) > 0 And IsDate(Data.Text) Then
                        datPrimaryRs.Recordset!nascimento = Format(Data.Text, "mm/dd/yy")
                     End If
                     datPrimaryRs.Recordset.Update
                 End If
            End With
    Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub


Private Sub txtFields_Change(Index As Integer)
On Error GoTo skdjskdjk
If Index = 0 Then
    If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then Exit Sub
    If IsNull(datPrimaryRs.Recordset!codvenda) = False Then
       vendedor.Refresh
       With vendedor.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               .Find ("codigo=" & datPrimaryRs.Recordset!codvenda)
               codvenda = !nome
               codvenda.Enabled = True
             End If
        End With
    Else
       codvenda.Enabled = False
       codvenda = ""
    End If
End If

Exit Sub
skdjskdjk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub txtFields_GotFocus(Index As Integer)
txtFields(Index).BackColor = &HC0FFFF
End Sub

 
Private Sub txtFields_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
       cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If
    If KeyCode = 13 Then
    
        If Index >= 0 And Index <= 1 Then
          ' txtFields(Index + 1).SetFocus
        ElseIf Index = 2 Then
              ' Data.SetFocus
               Data.SelLength = Len(Data.Text)
        ElseIf Index = 3 Then
               'cbLojas.SetFocus
        ElseIf Index = 4 Then
               lblLabels(6).Visible = True
               lblLabels(6) = "Confirme:"
               txtFields(6).Visible = True
               txtFields(5).Visible = False
               txtFields(6) = ""
              ' txtFields(6).SetFocus
        ElseIf Index = 6 Then
               If Trim(UCase(txtFields(4))) <> Trim(UCase(txtFields(6))) Then
                  MsgBox "Senha não confere", vbExclamation, "Cadastro de usuários"
                  txtFields(6) = ""
                 ' txtFields(6).SetFocus
               Else
                  lblLabels(6).Visible = False
                  txtFields(5).Visible = False
                  txtFields(6).Visible = False
                  bControleFoco = True
                  'txtFields(4).Enabled = False
               
                  
                   
               End If
        ElseIf Index = 5 Then
               If Trim(UCase(datPrimaryRs.Recordset!senha)) <> Trim(UCase(txtFields(5))) Then
                  MsgBox "Senha Atual não confere. Tente novamente", vbExclamation, "Cadastro de Usuários"
                  txtFields(5).SetFocus
               Else
                   txtFields(4).Enabled = True
                   txtFields(5).Visible = False
                   lblLabels(6).Visible = False
                   'txtFields(4).SetFocus
                   cbLojas.SetFocus
                   txtFields(5) = ""
               End If
        ElseIf Index = 7 Then
               'chkFields(2).SetFocus
        End If
    
End If

    
    
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
txtFields(Index).BackColor = &HFFFFFF
End Sub
