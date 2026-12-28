VERSION 5.00
Begin VB.Form frmConfig 
   BackColor       =   &H00DEEBEF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Configurações do Sistema"
   ClientHeight    =   4635
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7800
   Icon            =   "Configuracoes.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   7800
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton btConcluir 
      BackColor       =   &H00D1E0E2&
      Caption         =   "&Concluir"
      Height          =   375
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4080
      Width           =   1335
   End
   Begin VB.CommandButton btVoltar 
      BackColor       =   &H00D1E0E2&
      Caption         =   "<< &Voltar"
      Height          =   375
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   4080
      Width           =   1335
   End
   Begin VB.CommandButton btAvancar 
      BackColor       =   &H00D1E0E2&
      Caption         =   "&Avançar >>"
      Height          =   375
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Frame fraConect 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   30
      Top             =   840
      Width           =   7605
      Begin VB.OptionButton optGerencia 
         BackColor       =   &H00E7F2F5&
         Caption         =   "SQL Server 2000"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   37
         Top             =   720
         Value           =   -1  'True
         Width           =   2175
      End
      Begin VB.TextBox txSenhausuario 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         IMEMode         =   3  'DISABLE
         Left            =   240
         PasswordChar    =   "*"
         TabIndex        =   36
         Text            =   "sa"
         Top             =   2280
         Width           =   3315
      End
      Begin VB.TextBox txNomeUsuario 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   240
         TabIndex        =   35
         Text            =   "sa"
         Top             =   1440
         Width           =   3315
      End
      Begin VB.Label lbAviso 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(Informe a senha do usuário cadastrado no servidor.)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   3600
         TabIndex        =   71
         Top             =   1515
         Visible         =   0   'False
         Width           =   3885
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(É recomendado não alterar este campo.)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   210
         Left            =   3600
         TabIndex        =   38
         Top             =   2400
         Width           =   3000
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SENHA DO SERVIDOR :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   34
         Top             =   2040
         Width           =   2190
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NOME DO USUÁRIO DO SERVIDOR :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   33
         Top             =   1200
         Width           =   3390
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "GERENCIADOR DE BANCO DE DADOS DO SERVIDOR :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   5070
      End
      Begin VB.Label Label12 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   31
         Top             =   120
         Width           =   7605
      End
   End
   Begin VB.Frame fraInicial 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   27
      Top             =   840
      Width           =   7605
      Begin VB.OptionButton optMenu 
         BackColor       =   &H00E7F2F5&
         Caption         =   "Desativar cópia do sistema."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   840
         TabIndex        =   73
         Top             =   2520
         Width           =   3975
      End
      Begin VB.OptionButton optMenu 
         BackColor       =   &H00E7F2F5&
         Caption         =   "Iniciar o processo de Ativação da cópia ddo sistema."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   840
         TabIndex        =   72
         Top             =   2040
         Width           =   5895
      End
      Begin VB.OptionButton optMenu 
         BackColor       =   &H00E7F2F5&
         Caption         =   "Remover todas as configurações."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   2
         Top             =   1560
         Width           =   3975
      End
      Begin VB.OptionButton optMenu 
         BackColor       =   &H00E7F2F5&
         Caption         =   "Reconfigurar ou reparar."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   1
         Top             =   1080
         Width           =   3615
      End
      Begin VB.OptionButton optMenu 
         BackColor       =   &H00E7F2F5&
         Caption         =   "Iniciar a configuração do sitema."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   0
         Top             =   600
         Width           =   3735
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OPÇÕES DE CONFIGURAÇÕES:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   29
         Top             =   240
         Width           =   2955
      End
      Begin VB.Label Label8 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   28
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraServidor 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   4
      Top             =   840
      Width           =   7605
      Begin VB.CommandButton btAtualizarSev 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Atualizar Lista de Servidores"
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
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   2700
         Width           =   3955
      End
      Begin VB.CommandButton btTrocar 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Trocar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Index           =   3
         Left            =   6885
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   2605
         Width           =   615
      End
      Begin VB.CommandButton btTrocar 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Trocar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Index           =   2
         Left            =   6885
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   1915
         Width           =   615
      End
      Begin VB.CommandButton btTrocar 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Trocar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Index           =   1
         Left            =   6885
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   1225
         Width           =   615
      End
      Begin VB.CommandButton btTrocar 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Trocar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Index           =   0
         Left            =   6885
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   535
         Width           =   615
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Add >>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   340
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox txServerAtivo04 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4320
         TabIndex        =   15
         Top             =   2595
         Width           =   2440
      End
      Begin VB.TextBox txServerAtivo03 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4320
         TabIndex        =   13
         Top             =   1905
         Width           =   2440
      End
      Begin VB.TextBox txServerAtivo02 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4320
         TabIndex        =   11
         Top             =   1215
         Width           =   2440
      End
      Begin VB.TextBox txServerAtivo01 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4320
         TabIndex        =   9
         Top             =   525
         Width           =   2440
      End
      Begin VB.TextBox txServidor 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   3220
      End
      Begin VB.ListBox lbServidores 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1980
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   3975
      End
      Begin VB.Label lbServer04 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sevidor Secundário 03:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4320
         TabIndex        =   16
         Top             =   2310
         Width           =   2220
      End
      Begin VB.Label lbServer03 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sevidor Secundário 02:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4320
         TabIndex        =   14
         Top             =   1620
         Width           =   2220
      End
      Begin VB.Label lbServer02 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sevidor Secundário 01:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4320
         TabIndex        =   12
         Top             =   930
         Width           =   2220
      End
      Begin VB.Label lbServer01 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Servidor Principal:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4320
         TabIndex        =   10
         Top             =   240
         Width           =   1785
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lista de Servidores Disponíveis"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   2970
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   21
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraConfDinnamuS 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   59
      Top             =   840
      Width           =   7605
      Begin VB.TextBox txUsuarioDin 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         TabIndex        =   64
         Top             =   435
         Width           =   4215
      End
      Begin VB.TextBox txSenhaDin 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4440
         TabIndex        =   63
         Top             =   435
         Width           =   1425
      End
      Begin VB.TextBox txSenha2Din 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6000
         TabIndex        =   62
         Top             =   435
         Width           =   1425
      End
      Begin VB.TextBox txProcessando2 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   60
         Top             =   945
         Width           =   7335
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do Usuário do DinnamuS:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   120
         TabIndex        =   67
         Top             =   195
         Width           =   3045
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Senha Usuário:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4440
         TabIndex        =   66
         Top             =   195
         Width           =   1455
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Confirmação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6000
         TabIndex        =   65
         Top             =   195
         Width           =   1275
      End
      Begin VB.Label Label24 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   61
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraProcessando2 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   68
      Top             =   840
      Width           =   7605
      Begin VB.TextBox txProcessando3 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Left            =   140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   69
         Top             =   220
         Width           =   7335
      End
      Begin VB.Label Label28 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   70
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraProcessando 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   47
      Top             =   840
      Width           =   7605
      Begin VB.TextBox txProcessando 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2655
         Left            =   140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   49
         Top             =   220
         Width           =   7335
      End
      Begin VB.Label Label23 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   48
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraMensagem02 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   42
      Top             =   840
      Width           =   7605
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "- Informar a senha do Usuário de Conexão com o Banco de Dados;"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   46
         Top             =   1920
         Width           =   7215
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "- Informar o nome do Usuário de Conexão com o Banco de Dados;"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   240
         TabIndex        =   45
         Top             =   1200
         Width           =   7215
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Ao configurar os parâmetros de conexão dos servidores, é necessário:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   120
         TabIndex        =   43
         Top             =   600
         Width           =   7335
      End
      Begin VB.Label Label15 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   44
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraDesativacao 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   74
      Top             =   840
      Width           =   7605
      Begin VB.ComboBox CDROM_DESAT 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "Configuracoes.frx":1E5A
         Left            =   240
         List            =   "Configuracoes.frx":1E5C
         Style           =   2  'Dropdown List
         TabIndex        =   77
         Top             =   1650
         Width           =   3285
      End
      Begin VB.ComboBox DISQUETE_DESAT 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "Configuracoes.frx":1E5E
         Left            =   240
         List            =   "Configuracoes.frx":1E60
         Style           =   2  'Dropdown List
         TabIndex        =   76
         Top             =   690
         Width           =   3285
      End
      Begin VB.CommandButton btDesativar 
         BackColor       =   &H00D1E0E2&
         Caption         =   "&Desativar Cópia"
         Height          =   350
         Left            =   720
         Style           =   1  'Graphical
         TabIndex        =   75
         Top             =   2400
         Width           =   2115
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   $"Configuracoes.frx":1E62
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2775
         Left            =   3840
         TabIndex        =   82
         Top             =   120
         Width           =   3615
      End
      Begin VB.Label Label31 
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Height          =   2760
         Left            =   120
         TabIndex        =   80
         Top             =   120
         Width           =   3480
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Localização do Disco de Ativação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   79
         Top             =   360
         Width           =   3270
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Localização do CD de Instalação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   78
         Top             =   1320
         Width           =   3180
      End
      Begin VB.Label Label32 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   81
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraCadastro 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   50
      Top             =   840
      Width           =   7605
      Begin VB.TextBox txDadoscadastro 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2775
         Left            =   3720
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   58
         Top             =   120
         Width           =   3735
      End
      Begin VB.CommandButton btAtivacao 
         BackColor       =   &H00D1E0E2&
         Caption         =   "&Ativar"
         Height          =   350
         Left            =   720
         Style           =   1  'Graphical
         TabIndex        =   57
         Top             =   2400
         Width           =   2115
      End
      Begin VB.ComboBox DISQUETE 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "Configuracoes.frx":1F57
         Left            =   240
         List            =   "Configuracoes.frx":1F59
         Style           =   2  'Dropdown List
         TabIndex        =   56
         Top             =   690
         Width           =   3285
      End
      Begin VB.ComboBox CDROM 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         ItemData        =   "Configuracoes.frx":1F5B
         Left            =   240
         List            =   "Configuracoes.frx":1F5D
         Style           =   2  'Dropdown List
         TabIndex        =   55
         Top             =   1650
         Width           =   3285
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Localização do CD de Instalação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   53
         Top             =   1320
         Width           =   3180
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Localização do Disco de Ativação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   52
         Top             =   360
         Width           =   3270
      End
      Begin VB.Label Label27 
         BackColor       =   &H00E2EBED&
         BorderStyle     =   1  'Fixed Single
         Height          =   2760
         Left            =   120
         TabIndex        =   54
         Top             =   120
         Width           =   3480
      End
      Begin VB.Label Label16 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   51
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Frame fraMensagem01 
      Appearance      =   0  'Flat
      BackColor       =   &H00DEEBEF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   3015
      Left            =   120
      TabIndex        =   39
      Top             =   840
      Width           =   7605
      Begin VB.Image Image2 
         Height          =   1440
         Left            =   240
         Picture         =   "Configuracoes.frx":1F5F
         Top             =   1440
         Width           =   7050
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   $"Configuracoes.frx":763F
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   240
         TabIndex        =   41
         Top             =   240
         Width           =   7215
      End
      Begin VB.Label Label17 
         BackColor       =   &H00E7F2F5&
         BorderStyle     =   1  'Fixed Single
         Height          =   2985
         Left            =   0
         TabIndex        =   40
         Top             =   40
         Width           =   7605
      End
   End
   Begin VB.Image Image1 
      Height          =   615
      Left            =   7200
      Picture         =   "Configuracoes.frx":773E
      Stretch         =   -1  'True
      Top             =   120
      Width           =   600
   End
   Begin VB.Label lbMensagem 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      TabIndex        =   8
      Top             =   120
      Width           =   7215
   End
   Begin VB.Label Label9 
      BackColor       =   &H00D1E0E2&
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   120
      TabIndex        =   3
      Top             =   3960
      Width           =   7620
   End
End
Attribute VB_Name = "frmConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bNaoExecutarFormActivate As Boolean
Public clDadosSuperUsuario As New Collection
Public vOperação As String
Public vConfigurarSistema As Boolean
Private InicioSistema, ServidorConfigurado, SistemaConfigurado As Boolean
Private vPosicao As Integer
Private vGerenciadorServ01 As String
Private vBancoServ01 As String
Private vUsuarioServ01  As String
Private vSenhaServ01 As String
Private vGerenciadorServ02 As String
Private vBancoServ02 As String
Private vUsuarioServ02 As String
Private vSenhaServ02 As String
Private vGerenciadorServ03 As String
Private vBancoServ03 As String
Private vUsuarioServ03 As String
Private vSenhaServ03 As String
Private vGerenciadorServ04 As String
Private vBancoServ04 As String
Private vUsuarioServ04 As String
Private vSenhaServ04 As String
Private vNomeCadastro As String
Private vEnderecoCadastro As String
Private vResponsavelCadastro As String
Private vEnderecoCliente As String
Private vBairroCliente As String
Private vCidadeCliente As String
Private vEstadoCliente As String
Private vFoneCliente As String

Private Sub Form_Activate()
On Error GoTo sksdkjsdkj

    If bNaoExecutarFormActivate Then
        bNaoExecutarFormActivate = False
        Exit Sub
    End If
    
    AtivasForms (1)
    
    SistemaConfigurado = False

    vBancoServ01 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco")
    vBancoServ01 = IIf(Len(Trim(vBancoServ01)) <= 0, "PRINCIPAL", vBancoServ01)
    vUsuarioServ01 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login")
    vSenhaServ01 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha")
    
    vBancoServ02 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Banco")
    vBancoServ02 = IIf(Len(Trim(vBancoServ02)) <= 0, "PRINCIPAL", vBancoServ02)
    vUsuarioServ02 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Login")
    vSenhaServ02 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Senha")
    
    vBancoServ03 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Banco")
    vBancoServ03 = IIf(Len(Trim(vBancoServ03)) <= 0, "PRINCIPAL", vBancoServ03)
    vUsuarioServ03 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Login")
    vSenhaServ03 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Senha")
    
    vBancoServ04 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Banco")
    vBancoServ04 = IIf(Len(Trim(vBancoServ04)) <= 0, "PRINCIPAL", vBancoServ04)
    vUsuarioServ04 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Login")
    vSenhaServ04 = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Senha")
    
Exit Sub
sksdkjsdkj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo sdakjskj

    Set clDadosSuperUsuario = PegarDadosSuperUsuario()
    
    
Exit Sub
sdakjskj:
MsgBox Err.Description
End Sub

Private Sub optMenu_GotFocus(Index As Integer)
On Error GoTo Erro
    
    Select Case Index
        Case 0
            vOperação = "Iniciar"
        Case 1
            vOperação = "Reparar"
        Case 2
            vOperação = "Remover"
        Case 3
            vOperação = "Ativar"
        Case 4
            vOperação = "Desativar"
    End Select

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txProcessando_Change()
On Error GoTo Erro

    txProcessando.SelStart = Len(txProcessando.Text)

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Function setUsuarioPadrao(tsNomeDoServidor As String) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
Dim TestaSenha As String
Dim ContadorErro As String

setUsuarioPadrao = False

'VERIFICA SE A SENHA
TestaSenha = clDadosSuperUsuario("Password")

On Error GoTo ErroConfg
    While conexao.State <> 1
repete:
        conexao.CommandTimeout = 6
        conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;Data Source=" & tsNomeDoServidor, clDadosSuperUsuario("UserId"), TestaSenha
        If conexao.State = 0 Then
            If TestaSenha = clDadosSuperUsuario("Password") Then
                TestaSenha = ""
                GoTo repete:
            ElseIf TestaSenha = "" Then
                TestaSenha = "ROUPANOVA"
                GoTo repete:
            ElseIf TestaSenha = "ROUPANOVA" Then
                MsgBox "O usuário padrão do SQL foi alterado e o sistema não consegue identificalo." & vbCrLf & _
                "Será necessário corrigilo ou reinstalar o Gerenciador do Banco de Dados.", vbCritical, "DinnamuS Automação"
                setUsuarioPadrao = False
                Exit Function
            End If
        End If
    Wend
    
    If TestaSenha <> clDadosSuperUsuario("Password") Then
        conexao.BeginTrans
        cmd.ActiveConnection = conexao.ConnectionString
        cmd.CommandText = "EXEC sp_password NULL, '" & clDadosSuperUsuario("UserId") & "', '" & clDadosSuperUsuario("Password") & "'"
        cmd.Execute
        conexao.CommitTrans
        conexao.Close
    End If
    setUsuarioPadrao = True
    
Exit Function
ErroConfg:
Resume Next
End Function

Public Function LocalizaUsuarioDinnamuS(tsNomeDoServidor As String, tsBanco As String) As Variant
On Error GoTo ErroConfg
   
    Dim vConsulta As Variant
    Dim rsRoler As New ADODB.Recordset
    DoEvents
    If setDataBaseLocal(Trim(tsNomeDoServidor), Trim(tsBanco), False) = False Then
        MsgBox "O Banco de dados do DinnamuS não está registrado no servidor <<" & tsNomeDoServidor & ">>" & vbCrLf & "Acesse teste servidor e realize as configurações do DinnamuS nele.", vbInformation, "Automação DinnamuS"
        LocalizaUsuarioDinnamuS = Array(False, -1, "")
        Exit Function
    End If
    
    vConsulta = ConsultaDados(tsNomeDoServidor, "sp_helprolemember 'Usuario_DinnamuS'", True, tsBanco)
    While vConsulta(0) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            LocalizaUsuarioDinnamuS = Array(False)
            Exit Function
        End If
        vConsulta = ConsultaDados(tsNomeDoServidor, "sp_helprolemember 'Usuario_DinnamuS'", True, tsBanco)
    Wend
    
    If vConsulta(1) < 0 Then
        While ExecutaComandoSQL(tsNomeDoServidor, "EXEC sp_addrole 'Usuario_DinnamuS'", tsBanco) <> True
            If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                setLocalizaUsuarioDinnamuS = Array(False)
                Exit Function
            End If
        Wend
        LocalizaUsuarioDinnamuS = Array(True, vConsulta(1), "")
    ElseIf vConsulta(1) = 0 Then
        LocalizaUsuarioDinnamuS = Array(True, vConsulta(1), "")
    Else
        LocalizaUsuarioDinnamuS = Array(True, vConsulta(1), vConsulta(2))
    End If
    
    
    
Exit Function
ErroConfg:
MsgBox "Erro ao processar as configurações." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
LocalizaUsuarioDinnamuS = Array(False)
Resume Next
End Function

Private Function TestaSenha(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, vBancoRegistrado As String) As Boolean
On Error GoTo ErroConfg
Dim conexao As New ADODB.Connection

    conexao.CommandTimeout = 6
    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;" & IIf(Len(Trim(vBancoRegistrado)) <= 0, "", "Initial Catalog=" & Trim(vBancoRegistrado)) & ";Data Source=" & tsNomeDoServidor, tsLogim, tsSenha
    
    TestaSenha = True
    conexao.Close
    
Exit Function
ErroConfg:
TestaSenha = False
End Function


Private Function setDataBaseLocal(tsNomeDoServidor As String, tsBanco As String, tsBancoLocal As Boolean) As Boolean
On Error GoTo ErroConfg

    Dim vLocal, vLocalBanco, vNomeCPU As String
    Dim vConsulta As Variant

    'VERIFICA SE O BANCO JÁ ESTA REGISTRADO
    vConsulta = ConsultaDados(tsNomeDoServidor, "SELECT * FROM sysdatabases WHERE name = '" & tsBanco & "'", False, "")
    While vConsulta(0) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            setDataBaseLocal = False
            Exit Function
        End If
        vConsulta = ConsultaDados(tsNomeDoServidor, "SELECT * FROM sysdatabases WHERE name = '" & tsBanco & "'", False, "")
    Wend
    
    If tsBancoLocal = False Then
        If vConsulta(1) <= 0 Then
            setDataBaseLocal = False
        Else
            setDataBaseLocal = True
        End If
        Exit Function
    End If
    If vConsulta(1) <= 0 Then
        'LOCALIZA ARQUIVOS DE BANCO DE DADOS
        vExecs1 = Dir(CurDir & "\BDPrincipal\*.MDF")
        vExecs2 = Dir(CurDir & "\BDPrincipal\*.LDF")
        
        If (vExecs1 = Empty Or Len(Trim(vExecs1)) <= 0) Or (vExecs2 = Empty Or Len(Trim(vExecs2)) <= 0) Then
            MsgBox "Não foi possível localizar os arquivo de Banco de Dados na pasta padrão do DinnamuS." & vbCrLf & "Informe a localização dos arquivos.", vbInformation, "Automação DinnamuS"
            Dim cOpcao As String
            cOpcao = InputBox("Informe o tipo de configuração a realizar:" & vbCrLf & "( 1 ) - Atachar Banco " & vbCrLf & "( 2 ) - Restaurar Banco" & vbCrLf & "( 3 ) - Banco Inicial Filial", "Configuração do Sistema")
            If cOpcao = "1" Then
                vLocal = cGetOpenFileName(Me)
                vExecs1 = Dir(vLocal & "\*.MDF")
                vExecs2 = Dir(vLocal & "\*.LDF")
                If (vExecs1 = Empty Or Len(Trim(vExecs1)) <= 0) Or (vExecs2 = Empty Or Len(Trim(vExecs2)) <= 0) Then
                    MsgBox "Não foi possível localizar os arquivo de Banco de Dados na pasta indicada.", vbCritical, "Automação DinnamuS"
                    setDataBaseLocal = False
                    Exit Function
                Else
                    vLocalBanco = "'" & vLocal & "\" & vExecs1 & "', " & "'" & vLocal & "\" & vExecs2 & "'"
                End If
            ElseIf cOpcao = "2" Then
            ElseIf cOpcao = "3" Then
                    Dim cNomeArquivoFilial As String
                    Dim cPastaAtual As String
                    cPastaAtual = CurDir
                    cNomeArquivoFilial = fGetOpenFileName("All Files (*.DAT)" & Chr(0), Me, "DinnamuS - Localização do Arquivo Filial", CurDir, "*.DAT")
                    ChDir cPastaAtual
                    ChDrive cPastaAtual
                    bNaoExecutarFormActivate = True
                    If MultiFilial_RestaurarBanco(cNomeArquivoFilial, tsNomeDoServidor, clDadosSuperUsuario("UserId"), clDadosSuperUsuario("Password")) Then
                       MsgBox "Base Filial Restaurada com sucesso", vbExclamation
                       setDataBaseLocal = True
                       Exit Function
                    Else
                       MsgBox "Não foi possível iniciar a base filial", vbExclamation
                    End If
                    
            Else
                MsgBox "Não foi possível localizar os arquivo de Banco de Dados na pasta indicada.", vbCritical, "Automação DinnamuS"
                Exit Function
            End If
        Else
            If vExecs1 <> Empty Or Len(Trim(vExecs1)) > 0 Then
                vLocalBanco = "'" & CurDir & "\BDPrincipal\" & vExecs1 & "', "
            Else
                MsgBox "Não foi possível localizar o arquivo de Banco de Dados na pasta do DinnamuS.", vbCritical, "Automação DinnamuS"
                setDataBaseLocal = False
                Exit Function
            End If
            If vExecs2 <> Empty Or Len(Trim(vExecs2)) > 0 Then
                vLocalBanco = vLocalBanco & "'" & CurDir & "\BDPrincipal\" & vExecs2 & "'"
            Else
                MsgBox "Não foi possível localizar o arquivo de Banco de Dados na pasta do DinnamuS.", vbCritical, "Automação DinnamuS"
                setDataBaseLocal = False
                Exit Function
            End If
        End If
        While ExecutaComandoSQL(tsNomeDoServidor, "sp_attach_db '" & tsBanco & "', " & vLocalBanco, "") <> True
            If MsgBox("Não foi possível executar comando com o servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                setDataBaseLocal = False
                Exit Function
            End If
        Wend
    End If
    setDataBaseLocal = True

Exit Function
ErroConfg:
MsgBox "Erro ao processar as configurações." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
setDataBase = False
End Function

Private Function setServidores() As Boolean
On Error GoTo ErroConfg

    Dim vLocalBanco As String
    Dim vRetorno As Variant
    
    txProcessando = ""
    vLocalBanco = Trim(cGetComputerName)
    vLocalBanco = Left(vLocalBanco, Len(vLocalBanco) - 1)
    
    txProcessando3 = txProcessando3 & "Iniciando Processo ........................................" & vbCrLf
    
    DoEvents
    
    'CRIA REGISTROS
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG"
    txProcessando3 = txProcessando3 & "- Criando registros ........................................" & vbCrLf & vbCrLf
    txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    txProcessando3 = txProcessando3 & "- Registrando Cliente" & vbCrLf
    'REGISTRAS DADOS DO CLIENTE
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "NomeCli", Trim(vNomeCadastro)
    txProcessando3 = txProcessando3 & "- Registrando Endereço" & vbCrLf
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Endereco", Trim(vEnderecoCadastro)
    txProcessando3 = txProcessando3 & "- Registrando Responsável" & vbCrLf & vbCrLf
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Responsavel", Trim(vResponsavelCadastro)
    txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    
    txProcessando3 = txProcessando3 & "Verificando o Servidor principal............................." & vbCrLf & vbCrLf
    'VERIFICA E ATUALIZA O USUARIO "SA"
    txProcessando3 = txProcessando3 & "- Testando o Usuário Padrão" & vbCrLf
    While setUsuarioPadrao(Trim(txServerAtivo01.Text)) <> True
        If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo01.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
            MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
            LimparRegistros
            End
        End If
        txProcessando.Text = ""
    Wend
    txProcessando3 = txProcessando3 & "- Usuário Padrão................ OK" & vbCrLf & vbCrLf
    
    txProcessando3 = txProcessando3 & "- Verificando o Banco de dados do DinnamuS" & vbCrLf
    
    'VERIFICA SE O BANCO ESTA RODANDO LOCALMENTE, PARA TESTA-LO
    If Trim(txServerAtivo01.Text) = vLocalBanco Then
        txProcessando3 = txProcessando3 & "- Serviço identificado como local " & vbCrLf
        txProcessando3 = txProcessando3 & "- Iniciando teste do serviço " & vbCrLf & vbCrLf
        While setDataBaseLocal(Trim(txServerAtivo01.Text), Trim(vBancoServ01), True) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo01.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            txProcessando.Text = ""
        Wend
        txProcessando3 = txProcessando3 & "- Serviço Local................. OK" & vbCrLf & vbCrLf
    End If
    txProcessando3 = txProcessando3 & "- Banco de Dados................ OK" & vbCrLf & vbCrLf
    
    txProcessando3 = txProcessando3 & "- Servidor Principal............ OK" & vbCrLf & vbCrLf
    
    'VERIFICA SE JÁ EXISTE O USUÁRIO DO SQL PARA ACESSAR O DINNAMUS
    txProcessando3 = txProcessando3 & "- Iniciando a localização do Usuário do DinnamuS" & vbCrLf
    vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo01.Text), Trim(vBancoServ01))
    While vRetorno(0) <> True
        If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo01.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
            MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
            LimparRegistros
            End
        End If
        vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo01.Text), Trim(vBancoServ01))
        txProcessando.Text = ""
    Wend
    If vRetorno(1) <= 0 Then
        txProcessando3 = txProcessando3 & "- Usuário do DinnamuS não Localizado" & vbCrLf & vbCrLf
    Else
        txProcessando3 = txProcessando3 & "- Usuário do DinnamuS........... OK" & vbCrLf & vbCrLf
    End If
    
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1", IIf(Len(Trim(txServerAtivo01.Text)) <= 0, " ", Trim(txServerAtivo01.Text))
    
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo", IIf(Len(Trim(txServerAtivo01.Text)) <= 0, " ", Trim(txServerAtivo01.Text))
    
    txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    
    If Len(Trim(txServerAtivo02.Text)) > 0 Then
        txProcessando3 = txProcessando3 & "Verificando o Servidor secundário 01........................." & vbCrLf & vbCrLf
        'VERIFICA E ATUALIZA O USUARIO "SA"
        txProcessando3 = txProcessando3 & "- Testando o Usuário Padrão" & vbCrLf
        While setUsuarioPadrao(Trim(txServerAtivo02.Text)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo02.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            txProcessando.Text = ""
        Wend
        txProcessando3 = txProcessando3 & "- Usuário Padrão................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Verificando o Banco de dados do DinnamuS" & vbCrLf
        
        'VERIFICA SE O BANCO ESTA RODANDO LOCALMENTE, PARA TESTA-LO
        If Trim(txServerAtivo02.Text) = vLocalBanco Then
            txProcessando3 = txProcessando3 & "- Serviço identificado como local " & vbCrLf
            txProcessando3 = txProcessando3 & "- Iniciando teste do serviço " & vbCrLf & vbCrLf
            While setDataBaseLocal(Trim(txServerAtivo02.Text), Trim(vBancoServ02), True) <> True
                If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo02.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                    MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                    LimparRegistros
                    End
                End If
                txProcessando.Text = ""
            Wend
            txProcessando3 = txProcessando3 & "- Serviço Local................. OK" & vbCrLf & vbCrLf
        End If
        txProcessando3 = txProcessando3 & "- Banco de Dados................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Servidor Principal............ OK" & vbCrLf & vbCrLf
        
        'VERIFICA SE JÁ EXISTE O USUÁRIO DO SQL PARA ACESSAR O DINNAMUS
        txProcessando3 = txProcessando3 & "- Iniciando a localização do Usuário do DinnamuS" & vbCrLf
        vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo02.Text), Trim(vBancoServ02))
        While vRetorno(0) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo02.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo02.Text), Trim(vBancoServ02))
            txProcessando.Text = ""
        Wend
        If vRetorno(1) <= 0 Then
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS não Localizado" & vbCrLf & vbCrLf
        Else
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS........... OK" & vbCrLf & vbCrLf
        End If
        
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv2", IIf(Len(Trim(txServerAtivo02.Text)) <= 0, " ", Trim(txServerAtivo02.Text))
        
        txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------"
    Else
        DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2"
        DeleteValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv2"
    End If
    
    
    If Len(Trim(txServerAtivo03.Text)) > 0 Then
        txProcessando3 = txProcessando3 & "Verificando o Servidor secundário 03........................." & vbCrLf & vbCrLf
        'VERIFICA E ATUALIZA O USUARIO "SA"
        txProcessando3 = txProcessando3 & "- Testando o Usuário Padrão" & vbCrLf
        While setUsuarioPadrao(Trim(txServerAtivo03.Text)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo03.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            txProcessando.Text = ""
        Wend
        txProcessando3 = txProcessando3 & "- Usuário Padrão................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Verificando o Banco de dados do DinnamuS" & vbCrLf
        
        'VERIFICA SE O BANCO ESTA RODANDO LOCALMENTE, PARA TESTA-LO
        If Trim(txServerAtivo03.Text) = vLocalBanco Then
            txProcessando3 = txProcessando3 & "- Serviço identificado como local " & vbCrLf
            txProcessando3 = txProcessando3 & "- Iniciando teste do serviço " & vbCrLf & vbCrLf
            While setDataBaseLocal(Trim(txServerAtivo03.Text), Trim(vBancoServ03), True) <> True
                If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo03.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                    MsgBox "Não foi possível concluir a configuracão do DinnamuS", vbCritical, "Automação DinnamuS"
                    LimparRegistros
                    End
                End If
                txProcessando.Text = ""
            Wend
            txProcessando3 = txProcessando3 & "- Serviço Local................. OK" & vbCrLf & vbCrLf
        End If
        txProcessando3 = txProcessando3 & "- Banco de Dados................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Servidor Principal............ OK" & vbCrLf & vbCrLf
        
        'VERIFICA SE JÁ EXISTE O USUÁRIO DO SQL PARA ACESSAR O DINNAMUS
        txProcessando3 = txProcessando3 & "- Iniciando a localização do Usuário do DinnamuS" & vbCrLf
        vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo03.Text), Trim(vBancoServ03))
        While vRetorno(0) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo03.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo03.Text), Trim(vBancoServ03))
            txProcessando.Text = ""
        Wend
        If vRetorno(1) <= 0 Then
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS não Localizado" & vbCrLf & vbCrLf
        Else
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS........... OK" & vbCrLf & vbCrLf
        End If
        
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3", IIf(Len(Trim(txServerAtivo03.Text)) <= 0, " ", Trim(txServerAtivo03.Text))
        
        txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------"
    Else
        DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3"
        DeleteValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3"
    End If

    
    If Len(Trim(txServerAtivo04.Text)) > 0 Then
        txProcessando3 = txProcessando3 & "Verificando o Servidor secundário 03........................." & vbCrLf & vbCrLf
        'VERIFICA E ATUALIZA O USUARIO "SA"
        txProcessando3 = txProcessando3 & "- Testando o Usuário Padrão" & vbCrLf
        While setUsuarioPadrao(Trim(txServerAtivo04.Text)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo04.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            txProcessando.Text = ""
        Wend
        txProcessando3 = txProcessando3 & "- Usuário Padrão................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Verificando o Banco de dados do DinnamuS" & vbCrLf
        
        'VERIFICA SE O BANCO ESTA RODANDO LOCALMENTE, PARA TESTA-LO
        If Trim(txServerAtivo04.Text) = vLocalBanco Then
            txProcessando3 = txProcessando3 & "- Serviço identificado como local " & vbCrLf
            txProcessando3 = txProcessando3 & "- Iniciando teste do serviço " & vbCrLf & vbCrLf
            While setDataBaseLocal(Trim(txServerAtivo04.Text), Trim(vBancoServ04), True) <> True
                If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo043.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                    MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                    LimparRegistros
                    End
                End If
                txProcessando.Text = ""
            Wend
            txProcessando3 = txProcessando3 & "- Serviço Local................. OK" & vbCrLf & vbCrLf
        End If
        txProcessando3 = txProcessando3 & "- Banco de Dados................ OK" & vbCrLf & vbCrLf
        
        txProcessando3 = txProcessando3 & "- Servidor Principal............ OK" & vbCrLf & vbCrLf
        
        'VERIFICA SE JÁ EXISTE O USUÁRIO DO SQL PARA ACESSAR O DINNAMUS
        txProcessando3 = txProcessando3 & "- Iniciando a localização do Usuário do DinnamuS" & vbCrLf
        vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo04.Text), Trim(vBancoServ04))
        While vRetorno(0) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo04.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
            vRetorno = LocalizaUsuarioDinnamuS(Trim(txServerAtivo04.Text), Trim(vBancoServ04))
            txProcessando.Text = ""
        Wend
        If vRetorno(1) <= 0 Then
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS não Localizado" & vbCrLf & vbCrLf
        Else
            txProcessando3 = txProcessando3 & "- Usuário do DinnamuS........... OK" & vbCrLf & vbCrLf
        End If
        
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3", IIf(Len(Trim(txServerAtivo04.Text)) <= 0, " ", Trim(txServerAtivo04.Text))
        
        txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------"
    Else
        DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4"
        DeleteValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv4"
    End If

    txProcessando3 = txProcessando3 & vbCrLf & vbCrLf & "------------------------------------------------------------------------------" & vbCrLf
    txProcessando3 = txProcessando3 & "     PROCESSO DE CONFIGURAÇÃO DE SERVIDORES CONCLUÍDO" & vbCrLf
    txProcessando3 = txProcessando3 & "------------------------------------------------------------------------------" & vbCrLf

    setServidores = True


Exit Function
ErroConfg:
MsgBox "Erro ao processar as configurações." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
txProcessando3 = txProcessando3 & vbCrLf & "ERRO ........................................"
setServidores = False
End Function


Private Function setConfigurações() As Boolean
On Error GoTo ErroConfg

    txProcessando = ""

    txProcessando = txProcessando & "Iniciando Processo ........................................" & vbCrLf & vbCrLf
    
    DoEvents
    txProcessando = txProcessando & "Testando Usuário do Servidor 01.............................." & vbCrLf
    
    While RegistraServidor(Trim(txServerAtivo01.Text), Trim(vUsuarioServ01), Trim(vSenhaServ01), Trim(vBancoServ01)) <> True
        If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo01.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
            MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
            LimparRegistros
            End
        End If
        txProcessando.Text = ""
    Wend
    
    CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1"
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login", Trim(vUsuarioServ01)
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha", Trim(vSenhaServ01)
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco", Trim(vBancoServ01)
    txProcessando = txProcessando & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    
    If Len(Trim(txServerAtivo02.Text)) > 0 Then
        txProcessando = txProcessando & "Testando Servidor 02 ........................................" & vbCrLf
        While RegistraServidor(Trim(txServerAtivo02.Text), Trim(vUsuarioServ02), Trim(vSenhaServ02), Trim(vBancoServ02)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo02.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
        Wend
        CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2"
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Login", Trim(vUsuarioServ02)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Senha", Trim(vSenhaServ02)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2", "Banco", Trim(vBancoServ02)
        txProcessando = txProcessando & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    End If
        
    If Len(Trim(txServerAtivo03.Text)) > 0 Then
        txProcessando = txProcessando & "Testando Servidor 03 ........................................" & vbCrLf
        While RegistraServidor(Trim(txServerAtivo03.Text), Trim(vUsuarioServ03), Trim(vSenhaServ03), Trim(vBancoServ03)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo03.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
        Wend
        CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3"
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Login", Trim(vUsuarioServ03)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Senha", Trim(vSenhaServ03)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3", "Banco", Trim(vBancoServ03)
        txProcessando = txProcessando & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    End If
    
    If Len(Trim(txServerAtivo04.Text)) > 0 Then
        txProcessando = txProcessando & "Testando Servidor 04 ........................................" & vbCrLf
        While RegistraServidor(Trim(txServerAtivo04.Text), Trim(vUsuarioServ04), Trim(vSenhaServ04), Trim(vBancoServ04)) <> True
            If MsgBox("Não foi possível realizar a configuração do servidor <<" & txServerAtivo04.Text & ">>" & vbCrLf & "Você deseja tentar novamente?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbNo Then
                MsgBox "Não foi possível concluir a configuraão do DinnamuS", vbCritical, "Automação DinnamuS"
                LimparRegistros
                End
            End If
        Wend
        CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4"
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Login", Trim(vUsuarioServ04)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Senha", Trim(vSenhaServ04)
        SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4", "Banco", Trim(vBancoServ04)
        txProcessando = txProcessando & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    End If

    txProcessando = txProcessando & vbCrLf & vbCrLf & "------------------------------------------------------------------------------" & vbCrLf
    txProcessando = txProcessando & "  PROCESSO DE CONFIGURAÇÃO DE USUÁRIOS CONCLUÍDO" & vbCrLf
    txProcessando = txProcessando & "------------------------------------------------------------------------------" & vbCrLf

    btAvancar.Enabled = True
    setConfigurações = True

Exit Function
ErroConfg:
MsgBox "Erro ao processar as configurações." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
txProcessando = txProcessando & vbCrLf & "ERRO ........................................"
setConfigurações = False
End Function

Private Sub LimparRegistros()
On Error GoTo ErroConfg

    DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG"
    DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1"
    DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV2"
    DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV3"
    DeleteRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV4"

Exit Sub
ErroConfg:
MsgBox "Erro ao limpar os registroz." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
End Sub

Public Function RegistraServidor(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, tsBanco As String) As Boolean
On Error GoTo ErroConect

    Dim vLocal, vLocalBanco, vNomeCPU As String
    Dim vConsulta As Variant
    
    'VERIFICA SE O USUÁRIO DO SERVIDOR ESTA REGISTRADO NO SQL
    txProcessando = txProcessando & "- Localizando usuários do banco de Dados....................." & vbCrLf
    vConsulta = ConsultaDados(tsNomeDoServidor, "SELECT * FROM sysxlogins WHERE name = '" & tsLogim & "'", False, "")
    While vConsulta(0) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    If vConsulta(1) <= 0 Then
        txProcessando = txProcessando & "- Usuário não localizado.................................." & vbCrLf
        txProcessando = txProcessando & "- Cadastrando Usuário....................................." & vbCrLf
        'ADCIONA USUÁRIO NO SQL
        While ExecutaComandoSQL(tsNomeDoServidor, "sp_addlogin '" & tsLogim & "', '" & tsSenha & "', '" & tsBanco & "'", "") <> True
            If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                RegistraServidor = False
                Exit Function
            End If
        Wend
    Else
        txProcessando = txProcessando & "- Usuário localizado....................................." & vbCrLf
    End If
    txProcessando = txProcessando & "- Criando acessos ao ussuário............................" & vbCrLf
    
    'VERIFICA SE O USUÁRIO DO SERVIDOR ESTA REGISTRADO NO PRINCIPAL
    vConsulta = ConsultaDados(tsNomeDoServidor, "SELECT * FROM sysusers WHERE name = '" & tsLogim & "'", False, tsBanco)
    While vConsulta(0) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    If vConsulta(1) <= 0 Then
        'REGISTRA O USUÁRIO
        While ExecutaComandoSQL(tsNomeDoServidor, "sp_grantdbaccess '" & tsLogim & "'", tsBanco) <> True
            If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                RegistraServidor = False
                Exit Function
            End If
        Wend
    End If
    txProcessando = txProcessando & "- Criando permissões do usuário..........................." & vbCrLf
    'ADCIONAS OS ACESSO DO USUÁRIO
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addrolemember  'Usuario_DinnamuS', '" & tsLogim & "'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addrolemember  'db_owner', '" & tsLogim & "'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addrolemember  'db_datareader', '" & tsLogim & "'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addrolemember  'db_datawriter', '" & tsLogim & "'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addrolemember  'db_backupoperator', '" & tsLogim & "'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addsrvrolemember '" & tsLogim & "', 'sysadmin'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    While ExecutaComandoSQL(tsNomeDoServidor, "sp_addsrvrolemember '" & tsLogim & "', 'diskadmin'", tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    While ExecutaComandoSQL(tsNomeDoServidor, "GRANT  EXECUTE  ON SP_AtualizaPreco TO " & tsLogim, tsBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            RegistraServidor = False
            Exit Function
        End If
    Wend
    
    
    RegistraServidor = True

Exit Function
ErroConect:
MsgBox "Não foi possivel estabelecer conexão." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
RegistraServidor = False
End Function

Public Sub Liga_Base(vMomeServidor As String, vCaminho As String)
Dim VRet
Dim vVersaoWin As String
On Error GoTo skdjskdj
    
    vVersaoWin = APIs.VerificarSistemaOperacional

    If Len(vMomeComputador) = 0 Then
       MsgBox "Informe o nome do computador", vbInformation
    End If
    If Len(vCaminho) = 0 Then
       MsgBox "Informe o caminho para o banco de dados", vbInformation
    End If
    
    Dim conexao As New ADODB.Connection
    Dim COMANDO As New ADODB.Command
    
    If vVersaoWin = "Windows 32s" Then
        conexao.Open "Provider=SQLOLEDB.1;Integrated Security=SSPI; Data Source=" & vMomeServidor, clDadosSuperUsuario("UserID")
    ElseIf vVersaoWin = "Windows 95/98" Then
        conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=False; Data Source=" & vMomeServidor, clDadosSuperUsuario("UserID")
    ElseIf vVersaoWin = "Windows 2000/XP" Then
        conexao.Open "Provider=SQLOLEDB.1;Integrated Security=SSPI; Data Source=" & vMomeServidor, clDadosSuperUsuario("UserID")
    End If
    
    conexao.BeginTrans
    COMANDO.ActiveConnection = conexao
    COMANDO.CommandText = " sp_password null,'" & clDadosSuperUsuario("UserID") & "','" & clDadosSuperUsuario("Password") & "'"
    COMANDO.Execute
    COMANDO.CommandText = "sp_attach_db 'PRINCIPAL', '" & vCaminho & "\Principal_Data.MDF', '" & vCaminho & "\Principal_Log.LDF'"
    COMANDO.Execute
    conexao.CommitTrans
    conexao.Close
    
    MsgBox "Banco de Dados Conectado Corretamente. Obrigado", vbExclamation, "Instalação DinnamuS"

Exit Sub
skdjskdj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
End Sub

Private Function ExecutaComandoSQL(tsNomeDoServidor As String, vComandoSQL As String, vBancoRegistrado As String) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command

On Error GoTo Erro

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=True;" & IIf(Len(Trim(vBancoRegistrado)) <= 0, "", "Initial Catalog=" & Trim(vBancoRegistrado)) & "; Data Source=" & tsNomeDoServidor, clDadosSuperUsuario("UserID"), clDadosSuperUsuario("Password") '"ROUPANOVA"

    conexao.BeginTrans
    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = vComandoSQL
    cmd.Execute
    conexao.CommitTrans
    conexao.Close
    ExecutaComandoSQL = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
ExecutaComandoSQL = False
End Function

Private Function ConsultaDados(tsNomeDoServidor As String, vComandoSQL As String, vRetornaRS As Boolean, vBancoRegistrado As String) As Variant
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
 

On Error GoTo Erro
    
    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;" & IIf(Len(Trim(vBancoRegistrado)) <= 0, "", "Initial Catalog=" & Trim(vBancoRegistrado)) & "; Data Source=" & tsNomeDoServidor, clDadosSuperUsuario("UserID"), clDadosSuperUsuario("Password")      '"ROUPANOVA"
    conexao.BeginTrans
    
    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = vComandoSQL
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        ConsultaDados = Array(True, rs.RecordCount, IIf(vRetornaRS, rs.Fields(1).Value, ""))
    Else
        ConsultaDados = Array(True, rs.RecordCount, "")
    End If
    If rs.State = 1 Then
        rs.Close
    End If
    conexao.CommitTrans
    conexao.Close
    Exit Function

ResultadoVazio:
    ConsultaDados = Array(True, -1)

Exit Function
Erro:
If Err.Description <> "'Usuario_DinnamuS' is not a role." And Err.Description <> "'Usuario_DinnamuS' não é uma função." Then
    MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Else
    GoTo ResultadoVazio
End If
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
ConsultaDados = Array(False)
End Function

Private Function ConsultaDadosServidor(tsNomeDoServidor As String, tsNomeDoBanco As String, tsLogin As String, tsSenha As String, vComandoSQL As String) As Variant
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
On Error GoTo Erro
    
    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=True;Initial Catalog=" & tsNomeDoBanco & ";Data Source=" & tsNomeDoServidor, tsLogin, tsSenha
    conexao.BeginTrans
    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = vComandoSQL
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    ConsultaDadosServidor = Array(True, rs.RecordCount)
    rs.Close
    conexao.CommitTrans
    conexao.Close

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
ConsultaDadosServidor = Array(False)
End Function

Private Function InsereRegistrosServidor(tsNomeDoServidor As String, tsNomeDoBanco As String, tsLogin As String, tsSenha As String, vComandoSQL As String) As Boolean
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
On Error GoTo Erro

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=True;Initial Catalog=" & tsNomeDoBanco & ";Data Source=" & tsNomeDoServidor, tsLogin, tsSenha
    conexao.BeginTrans

    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = vComandoSQL
    cmd.Execute
    conexao.CommitTrans
    conexao.Close
    InsereRegistrosServidor = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
InsereDadosServidor = False
End Function

Private Function CopiaDadosServidor(tabela As String, tsNomeDoServidor As String, tsNomeDoBanco, tsLogin As String, tsSenha As String, vComandoSQL As String) As Boolean
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
Dim cmd2 As New ADODB.Command
Dim vCodigoLoja, i As Integer
Dim strSQLComando As String
    
On Error GoTo Erro

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=True;Initial Catalog=" & tsNomeDoBanco & ";Data Source=" & tsNomeDoServidor, tsLogin, tsSenha
    conexao.BeginTrans
    cmd.ActiveConnection = conexao.ConnectionString
    cmd2.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = "SELECT  TOP 1 * FROM Lojas WHERE (atual = 'S') ORDER BY codigo"
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        vCodigoLoja = rs!codigo
        rs.Close
        cmd.CommandText = "SELECT * FROM " & tabela & " WHERE (loja = 0)"
        rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            While Not rs.EOF
                strSQLComando = "INSERT " & tabela & " VALUES ("
                For i = 0 To rs.Fields.Count - 1
                    If IsNull(rs.Fields(i).Value) = True Then
                        strSQLComando = strSQLComando & IIf(Right(strSQLComando, 1) <> "(" And Right(strSQLComando, 1) <> ",", ",", "") & " null "
                    Else
                        If IsDate(rs.Fields(i).Value) = True Or IsNumeric(rs.Fields(i).Value) = False Then
                            strSQLComando = strSQLComando & IIf(Right(strSQLComando, 1) <> "(" And Right(strSQLComando, 1) <> ",", ",", "") & "'" & rs.Fields(i).Value & "'"
                        Else
                            If UCase(Trim(rs.Fields(i).Name)) = "LOJA" Then
                                strSQLComando = strSQLComando & IIf(Right(strSQLComando, 1) <> "(" And Right(strSQLComando, 1) <> ",", ",", "") & vCodigoLoja
                            ElseIf Trim(rs.Fields(i).Attributes) <> 32784 Then
                                strSQLComando = strSQLComando & IIf(Right(strSQLComando, 1) <> "(" And Right(strSQLComando, 1) <> ",", ",", "") & rs.Fields(i).Value
                            End If
                        End If
                    End If
                Next
                strSQLComando = strSQLComando & ")"
                cmd2.CommandText = strSQLComando
                DoEvents
                cmd2.Execute
                rs.MoveNext
            Wend
        Else
            CopiaDadosServidor = False
        End If
    Else
        CopiaDadosServidor = False
    End If
    
    If rs.State = 1 Then
        rs.Close
    End If
    If conexao.State = 1 Then
        conexao.CommitTrans
        conexao.Close
    End If

    CopiaDadosServidor = True

Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
CopiaDadosServidor = False
End Function

Private Function CriaAcessoDinnamuS(parCodigoUsuario As Integer, parCodigoLoja As Integer, tsNomeDoServidor As String, tsNomeDoBanco As String, tsLogin As String, tsSenha As String) As Boolean
Dim rs As New ADODB.Recordset
Dim conexao As New ADODB.Connection
Dim cmd As New ADODB.Command
Dim cmd2 As New ADODB.Command
Dim vCodigoLoja, i As Integer
Dim strSQLComando As String
    
On Error GoTo Erro

    If parCodigoUsuario <= 0 Or parCodigoLoja <= 0 Then
        CriaAcessoDinnamuS = False
        Exit Function
    End If

    While ExecutaComandoSQL(tsNomeDoServidor, "DELETE FROM AcessoUsuario WHERE codusuario=" & parCodigoUsuario, tsNomeDoBanco) <> True
        If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            CriaAcessoDinnamuS = False
            Exit Function
        End If
    Wend

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=True;Initial Catalog=" & tsNomeDoBanco & ";Data Source=" & tsNomeDoServidor, tsLogin, tsSenha
    conexao.BeginTrans
    cmd.ActiveConnection = conexao.ConnectionString
    cmd2.ActiveConnection = conexao.ConnectionString
    If rs.State = 1 Then
        rs.Close
    End If
    
    cmd.CommandText = "SELECT * FROM ModulosDisponiveis"
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        While Not rs.EOF
            strSQLComando = "INSERT AcessoUsuario (codusuario, descricao, nivel, acesso, nomeopcao) " & _
                            "VALUES (" & parCodigoUsuario
            For i = 1 To rs.Fields.Count - 1
                If UCase(Trim(rs.Fields(i).Name)) = "DESCRICAO" Then
                    strSQLComando = strSQLComando & ",'" & Trim(rs.Fields(i).Value) & "'"
                ElseIf UCase(Trim(rs.Fields(i).Name)) = "NIVEL" Then
                    strSQLComando = strSQLComando & ",'" & parCodigoLoja & "." & Trim(rs.Fields(i).Value) & "'"
                    strSQLComando = strSQLComando & "," & "'S'"
                ElseIf UCase(Trim(rs.Fields(i).Name)) = "OPCAOMENU" Then
                    strSQLComando = strSQLComando & ",'" & Trim(rs.Fields(i).Value) & "'"
                End If
            Next
            strSQLComando = strSQLComando & ")"
            cmd2.CommandText = strSQLComando
            DoEvents
            cmd2.Execute
            rs.MoveNext
        Wend
        CriaAcessoDinnamuS = True
    Else
        CriaAcessoDinnamuS = False
    End If
    
    If rs.State = 1 Then
        rs.Close
    End If
    If conexao.State = 1 Then
        conexao.CommitTrans
        conexao.Close
    End If


Exit Function
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
If conexao.State = 1 Then
    conexao.RollbackTrans
    conexao.Close
End If
CriaAcessoDinnamuS = False
End Function

Private Sub EscolheServidor(tela As Integer)
On Error GoTo Erro

    txServerAtivo01.Enabled = IIf(tela = 1, True, False)
    txServerAtivo01.BackColor = IIf(tela = 1, &HFFFFFF, &HE0E0E0)
    btTrocar(0).Caption = IIf(tela = 1, "Grava", "Trocar")
    txServerAtivo02.Enabled = IIf(tela = 2, True, False)
    txServerAtivo02.BackColor = IIf(tela = 2, &HFFFFFF, &HE0E0E0)
    btTrocar(1).Caption = IIf(tela = 2, "Grava", "Trocar")
    txServerAtivo03.Enabled = IIf(tela = 3, True, False)
    txServerAtivo03.BackColor = IIf(tela = 3, &HFFFFFF, &HE0E0E0)
    btTrocar(2).Caption = IIf(tela = 3, "Grava", "Trocar")
    txServerAtivo04.Enabled = IIf(tela = 4, True, False)
    txServerAtivo04.BackColor = IIf(tela = 4, &HFFFFFF, &HE0E0E0)
    btTrocar(3).Caption = IIf(tela = 4, "Grava", "Trocar")

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Function BuscaServidor() As Variant
On Error GoTo sksdkjsdkj
    
    Dim RetornoBusca As String
    Dim oApplication As SQLDMO.Application
    DoEvents
    Set oApplication = New SQLDMO.Application
    If oApplication Is Nothing Then Exit Function
    
    Dim i, ii As Integer
    
    DoEvents
    ii = oApplication.ListAvailableSQLServers.Count
    For i = 1 To ii
        DoEvents
        RetornoBusca = RetornoBusca & IIf(Len(Trim(RetornoBusca)) <= 0, "", "/") & oApplication.ListAvailableSQLServers.Item(i)
    Next
    
    Set oApplication = Nothing
    
    BuscaServidor = Array(True, RetornoBusca)

Exit Function
sksdkjsdkj:
MsgBox "Erro ao buscar servidores disponíveis." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
BuscaServidor = Array(False)
End Function

Private Sub AtivasForms(tela As Integer)
On Error GoTo Erro
    btAvancar.Caption = "&Avançar >>"
    If tela = 2 Then
       tela = 3
    End If
    Select Case tela
        Case 1
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btVoltar.Enabled = False
            fraInicial.Visible = True
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            Ativa_fraInicial
        Case 2
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btAvancar.Enabled = False
            'Ativa_fraCadastro
            btVoltar.Enabled = True
            fraInicial.Visible = False
            fraCadastro.Visible = True
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
        Case 3
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btVoltar.Enabled = True
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = True
            fraServidor.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando2.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
        Case 4
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btVoltar.Enabled = True
            Ativa_fraServidor
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = True
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraProcessando2.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            txServidor.SetFocus
            txServidor.SelStart = 0
            txServidor.SelLength = Len(txServidor)
        Case 5
            btVoltar.Enabled = True
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraProcessando2.Visible = True
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            If ServidorConfigurado = False Then
                If setServidores = False Then
                    If MsgBox("Você deseja encerrar o processo de configuração dos Servidores do sistema DinnamuS?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbYes Then
                        End
                    Else
                        btAvancar.Enabled = True
                        btAvancar.Caption = "&Executar"
                        btAvancar.SetFocus
                    End If
                Else
                    ServidorConfigurado = True
                End If
            End If
        Case 6
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btVoltar.Enabled = True
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = True
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
        Case 7
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btVoltar.Enabled = True
            Ativa_fraConect
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = True
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            If txNomeUsuario.Enabled = True Then txNomeUsuario.SetFocus Else txSenhausuario.SetFocus
        Case 8
            btVoltar.Enabled = True
            btConcluir.Caption = "&Cancelar"
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = True
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            If SistemaConfigurado = False Then
                If setConfigurações = False Then
                    If MsgBox("Você deseja encerrar o processo de configuração do sistema DinnamuS?", vbYesNo + vbQuestion, "Automação DinnamuS") = vbYes Then
                        End
                    Else
                        btAvancar.Enabled = True
                        btAvancar.Caption = "&Processar"
                        btAvancar.SetFocus
                    End If
                Else
                    SistemaConfigurado = True
                End If
            End If
        Case 9
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            txUsuarioDin.Enabled = False
            txSenhaDin.Enabled = False
            txSenha2Din.Enabled = False
            btVoltar.Enabled = False
            btAvancar.Enabled = False
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = True
            fraDesativacao.Visible = False
            Dim vStrNome As String
            vStrNome = Trim(CStr(cGetComputerName))
            vStrNome = Left(vStrNome, Len(vStrNome) - 1)
            If txServerAtivo01.Text = vStrNome Then Ativa_ConfigDinnamuS txServerAtivo01.Text, vUsuarioServ01, vSenhaServ01, vBancoServ01
            If txServerAtivo02.Text = vStrNome Then Ativa_ConfigDinnamuS txServerAtivo02.Text, vUsuarioServ02, vSenhaServ02, vBancoServ02
            If txServerAtivo03.Text = vStrNome Then Ativa_ConfigDinnamuS txServerAtivo03.Text, vUsuarioServ03, vSenhaServ03, vBancoServ03
            If txServerAtivo04.Text = vStrNome Then Ativa_ConfigDinnamuS txServerAtivo04.Text, vUsuarioServ04, vSenhaServ04, vBancoServ04
            btVoltar.Enabled = True
            btAvancar.Enabled = True
            If txUsuarioDin.Enabled = True Then
                btAvancar.Caption = "&Executar"
            End If
        Case 10
            btConcluir.Caption = "&Concluir"
            btAvancar.Caption = "&Avançar >>"
            btAvancar.Enabled = False
            btVoltar.Enabled = False
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = False
            lbMensagem = "Configuração concuida com sucesso." & vbCrLf & "para finalizar, clique em no botão Concluir."
        Case 11
            btConcluir.Caption = "&Cancelar"
            btAvancar.Caption = "&Avançar >>"
            btAvancar.Enabled = False
            btVoltar.Enabled = True
            fraInicial.Visible = False
            fraCadastro.Visible = False
            fraMensagem01.Visible = False
            fraServidor.Visible = False
            fraProcessando2.Visible = False
            fraMensagem02.Visible = False
            fraConect.Visible = False
            fraProcessando.Visible = False
            fraConfDinnamuS.Visible = False
            fraDesativacao.Visible = True
            Ativa_fraDesativacao
        End Select

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Ativa_fraInicial()
On Error GoTo Erro

    lbMensagem.Caption = "Bem-vindo a tela de configurações do sistema de automação comercial DinnamuS."
    If vOperação = "Iniciar" Then
        optMenu(0).Enabled = True
        optMenu(1).Enabled = False
        optMenu(2).Enabled = False
        optMenu(3).Enabled = False
        optMenu(4).Enabled = False
        optMenu(0).SetFocus
    ElseIf vOperação = "Reparar" Then
        optMenu(0).Enabled = False
        optMenu(1).Enabled = True
        optMenu(2).Enabled = False
        optMenu(3).Enabled = False
        optMenu(4).Enabled = False
        optMenu(1).SetFocus
    ElseIf vOperação = "Remover" Then
        optMenu(0).Enabled = False
        optMenu(1).Enabled = False
        optMenu(2).Enabled = True
        optMenu(3).Enabled = False
        optMenu(4).Enabled = False
        optMenu(2).SetFocus
    ElseIf vOperação = "Ativar" Then
        optMenu(0).Enabled = False
        optMenu(1).Enabled = False
        optMenu(2).Enabled = False
        optMenu(3).Enabled = True
        optMenu(4).Enabled = False
        optMenu(3).SetFocus
    ElseIf vOperação = "Desativar" Then
        optMenu(0).Enabled = False
        optMenu(1).Enabled = False
        optMenu(2).Enabled = False
        optMenu(3).Enabled = False
        optMenu(4).Enabled = True
        optMenu(4).SetFocus
    Else
        optMenu(0).Enabled = True
        optMenu(1).Enabled = True
        optMenu(2).Enabled = True
        optMenu(3).Enabled = True
        optMenu(4).Enabled = True
        optMenu(0).SetFocus
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Me.Enabled = True
Resume Next
End Sub

Private Sub Ativa_fraDesativacao()
On Error GoTo Erro
    Dim arrDadosConfg, arrMontaCampos As Variant
    Dim i, ii As Integer
    lbMensagem.Caption = "Verificação da licença do sistema de automação DinnamuS."
    arrDadosConfg = Ler_E_Valida_instalacão
    If arrDadosConfg(0) = True Then
        lbMensagem.Caption = "Iniciando o processo de Desativação do Sistema DinnamuS." & vbCrLf & "insira o CD de instalação e o Disco de Ativação."
        btAvancar.Enabled = False
        arrMontaCampos = Split(cGetLogicalDriveStrings, ",")
        ii = UBound(arrMontaCampos, 1)
        While ii >= 0
            Select Case cGetDriveType(Trim(CStr(arrMontaCampos(ii))))
                Case "removable drive."
                    DISQUETE_DESAT.AddItem (Trim(CStr(arrMontaCampos(ii))))
                    DISQUETE_DESAT.Text = (Trim(CStr(arrMontaCampos(ii))))
                Case "CDROM drive."
                    CDROM_DESAT.AddItem (Trim(CStr(arrMontaCampos(ii))))
                    CDROM_DESAT.Text = (Trim(CStr(arrMontaCampos(ii))))
            End Select
            ii = ii - 1
        Wend
    Else
        MsgBox "A cópia do sistema instalada neste computador ainda não foi  ativada.", vbInformation, "Automação DinnamuS"
    End If
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Me.Enabled = True
End Sub

Private Sub Ativa_fraCadastro()
On Error GoTo Erro
    Dim arrDadosConfg, arrMontaCampos As Variant
    Dim i, ii As Integer
    lbMensagem.Caption = "Verificação da licença do sistema de automação DinnamuS."
    arrDadosConfg = Ler_E_Valida_instalacão
    If arrDadosConfg(0) = False Then
        
        MsgBox "Você está iniciando o sistema de automação comercial DinnamuS pela primeira vez." & vbCrLf & _
               "Será necessário realizar o processo de Ativação Do sistema.", vbInformation, "Instalação DinnamuS"
               
        lbMensagem.Caption = "Iniciando o processo de Ativação do Sistema DinnamuS." & vbCrLf & "insira o CD de instalação e o Disco de Ativação."
        btAvancar.Enabled = False
        arrMontaCampos = Split(cGetLogicalDriveStrings, ",")
        ii = UBound(arrMontaCampos, 1)
        While ii >= 0
            Select Case cGetDriveType(Trim(CStr(arrMontaCampos(ii))))
                Case "removable drive."
                    DISQUETE.AddItem (Trim(CStr(arrMontaCampos(ii))))
                    DISQUETE.Text = (Trim(CStr(arrMontaCampos(ii))))
                Case "CDROM drive."
                    CDROM.AddItem (Trim(CStr(arrMontaCampos(ii))))
                    CDROM.Text = (Trim(CStr(arrMontaCampos(ii))))
            End Select
            ii = ii - 1
        Wend
    Else
        btAvancar.Enabled = True
        DISQUETE.BackColor = &HE0E0E0
        DISQUETE.Enabled = False
        CDROM.BackColor = &HE0E0E0
        CDROM.Enabled = False
        btAtivacao.Enabled = False
        arrMontaCampos = Split(arrDadosConfg(1), "|")
        txDadoscadastro.Text = "Sistema de automação comercial DinnamuS licenciado para:" & vbCrLf & _
                               "Nome: " & arrMontaCampos(1) & vbCrLf & _
                               "Endereço: " & arrMontaCampos(2) & vbCrLf & _
                               "Bairro: " & arrMontaCampos(3) & vbCrLf & _
                               "Fone: " & arrMontaCampos(4) & vbCrLf & _
                               "Cidade: " & arrMontaCampos(5) & vbCrLf & _
                               "Estado: " & arrMontaCampos(6) & vbCrLf & _
                               "Responsável: " & arrMontaCampos(7)
        DISQUETE.Enabled = False
        CDROM.Enabled = False
        btAtivacao.Enabled = False
            
        vNomeCadastro = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "NomeCli")
        vEnderecoCadastro = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Endereco")
        vResponsavelCadastro = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Responsavel")
        vEnderecoCliente = arrMontaCampos(2)
        vBairroCliente = arrMontaCampos(3)
        vCidadeCliente = arrMontaCampos(5)
        vEstadoCliente = arrMontaCampos(6)
        vFoneCliente = arrMontaCampos(4)
        
        If Len(Trim(vNomeCadastro)) <= o Then
            vNomeCadastro = Trim(arrMontaCampos(1))
            vEnderecoCadastro = Trim(arrMontaCampos(2)) & ", " & Trim(arrMontaCampos(3)) & ". " & Trim(arrMontaCampos(5)) & " - " & Trim(arrMontaCampos(6))
            vResponsavelCadastro = Trim(arrMontaCampos(7))
        End If
        lbMensagem.Caption = lbMensagem.Caption & vbCrLf & "VERIFICAÇÃO OK"
    End If
    
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Me.Enabled = True
End Sub

Private Sub Ativa_fraServidor()
On Error GoTo Erro
Dim Retorno As Variant
Dim Str As String
    
    Me.Enabled = False
    txServerAtivo01.Text = IIf(Len(Trim(txServerAtivo01.Text)) > 0, txServerAtivo01.Text, GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
    txServerAtivo02.Text = IIf(Len(Trim(txServerAtivo02.Text)) > 0, txServerAtivo02.Text, GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv2"))
    txServerAtivo03.Text = IIf(Len(Trim(txServerAtivo03.Text)) > 0, txServerAtivo03.Text, GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3"))
    txServerAtivo04.Text = IIf(Len(Trim(txServerAtivo04.Text)) > 0, txServerAtivo04.Text, GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv4"))
    
    Str = cGetComputerName
    Me.Enabled = True
    btAtualizarSev_Click
    If Len(Trim(txServerAtivo01)) <= 0 And Len(Trim(txServerAtivo02)) <= 0 And Len(Trim(txServerAtivo03)) <= 0 And Len(Trim(txServerAtivo04)) <= 0 Then
        txServidor.Text = IIf(Len(Trim(Str)) <= 0, "(local)", Trim(Str))
    End If
    lbMensagem.Caption = "Escolha os Servidores de Banco de Dados que serão utilizados pelo sistema."
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Me.Enabled = True
Resume Next
End Sub

Private Sub Ativa_fraConect()
On Error GoTo Erro
Dim vNomeServ As String
    If vPosicao = 1 Then
        vNomeServ = txServerAtivo01.Text
        txNomeUsuario = Trim(vUsuarioServ01)
        If Len(Trim(vUsuarioServ01)) > 0 Then txNomeUsuario.Enabled = False
        If Len(Trim(vUsuarioServ01)) > 0 And Len(Trim(vSenhaServ01)) <= 0 Then
            lbAviso.Visible = True
            txSenhausuario.Text = ""
        Else
            lbAviso.Visible = False
            txSenhausuario = IIf(Len(Trim(vSenhaServ01)) <= 0, "", vSenhaServ01)
        End If
    ElseIf vPosicao = 2 Then
        vNomeServ = txServerAtivo02.Text
        txNomeUsuario = Trim(vUsuarioServ02)
        If Len(Trim(vUsuarioServ02)) > 0 Then txNomeUsuario.Enabled = False
        If Len(Trim(vUsuarioServ02)) > 0 And Len(Trim(vSenhaServ02)) <= 0 Then
            lbAviso.Visible = True
            txSenhausuario.Text = ""
        Else
            lbAviso.Visible = False
            txSenhausuario = IIf(Len(Trim(vSenhaServ02)) <= 0, "", vSenhaServ02)
        End If
    ElseIf vPosicao = 3 Then
        vNomeServ = txServerAtivo03.Text
        txNomeUsuario = Trim(vUsuarioServ03)
        If Len(Trim(vUsuarioServ03)) > 0 Then txNomeUsuario.Enabled = False
        If Len(Trim(vUsuarioServ03)) > 0 And Len(Trim(vSenhaServ03)) <= 0 Then
            lbAviso.Visible = True
            txSenhausuario.Text = ""
        Else
            lbAviso.Visible = False
            txSenhausuario = IIf(Len(Trim(vSenhaServ03)) <= 0, "", vSenhaServ03)
        End If
    ElseIf vPosicao = 4 Then
        vNomeServ = txServerAtivo04.Text
        txNomeUsuario = Trim(vUsuarioServ04)
        If Len(Trim(vUsuarioServ04)) > 0 Then txNomeUsuario.Enabled = False
        If Len(Trim(vUsuarioServ04)) > 0 And Len(Trim(vSenhaServ04)) <= 0 Then
            lbAviso.Visible = True
            txSenhausuario.Text = ""
        Else
            lbAviso.Visible = False
            txSenhausuario = IIf(Len(Trim(vSenhaServ04)) <= 0, "", vSenhaServ04)
        End If
    End If
    
    lbMensagem.Caption = "Informe os parâmetros de conexão com o servidor " & vNomeServ & "."
    Label3.Caption = "GERENCIADOR DE BANCO DE DADOS DO SERVIDOR " & vNomeServ & ":"
    Label4.Caption = "NOME DO USUÁRIO DO SERVIDOR " & vNomeServ & ":"
    Label5.Caption = "SENHA DO SERVIDOR " & vNomeServ & ":"
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub setaDadosServidor(dados As Integer)
On Error GoTo Erro

    If dados = 1 Then
        vBancoServ01 = "PRINCIPAL"
        vUsuarioServ01 = IIf(Len(Trim(txNomeUsuario.Text)) > 0, Trim(txNomeUsuario.Text), " ")
        vSenhaServ01 = IIf(Len(Trim(txSenhausuario.Text)) > 0, Trim(txSenhausuario.Text), " ")
    ElseIf dados = 2 Then
        vBancoServ02 = "PRINCIPAL"
        vUsuarioServ02 = IIf(Len(Trim(txNomeUsuario.Text)) > 0, Trim(txNomeUsuario.Text), " ")
        vSenhaServ02 = IIf(Len(Trim(txSenhausuario.Text)) > 0, Trim(txSenhausuario.Text), " ")
    ElseIf dados = 3 Then
        vBancoServ03 = "PRINCIPAL"
        vUsuarioServ03 = IIf(Len(Trim(txNomeUsuario.Text)) > 0, Trim(txNomeUsuario.Text), " ")
        vSenhaServ03 = IIf(Len(Trim(txSenhausuario.Text)) > 0, Trim(txSenhausuario.Text), " ")
    ElseIf dados = 4 Then
        vBancoServ04 = "PRINCIPAL"
        vUsuarioServ04 = IIf(Len(Trim(txNomeUsuario.Text)) > 0, Trim(txNomeUsuario.Text), " ")
        vSenhaServ04 = IIf(Len(Trim(txSenhausuario.Text)) > 0, Trim(txSenhausuario.Text), " ")
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub Ativa_ConfigDinnamuS(vNomedoServidorProcessado As String, parLogin As String, parSenha As String, parBanco As String)
On Error GoTo Erro
Dim vRetornoConsulta As Variant
Dim vSQLComando As String
Dim vCodigoLoja As String
Dim vNomeUsuarioDinnamuS As String
Dim vTotalConsulta As Integer

    lbMensagem.Caption = "Iniciando o Processo de Verificação de Registros no Banco de Dados " & vNomedoServidorProcessado
    txProcessando2 = ""
    'VERIFICA SE EXISTE ALGUMA LOJA CADASTRADA
    txProcessando2 = txProcessando2 & "Iniciando Processo ........................................" & vbCrLf & vbCrLf
    txProcessando2 = txProcessando2 & "- Verficando lojas cadastrados............................." & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    DoEvents
    vRetornoConsulta = ConsultaDadosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, "SELECT  * FROM Lojas WHERE (codigo <> 0)")
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDadosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, "SELECT  * FROM Lojas WHERE (codigo <> 0)")
    Wend
    
    If vRetornoConsulta(1) <= 0 Then
        MsgBox "Como é a primeira vez que você inicia o sistema DinnamuS, o sistema irá iniciar o processo de" & _
               " cadastro inicial, copiando configurações padrão para dentro de seu banco de dados.", vbInformation, "Cadastro Inicial"
        DoEvents
        'SE NÃO EXISTIR LOJA, CODIGO QUE INSERE
        txProcessando2 = txProcessando2 & "- Não foi encontrada nem uma loja no Servidor Principal..." & vbCrLf
        txProcessando2 = txProcessando2 & "- Cadastrando Loja........................................" & vbCrLf
        
        vSQLComando = "INSERT INTO Lojas (Nome, adm, Data, ENDERECO, BAIRRO, CIDADE, ESTADO, FONE, JUROS, INCIDENCIA, TIPO, comissaoap, comissaoav, atual, estilocotacao, " & _
        "descontomaximo, possibilitaalteracaocotacao, exibirclientescotacao, imprimirnotaordemalfa, imprimirdadosdalojanota, campoimpressonota, " & _
        "formadepagamentocotacao, ConsultaVendasCotacao, ConsultarTodasLojas, BloqueiaProdutoZerado, PadraoImpressao, ZeraEstoqueNegativo, clientepadrao, FocoInicial, Rotas) " & _
        "VALUES ('" & vNomeCadastro & "', '" & vResponsavelCadastro & "', '" & Format(date, "mm/dd/yy") & "', '" & vEnderecoCliente & "', " & _
        "'" & vBairroCliente & "', '" & vCidadeCliente & "', '" & vEstadoCliente & "', '" & vFoneCliente & "', " & _
        "0, 2, 2, 0, 0, 'S', 1, 0, 0, 0, 0, 1, 'CODIGO BARRA INT.', 0, 0, 0, 0,'Bobina (Mini-Impressora)', 0, 0, 2, 0)"
        While InsereRegistrosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, vSQLComando) <> True
            If MsgBox("Não foi possível inserir dados no servidor " & txServerAtivo01.Text & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                End
            End If
        Wend
        txProcessando2 = txProcessando2 & "- Loja cadastrada........................................." & vbCrLf
    End If
    
    'LOCALIZANDO CODIGO DA LOJA
    vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT Nome, codigo FROM Lojas WHERE (atual = 'S')", True, parBanco)
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT Nome, codigo FROM Lojas WHERE (atual = 'S')", True, parBanco)
    Wend
    vCodigoLoja = vRetornoConsulta(2)
            
    txProcessando2 = txProcessando2 & "- Verificação OK.........................................." & vbCrLf & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
        
    'VERIFICA SE EXISTE ALGUM PLANO DE CONTAS CADASTRADO
    txProcessando2 = txProcessando2 & "- Verficando Planos de Contas Cadastrados.................." & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    DoEvents
    vRetornoConsulta = ConsultaDadosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, "SELECT  * FROM planodecontas WHERE (Loja <> 0)")
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDadosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, "SELECT  * FROM planodecontas WHERE (Loja <> 0)")
    Wend
    If vRetornoConsulta(1) <= 0 Then
        DoEvents
        txProcessando2 = txProcessando2 & "- Não foi encontrada nem um Plano do Contas cadastrado..." & vbCrLf
        txProcessando2 = txProcessando2 & "- Cadastrando Plano de Contas............................" & vbCrLf
        'SE NÃO EXISTIR PLANO DE CONTAS CADASTRADOS, COPIA REGISTROS PARA A TABELA "PLANODECONTAS"
        While CopiaDadosServidor("planodecontas", vNomedoServidorProcessado, parBanco, parLogin, parSenha, vSQLComando) <> True
            If MsgBox("Não foi possível inserir dados no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                End
            End If
        Wend
        txProcessando2 = txProcessando2 & "- Plano de Contas cadastrado.............................." & vbCrLf
    End If
    txProcessando2 = txProcessando2 & "- Verificação OK.........................................." & vbCrLf & vbCrLf
    txProcessando = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    
    'VERIFICA SE EXISTE ALGUMA FORMA DE PAGAMENTO CADASTRADA
    txProcessando2 = txProcessando2 & "- Verficando Formas de Pagamento cadastradas..............." & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    DoEvents
    vRetornoConsulta = ConsultaDadosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, "SELECT  * FROM TiposdePagamentos WHERE (Loja <> 0)")
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
    Wend
    If vRetornoConsulta(1) <= 0 Then
        DoEvents
        txProcessando2 = txProcessando2 & "- Não foi encontrada nem uma Forma de Pagamento........." & vbCrLf
        txProcessando2 = txProcessando2 & "- Cadastrando Formas de Pagamento........................" & vbCrLf
        'COPIA REGISTROS PARA A  TABELA "TiposdePagamentos"
        While CopiaDadosServidor("TiposdePagamentos", vNomedoServidorProcessado, parBanco, parLogin, parSenha, vSQLComando) <> True
            If MsgBox("Não foi possível inserir dados no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                End
            End If
        Wend
        txProcessando2 = txProcessando2 & "- Formas de Pagamento cadastradas........................." & vbCrLf
    End If
    txProcessando2 = txProcessando2 & "- Verificação OK.........................................." & vbCrLf & vbCrLf
    txProcessando = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    
    'VERIFICA SE EXISTE ALGUM USUÁRIO CADASTRADO
    txProcessando2 = txProcessando2 & "- Verficando Usuários cadastrados.........................." & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
    DoEvents
    vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT  codigo, sigla FROM usuario", True, parBanco)
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT  * FROM usuario", True, parBanco)
    Wend
    If vRetornoConsulta(1) <= 0 Then
        If Len(Trim(txUsuarioDin.Text)) <= 0 And Len(Trim(txSenhaDin.Text)) <= 0 Then
            txProcessando2 = txProcessando2 & "- Não foi encontrada nem uma Usuário................." & vbCrLf
            MsgBox "É necessário cadastrar um usuário inicial do sistema DinnamuS, para isso digite" & _
                   " um Nome de ussuário e uma senha para poder iniciar o trabalho.", vbInformation, "Cadastro Inicial"
            If Len(Trim(vResponsavelCadastro)) > 0 Then
                vContador = 1
                caractere = ""
                While caractere <> " "
                    caractere = Mid(Trim(vResponsavelCadastro) & " ", vContador, 1)
                    vContador = vContador + 1
                Wend
                txUsuarioDin.Text = UCase(Trim(Left(Trim(vResponsavelCadastro), vContador - 1)))
                txUsuarioDin.Text = Replace(txUsuarioDin.Text, "Á", "A")
                txUsuarioDin.Text = Replace(txUsuarioDin.Text, "Ç", "C")
                txUsuarioDin.Text = Replace(txUsuarioDin.Text, "Ã", "A")
                txUsuarioDin.Text = Replace(txUsuarioDin.Text, "Õ", "O")
                txUsuarioDin.Text = Replace(txUsuarioDin.Text, "É", "E")
            Else
                txUsuarioDin.Text = "ADM"
            End If
            txUsuarioDin.Enabled = True
            txUsuarioDin.BackColor = &H80000005
            txUsuarioDin.SetFocus
            txUsuarioDin.SelStart = 0
            txUsuarioDin.SelLength = Len(txUsuarioDin)
            Exit Sub
        Else
            'CONTA O NUMERO DE VENDEDORES CADASTRADOS
            vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT SUM(CHAVEUNICA) AS Chavs,COUNT(*) AS Total FROM vendedor WHERE LOJA = " & Trim(vCodigoLoja), True, parBanco)
            While vRetornoConsulta(0) <> True
                If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    End
                End If
                vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT CHAVEUNICA, codigo FROM vendedor WHERE nome='" & Trim(txUsuarioDin.Text) & "' and Loja=" & Trim(vValorRetorno), True, parBanco)
            Wend
            Dim vCodigo As Integer
            vCodigo = vRetornoConsulta(2) + 1
            'CRIANDO VENDEDOR NO DINNAMUS
            vSQLComando = "INSERT INTO vendedor (codigo,nome, Senha, LOJA) " & _
                          "VALUES (" & vCodigo & ",'" & Trim(txUsuarioDin.Text) & "','" & Trim(txSenhaDin) & "'," & Trim(vCodigoLoja) & ")"
            While InsereRegistrosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, vSQLComando) <> True
                If MsgBox("Não foi possível inserir dados no servidor " & txServerAtivo01.Text & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    End
                End If
            Wend
            'CRIANDO USUÁRIO NO DINNAMUS
            vSQLComando = "INSERT INTO usuario (sigla, nome, senha, caixa, codvenda, Acesso_Sistema, Loja_trabalho) " & _
                          "VALUES ('" & Trim(txUsuarioDin.Text) & "','" & Trim(vResponsavelCadastro) & " ','" & Trim(txSenhaDin) & "',1," & vCodigo & ",1,0)"
            While InsereRegistrosServidor(vNomedoServidorProcessado, parBanco, parLogin, parSenha, vSQLComando) <> True
                If MsgBox("Não foi possível inserir dados no servidor " & txServerAtivo01.Text & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    End
                End If
            Wend
            'LOCALIZANDO CODIGO DO USUÁRIO
            vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT nome, codigo FROM usuario WHERE sigla='" & Trim(txUsuarioDin.Text) & "'", True, parBanco)
            While vRetornoConsulta(0) <> True
                If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    End
                End If
                vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT CHAVEUNICA, codigo FROM vendedor WHERE nome='" & Trim(txUsuarioDin.Text) & "' and Loja=" & Trim(vValorRetorno), True, parBanco)
            Wend
            vCodigoUsuarioDinnamuS = vRetornoConsulta(2)
        End If
    Else
        vNomeUsuarioDinnamuS = vRetornoConsulta(2)
    End If
    txProcessando2 = txProcessando2 & "- Verificação OK.........................................." & vbCrLf & vbCrLf
    
    txProcessando2 = txProcessando2 & "- Criando acesso para o usuário............................" & vbCrLf & vbCrLf
    
    'LOCALIZANDO CODIGO DO USUÁRIO
    vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT nome, codigo FROM usuario WHERE sigla='" & vNomeUsuarioDinnamuS & "'", True, parBanco)
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT CHAVEUNICA, codigo FROM vendedor WHERE nome='" & Trim(txUsuarioDin.Text) & "' and Loja=" & Trim(vValorRetorno), True, parBanco)
    Wend
    
    'VERIFICA ACESSOS DO USUÁRIO NO DINNAMUS
    vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT * FROM AcessoUsuario WHERE codusuario=" & CStr(vRetornoConsulta(2)), False, parBanco)
    While vRetornoConsulta(0) <> True
        If MsgBox("Não foi possível realizar uma consulta no servidor " & vNomedoServidorProcessado & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vRetornoConsulta = ConsultaDados(vNomedoServidorProcessado, "SELECT CHAVEUNICA, codigo FROM vendedor WHERE nome='" & Trim(txUsuarioDin.Text) & "' and Loja=" & Trim(vValorRetorno), True, parBanco)
    Wend
    If vRetornoConsulta(1) <= 0 Then
        '"FROM AcessoUsuario WHERE codusuario="
        'While CriaAcessoDinnamuS(CInt(vRetornoConsulta(2)), CInt(vCodigoLoja), vNomedoServidorProcessado, parBanco, parLogin, parSenha) <> True
        '    If MsgBox("Não foi possível inserir dados no servidor " & txServerAtivo01.Text & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
        '        End
        '    End If
        'Wend
    End If
    txProcessando2 = txProcessando2 & "- Acessos OK.............................................." & vbCrLf & vbCrLf
    
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf & vbCrLf
            
    txProcessando2 = txProcessando2 & vbCrLf & vbCrLf & "------------------------------------------------------------------------------" & vbCrLf
    txProcessando2 = txProcessando2 & "  PROCESSO DE CONFIGURAÇÃO DE USUÁRIOS CONCLUÍDO" & vbCrLf
    txProcessando2 = txProcessando2 & "------------------------------------------------------------------------------" & vbCrLf
            
            
            
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Erro

    If InicioSistema = True Then
        Menu.FormAberto = True
    End If

Exit Sub
Erro:
MsgBox Err.Description
End Sub


Private Sub lbServidores_Click()
On Error GoTo Erro
    
    txServidor.Text = lbServidores.Text
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub lbServidores_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        txServidor.Text = lbServidores.Text
    ElseIf KeyCode = 13 Then
        Command4_Click
        txServidor.Text = ""
        lbServidores.SetFocus
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub optMenu_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    
    If KeyCode = 13 Then
        btAvancar_Click
    End If
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txProcessando2_Change()
On Error GoTo Erro

    txProcessando2.SelStart = Len(txProcessando2.Text)

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txProcessando3_Change()
On Error GoTo Erro

    txProcessando3.SelStart = Len(txProcessando3.Text)

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & Err.Description, ""), vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txSenha2Din_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        If txSenhaDin.Enabled = True And Len(Trim(txSenhaDin)) > 0 Then
            If Len(Trim(txSenhaDin)) = Len(Trim(txSenha2Din)) Then
                btVoltar.Enabled = True
                btAvancar.Enabled = True
                btConcluir.Enabled = True
                txUsuarioDin.Enabled = False
                txSenhaDin.Enabled = False
                txSenha2Din.Enabled = False
                txUsuarioDin.BackColor = &HE0E0E0
                txSenhaDin.BackColor = &HE0E0E0
                txSenha2Din.BackColor = &HE0E0E0
                btAvancar.SetFocus
            Else
                MsgBox "A senha digitada não confere.", vbInformation, "Ativação DinnamuS"
                txSenhaDin.SetFocus
            End If
        Else
            MsgBox "Digite novamente a Senha do Usuário", vbInformation, "Ativação DinnamuS"
            txSenha2Din.SetFocus
        End If
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txSenhaDin_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        If txSenhaDin.Enabled = True And Len(Trim(txSenhaDin)) > 0 Then
            txSenha2Din.Enabled = True
            txSenha2Din.BackColor = &H80000005
            txSenha2Din.SetFocus
        Else
            MsgBox "Digite a Senha do Usuário", vbInformation, "Ativação DinnamuS"
            txSenhaDin.SetFocus
        End If
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txServidor_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    
    If KeyCode = 13 Then
        Command4_Click
        txServidor.Text = ""
        lbServidores.SetFocus
    ElseIf KeyCode = vbKeyDown Then
        lbServidores.SetFocus
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txServerAtivo01_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        btTrocar_Click (0)
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txServerAtivo02_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        btTrocar_Click (1)
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txServerAtivo03_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        btTrocar_Click (2)
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txServerAtivo04_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        btTrocar_Click (3)
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btAvancar_Click()
On Error GoTo Erro

If vOperação = "Iniciar" Or vOperação = "Reparar" Then
    If btAvancar.Caption = "&Avançar >>" Then
        If vConfigurarSistema = False And vOperação = "Iniciar" Then
            MsgBox "O sistema DinnamuS já está configurado.", vbInformation, "Automação DinnamuS"
            Exit Sub
        End If
        If fraInicial.Visible = True Then
            AtivasForms (2)
        ElseIf fraCadastro.Visible = True Then
            lbMensagem.Caption = "Você agora irá informar os Servidores de Banco de Dados que serão utilizados."
            AtivasForms (3)
        ElseIf fraMensagem01.Visible = True Then
            lbMensagem.Caption = "Iniciando Configuração."
            AtivasForms (4)
        ElseIf fraServidor.Visible = True Then
            If Len(Trim(txServerAtivo01.Text)) <= 0 Then
                MsgBox "É necessário informar o nome do Servidor de Banco de Dados principal.", vbCritical, "Automação DinnamuS"
                txServerAtivo01.SetFocus
                txServerAtivo01.SelStart = 0
                txServerAtivo01.SelLength = Len(txServerAtivo01)
                Exit Sub
            End If
            lbMensagem.Caption = "Você agora  deve informar os parâmetros de conexão, utilizados pelos servidores escolhidos."
            AtivasForms (5)
        ElseIf fraProcessando2.Visible = True Then
            AtivasForms (6)
        ElseIf fraMensagem02.Visible = True Then
            vPosicao = 1
            AtivasForms (7)
        ElseIf fraConect.Visible = True Then
            Dim vServ As String
            Select Case vPosicao
                Case 1
                    vServ = Trim(txServerAtivo01.Text)
                Case 2
                    vServ = Trim(txServerAtivo02.Text)
                Case 3
                    vServ = Trim(txServerAtivo03.Text)
                Case 4
                    vServ = Trim(txServerAtivo04.Text)
            End Select
            If txNomeUsuario.Enabled = False Then
                If Len(Trim(txSenhausuario.Text)) <= 0 Then
                    MsgBox "É necessário informar a SENHA do usuário de banco de dados.", vbExclamation, "Automação DinnamuS"
                    txSenhausuario.SetFocus
                    txSenhausuario.SelStart = 0
                    txSenhausuario.SelLength = Len(txSenhausuario.Text)
                    Exit Sub
                'Else
                   ' If TestaSenha(vServ, Trim(txNomeUsuario.Text), Trim(txSenhausuario.Text), "") = False Then
                   '     MsgBox "SENHA INVÁLIDA." & vbCrLf & "Tente novamente.", vbExclamation, "Automação DinnamuS"
                   '     txSenhausuario.SetFocus
                   '     txSenhausuario.SelStart = 0
                   '     txSenhausuario.SelLength = Len(txSenhausuario.Text)
                   '     Exit Sub
                   ' End If
                End If
            Else
                If Len(Trim(txNomeUsuario.Text)) <= 0 Then
                    MsgBox "É necessário informar o LOGIN do usuário de banco de dados.", vbExclamation, "Automação DinnamuS"
                    txNomeUsuario.SetFocus
                    txNomeUsuario.SelStart = 0
                    txNomeUsuario.SelLength = Len(txNomeUsuario.Text)
                    Exit Sub
                End If
                If Len(Trim(txSenhausuario.Text)) <= 0 Then
                    MsgBox "É necessário informar a SENHA do usuário de banco de dados.", vbExclamation, "Automação DinnamuS"
                    txSenhausuario.SetFocus
                    txSenhausuario.SelStart = 0
                    txSenhausuario.SelLength = Len(txSenhausuario.Text)
                    Exit Sub
                End If
                'VERIFICA SE O USUÁRIO JÁ EXISTE
                Dim vConsulta As Variant
                vConsulta = ConsultaDados(vServ, "SELECT * FROM sysxlogins WHERE name = '" & Trim(txNomeUsuario.Text) & "'", False, "")
                While vConsulta(0) <> True
                    If MsgBox("Não foi possível enviar o comando para servidor " & tsNomeDoServidor & "." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        btAvancar.SetFocus
                        Exit Sub
                    End If
                Wend
                If vConsulta(1) > 0 Then
                    If TestaSenha(vServ, Trim(txNomeUsuario.Text), Trim(txSenhausuario.Text), "") = False Then
                        MsgBox "SENHA INVÁLIDA." & vbCrLf & "Tente novamente.", vbExclamation, "Automação DinnamuS"
                        txSenhausuario.SetFocus
                        txSenhausuario.SelStart = 0
                        txSenhausuario.SelLength = Len(txSenhausuario.Text)
                        Exit Sub
                    End If
                End If
            End If
            
            Select Case vPosicao
                Case 1
                    setaDadosServidor (1)
                    If Len(Trim(txServerAtivo02.Text)) > 0 Then
                        vPosicao = 2
                        AtivasForms (7)
                    Else
                        AtivasForms (8)
                    End If
                Case 2
                    setaDadosServidor (2)
                    If Len(Trim(txServerAtivo03.Text)) > 0 Then
                        vPosicao = 3
                        AtivasForms (7)
                    Else
                        AtivasForms (8)
                    End If
                Case 3
                    setaDadosServidor (3)
                    If Len(Trim(txServerAtivo04.Text)) > 0 Then
                        vPosicao = 4
                        AtivasForms (7)
                    Else
                        AtivasForms (8)
                    End If
                Case 4
                    setaDadosServidor (4)
                    AtivasForms (8)
                    btAvancar.Enabled = False
            End Select
        ElseIf fraProcessando.Visible = True Then
            btAvancar.Enabled = False
            AtivasForms (9)
        ElseIf fraConfDinnamuS.Visible = True Then
            btAvancar.Enabled = False
            AtivasForms (10)
        End If
    ElseIf btAvancar.Caption = "&Executar" And fraConfDinnamuS.Visible = True Then
        btAvancar.Enabled = False
        btAvancar.Caption = "&Avançar >>"
        AtivasForms (9)
    ElseIf btAvancar.Caption = "&Executar" Then
        btAvancar.Enabled = False
        btAvancar.Caption = "&Avançar >>"
        fraProcessando2.Visible = True
        AtivasForms (5)
    Else
        btAvancar.Enabled = False
        btAvancar.Caption = "&Avançar >>"
        fraProcessando.Visible = True
        AtivasForms (8)
    End If
ElseIf vOperação = "Remover" Then
        If MsgBox("Este processo irá remover todas as configurações do sistema DinnamuS (servidores, " & _
                  "impressoras, usuários, etc...), e não poderá ser desfeito." & vbCrLf & _
                  "VOCÊ DESEJA PROSSEGUIR?", vbQuestion + vbYesNo, "Alerta de Operação") = vbYes Then
            LimparRegistros
            btAvancar.Enabled = False
            AtivasForms (10)
        End If
ElseIf vOperação = "Ativar" Then
    If fraInicial.Visible = True Then
        AtivasForms (2)
    ElseIf fraCadastro.Visible = True And Len(Trim(txDadoscadastro)) > 0 Then
        btAvancar.Enabled = False
        AtivasForms (10)
    End If
ElseIf vOperação = "Desativar" Then
    If fraInicial.Visible = True Then
        AtivasForms (11)
    ElseIf fraDesativacao.Visible = True Then
        btAvancar.Enabled = False
        AtivasForms (10)
    End If

End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btVoltar_Click()
On Error GoTo Erro

    If fraCadastro.Visible = True Then
        AtivasForms (1)
    ElseIf fraMensagem01.Visible = True Then
        AtivasForms (2)
    ElseIf fraServidor.Visible = True Then
        lbMensagem.Caption = "Você agora irá informar os Servidores de Banco de Dados que serão utilizados."
        AtivasForms (3)
    ElseIf fraProcessando2.Visible = True Then
        AtivasForms (4)
    ElseIf fraMensagem02.Visible = True Then
        AtivasForms (5)
    ElseIf fraConect.Visible = True Then
        Select Case vPosicao
            Case 1
                lbMensagem.Caption = "Você agora  deve informar os parâmetros de conexão, utilizados pelos servidores escolhidos."
                AtivasForms (6)
            Case 2
                vPosicao = 1
                AtivasForms (7)
            Case 3
                vPosicao = 2
                AtivasForms (7)
            Case 4
                vPosicao = 3
                AtivasForms (7)
        End Select
    ElseIf fraProcessando.Visible = True Then
        If Len(Trim(txServerAtivo04)) > 0 Then
            vPosicao = 4
        ElseIf Len(Trim(txServerAtivo03)) > 0 Then
            vPosicao = 3
        ElseIf Len(Trim(txServerAtivo02)) > 0 Then
            vPosicao = 2
        ElseIf Len(Trim(txServerAtivo03)) > 0 Then
            vPosicao = 1
        End If
        AtivasForms (7)
    ElseIf fraConfDinnamuS.Visible = True Then
        AtivasForms (8)
    ElseIf fraDesativacao.Visible = True Then
        AtivasForms (1)
    End If

Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btConcluir_Click()
On Error GoTo sksdkjsdkj

    Unload Me

Exit Sub
sksdkjsdkj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btDesativar_Click()
On Error GoTo skjdsdksj

    If Len(Trim(CDROM_DESAT)) = 0 Then
       MsgBox "Informe a unidade de CD"
       Exit Sub
    End If
    
    If Len(Trim(DISQUETE_DESAT)) = 0 Then
       MsgBox "Informe a unidade de Disquete"
       Exit Sub
    End If
    
    cSerialCD = GetSerialNumber(CDROM_DESAT)
    cSerialDisquete = GetSerialNumber(DISQUETE_DESAT)
    If cSerialDisquete = "0-0" Then
        MsgBox "Insira o disquete na unidade Selecionada!"
        Exit Sub
    End If
    If cSerialCD = "0-0" Then
        MsgBox "Insira o CDROM na unidade Selecionada!"
        Exit Sub
    End If
    
    If MsgBox("Confirma a DESATIVAÇÃO da cópia do DinnamuS ?", vbYesNo + vbQuestion) = vbNo Then
       Exit Sub
    End If
    
    bInstalacaoValida = DesativaInstalacao(DISQUETE_DESAT, CDROM_DESAT, cSerialDisquete, cSerialCD)
    If bInstalacaoValida Then
       btAvancar.Enabled = True
       btAvancar.SetFocus
    End If

Exit Sub
skjdsdksj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
End Sub

Private Sub btAtivacao_Click()
On Error GoTo skjdsdksj

    If Len(Trim(CDROM)) = 0 Then
       MsgBox "Informe a unidade de CD"
       Exit Sub
    End If
    
    If Len(Trim(DISQUETE)) = 0 Then
       MsgBox "Informe a unidade de Disquete"
       Exit Sub
    End If
    cSerialCD = GetSerialNumber(CDROM)
    cSerialDisquete = GetSerialNumber(DISQUETE)
    If cSerialDisquete = "0-0" Then
        MsgBox "Insira o disquete na unidade Selecionada!"
        Exit Sub
    End If
    
    If cSerialCD = "0-0" Then
        MsgBox "Insira o CDROM na unidade Selecionada!"
        Exit Sub
    End If
    If MsgBox("Confirma a ATIVAÇÃO da Instalação ?", vbYesNo + vbInformation) = vbNo Then
       Exit Sub
    End If
    bInstalacaoValida = VerificaValidadeDaInstalacao(DISQUETE, CDROM, cSerialDisquete, cSerialCD)
    If bInstalacaoValida Then
       AtivasForms (2)
       btAvancar.Enabled = True
       btAvancar.SetFocus
    End If

Exit Sub
skjdsdksj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
End Sub

Private Sub Command4_Click()
On Error GoTo sksdkjsdkj

    If Len(Trim(txServidor.Text)) > 0 Then
        Dim vSevidor As String
        vSevidor = txServidor.Text
        For i = 0 To lbServidores.ListCount - 1
            If lbServidores.List(i) = vSevidor Then
                lbServidores.RemoveItem (i)
            End If
        Next
        If Len(Trim(txServerAtivo01.Text)) <= 0 Then
            txServerAtivo01.Text = vSevidor
            EscolheServidor (2)
            Exit Sub
        ElseIf Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) <= 0 Then
            txServerAtivo02.Text = vSevidor
            EscolheServidor (3)
            Exit Sub
        ElseIf Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) > 0 And Len(Trim(txServerAtivo03.Text)) <= 0 Then
            txServerAtivo03.Text = vSevidor
            EscolheServidor (4)
            Exit Sub
        ElseIf Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) > 0 And Len(Trim(txServerAtivo03.Text)) > 0 And Len(Trim(txServerAtivo04.Text)) <= 0 Then
            txServerAtivo04.Text = vSevidor
            EscolheServidor (0)
            Exit Sub
        End If
    End If
    
    txServidor.Text = ""
    txServidor.SetFocus

Exit Sub
sksdkjsdkj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btTrocar_Click(Index As Integer)
On Error GoTo sksdkjsdkj
    ServidorConfigurado = False
    If Index = 0 Then
        If btTrocar(0).Caption = "Trocar" Then
            EscolheServidor (1)
        Else
            btTrocar(0).Caption = "Trocar"
            btAtualizarSev_Click
        End If
    ElseIf Index = 1 Then
        If btTrocar(1).Caption = "Trocar" Then
            EscolheServidor (2)
        Else
            btTrocar(1).Caption = "Trocar"
            btAtualizarSev_Click
        End If
    ElseIf Index = 2 Then
        If btTrocar(2).Caption = "Trocar" Then
            EscolheServidor (3)
        Else
            btTrocar(2).Caption = "Trocar"
            btAtualizarSev_Click
        End If
    ElseIf Index = 3 Then
        If btTrocar(3).Caption = "Trocar" Then
            EscolheServidor (4)
        Else
            btTrocar(3).Caption = "Trocar"
            btAtualizarSev_Click
        End If
    End If

Exit Sub
sksdkjsdkj:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub btAtualizarSev_Click()
On Error GoTo sksdkjsdkj
Dim Retorno, arrServ As Variant
Dim Str As String
Dim txts As Variant
Dim i, ii, iii As Integer
    
    If Len(Trim(txServerAtivo01.Text)) <= 0 Then EscolheServidor (1)
    If Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) <= 0 Then EscolheServidor (2)
    If Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) > 0 And Len(Trim(txServerAtivo03.Text)) <= 0 Then EscolheServidor (3)
    If Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) > 0 And Len(Trim(txServerAtivo03.Text)) > 0 And Len(Trim(txServerAtivo04.Text)) <= 0 Then EscolheServidor (4)
    If Len(Trim(txServerAtivo01.Text)) > 0 And Len(Trim(txServerAtivo02.Text)) > 0 And Len(Trim(txServerAtivo03.Text)) > 0 And Len(Trim(txServerAtivo04.Text)) > 0 Then EscolheServidor (0)
    
    Retorno = Array(False)
    lbServidores.Clear
    While Retorno(0) = False
        Retorno = BuscaServidor
        If Retorno(0) = False Then
            If MsgBox("Desejas realizar novamente a consulta?") = vbNo Then Exit Sub
        Else
            arrServ = Split(Retorno(1), "/")
            i = 0
            ii = UBound(arrServ, 1)
            While i <= ii
                lbServidores.AddItem (Trim(CStr(arrServ(i))))
                i = i + 1
            Wend
        End If
    Wend
    txts = Split(IIf(Len(Trim(txServerAtivo01.Text)) <= 0, " ", txServerAtivo01.Text) & "/" & _
                 IIf(Len(Trim(txServerAtivo02.Text)) <= 0, " ", txServerAtivo02.Text) & "/" & _
                 IIf(Len(Trim(txServerAtivo03.Text)) <= 0, " ", txServerAtivo03.Text) & "/" & _
                 IIf(Len(Trim(txServerAtivo04.Text)) <= 0, " ", txServerAtivo04.Text), "/")
    ii = lbServidores.ListCount - 1
    i = 0
    While i <= ii
        For iii = 0 To 3
            If lbServidores.List(i) = txts(iii) Then
                lbServidores.RemoveItem (i)
                iii = 3
            End If
        Next
        If ii <> lbServidores.ListCount - 1 Then
            i = 0
            ii = lbServidores.ListCount - 1
        Else
            i = i + 1
        End If
    Wend
    lbServidores.Refresh
    Me.Enabled = True
    
Exit Sub
sksdkjsdkj:
MsgBox "Erro ao buscar servidores disponíveis." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

Private Sub txUsuarioDin_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    
    If KeyAscii = 13 Then
        If txUsuarioDin.Enabled = True And Len(Trim(txUsuarioDin)) > 0 Then
            txSenhaDin.Enabled = True
            txSenhaDin.BackColor = &H80000005
            txSenhaDin.SetFocus
        Else
            MsgBox "Digite o nome do Usuário", vbInformation, "Ativação DinnamuS"
            txUsuarioDin.SetFocus
        End If
    End If
    
Exit Sub
Erro:
MsgBox "Erro ao executar comando." & vbCrLf & Err.Description, vbExclamation, "Automação DinnamuS"
Resume Next
End Sub

