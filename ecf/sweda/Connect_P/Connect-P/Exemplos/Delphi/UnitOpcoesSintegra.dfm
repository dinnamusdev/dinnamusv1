object OpcoesSintegra: TOpcoesSintegra
  Left = 192
  Top = 129
  Width = 435
  Height = 531
  Caption = 'OpcoesSintegra'
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -13
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnCreate = FormCreate
  PixelsPerInch = 120
  TextHeight = 16
  object Ok: TButton
    Left = 273
    Top = 422
    Width = 129
    Height = 48
    Caption = 'Ok'
    Default = True
    TabOrder = 0
    OnClick = OkClick
  end
  object gbConteudo: TGroupBox
    Left = 20
    Top = 114
    Width = 383
    Height = 286
    Caption = ' Registros: '
    Font.Charset = DEFAULT_CHARSET
    Font.Color = clWindowText
    Font.Height = -13
    Font.Name = 'MS Sans Serif'
    Font.Style = []
    ParentFont = False
    TabOrder = 1
    object Tipo10: TCheckBox
      Left = 24
      Top = 30
      Width = 331
      Height = 17
      Caption = 'Tipo 10 (Mestre do Estabelecimento)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 0
    end
    object Tipo11: TCheckBox
      Left = 24
      Top = 57
      Width = 331
      Height = 17
      Caption = 'Tipo 11 (Dados complementares do informante)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 1
    end
    object Tipo60A: TCheckBox
      Left = 24
      Top = 84
      Width = 331
      Height = 17
      Caption = 'Tipo 60 A (Anal'#237'tico)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 2
    end
    object Tipo60I: TCheckBox
      Left = 24
      Top = 111
      Width = 331
      Height = 17
      Caption = 'Tipo 60 I (Item)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 3
    end
    object Tipo60M: TCheckBox
      Left = 24
      Top = 138
      Width = 331
      Height = 17
      Caption = 'Tipo 60 M (Meste)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 4
    end
    object Tipo60R: TCheckBox
      Left = 24
      Top = 165
      Width = 331
      Height = 17
      Caption = 'Tipo 60 R (Resumo Mensal)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 5
    end
    object Tipo75: TCheckBox
      Left = 24
      Top = 219
      Width = 331
      Height = 17
      Caption = 'Tipo 75 (C'#243'digo do produto ou  servi'#231'o)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 6
    end
    object Tipo90: TCheckBox
      Left = 24
      Top = 246
      Width = 331
      Height = 17
      Caption = 'Tipo 90 (Totaliza'#231#227'o do arquivo)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 7
    end
    object Tipo60D: TCheckBox
      Left = 24
      Top = 192
      Width = 331
      Height = 17
      Caption = 'Tipo 60 D (Resumo Di'#225'rio)'
      Checked = True
      Font.Charset = DEFAULT_CHARSET
      Font.Color = clWindowText
      Font.Height = -13
      Font.Name = 'MS Sans Serif'
      Font.Style = []
      ParentFont = False
      State = cbChecked
      TabOrder = 8
    end
  end
  object Cancelar: TButton
    Left = 135
    Top = 422
    Width = 129
    Height = 48
    Caption = 'Cancelar'
    TabOrder = 2
    OnClick = CancelarClick
  end
  object GroupBox1: TGroupBox
    Left = 18
    Top = 21
    Width = 382
    Height = 73
    Caption = 'Per'#237'odo: '
    TabOrder = 3
    object lbDataInicial: TLabel
      Left = 24
      Top = 30
      Width = 21
      Height = 16
      Caption = 'De:'
    end
    object lbDataFinal: TLabel
      Left = 195
      Top = 30
      Width = 11
      Height = 16
      Caption = 'a:'
    end
    object DataInicial: TEdit
      Left = 54
      Top = 27
      Width = 117
      Height = 24
      MaxLength = 11
      TabOrder = 0
    end
    object DataFinal: TEdit
      Left = 216
      Top = 27
      Width = 117
      Height = 24
      MaxLength = 11
      TabOrder = 1
    end
  end
end
