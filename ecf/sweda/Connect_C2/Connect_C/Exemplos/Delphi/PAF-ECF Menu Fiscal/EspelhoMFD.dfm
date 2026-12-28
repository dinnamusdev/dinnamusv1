object FormEspelho: TFormEspelho
  Left = 411
  Top = 263
  Width = 367
  Height = 291
  ActiveControl = Bt1
  Caption = 'Espelho MFD'
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnActivate = FormActivate
  PixelsPerInch = 96
  TextHeight = 13
  object GroupBox1: TGroupBox
    Left = 0
    Top = 0
    Width = 359
    Height = 65
    Align = alTop
    Caption = 'Sele'#231#227'o '
    TabOrder = 0
    object RB_Data: TRadioButton
      Left = 80
      Top = 24
      Width = 73
      Height = 17
      Caption = 'DATA'
      Checked = True
      TabOrder = 0
      TabStop = True
      OnClick = RB_DataClick
    end
    object RB_COO: TRadioButton
      Left = 208
      Top = 24
      Width = 73
      Height = 17
      Caption = 'COO'
      TabOrder = 1
      OnClick = RB_COOClick
    end
  end
  object GroupBox2: TGroupBox
    Left = 0
    Top = 65
    Width = 359
    Height = 96
    Align = alTop
    Caption = 'Per'#237'odo'
    TabOrder = 1
    object Label1: TLabel
      Left = 56
      Top = 24
      Width = 27
      Height = 13
      Caption = 'In'#237'cio'
    end
    object Label2: TLabel
      Left = 67
      Top = 56
      Width = 16
      Height = 13
      Caption = 'Fim'
    end
    object MaskEdit1: TMaskEdit
      Left = 88
      Top = 24
      Width = 120
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 0
      Text = '  /  /    '
      OnExit = MaskEdit1Exit
      OnKeyDown = MaskEdit1KeyDown
    end
    object MaskEdit2: TMaskEdit
      Left = 88
      Top = 56
      Width = 120
      Height = 21
      EditMask = '99/99/9999;1;_'
      MaxLength = 10
      TabOrder = 1
      Text = '  /  /    '
      OnExit = MaskEdit2Exit
      OnKeyDown = MaskEdit2KeyDown
    end
  end
  object Bt1: TButton
    Left = 16
    Top = 184
    Width = 155
    Height = 25
    Caption = 'Arquivo Eletr'#244'nico Espelho'
    TabOrder = 2
    OnClick = Bt1Click
  end
  object BT4: TButton
    Left = 176
    Top = 184
    Width = 155
    Height = 25
    Caption = 'VOLTAR'
    TabOrder = 3
    OnClick = BT4Click
  end
  object StatusBar1: TStatusBar
    Left = 0
    Top = 238
    Width = 359
    Height = 19
    Panels = <
      item
        Width = 50
      end>
    SimplePanel = False
  end
end
