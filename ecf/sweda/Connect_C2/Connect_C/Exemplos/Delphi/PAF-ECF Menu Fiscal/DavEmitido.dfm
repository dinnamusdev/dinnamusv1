object FormDAV: TFormDAV
  Left = 295
  Top = 114
  Width = 266
  Height = 234
  Caption = 'DAV Emitidos'
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object BT1: TButton
    Left = 16
    Top = 16
    Width = 225
    Height = 41
    Caption = 'Relat'#243'rio Gerencial DAV Emitidos'
    TabOrder = 0
    OnClick = BT1Click
  end
  object BT2: TButton
    Left = 16
    Top = 72
    Width = 225
    Height = 41
    Caption = 'Arquivo TXT, conforme ANEXO III'
    TabOrder = 1
    OnClick = BT2Click
  end
  object BT3: TButton
    Left = 16
    Top = 128
    Width = 225
    Height = 41
    Caption = 'VOLTAR'
    TabOrder = 2
    OnClick = BT3Click
  end
  object StatusBar1: TStatusBar
    Left = 0
    Top = 181
    Width = 258
    Height = 19
    Panels = <
      item
        Width = 50
      end>
    SimplePanel = False
  end
end
