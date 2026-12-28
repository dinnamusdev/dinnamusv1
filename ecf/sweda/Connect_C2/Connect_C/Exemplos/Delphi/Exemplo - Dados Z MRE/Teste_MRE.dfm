object Form1: TForm1
  Left = 192
  Top = 114
  Width = 696
  Height = 480
  Caption = 'CAPTURA INFORMA'#199#213'ES DA RZ PARA GERA'#199#195'O DO MAPA RESUMO'
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  OnClose = FormClose
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 56
    Top = 220
    Width = 22
    Height = 13
    Caption = 'CRZ'
  end
  object Button1: TButton
    Left = 48
    Top = 24
    Width = 115
    Height = 41
    Caption = 'Abre Porta Serial'
    TabOrder = 0
    OnClick = Button1Click
  end
  object Button2: TButton
    Left = 48
    Top = 80
    Width = 115
    Height = 41
    Caption = 'Fecha Porta Serial'
    TabOrder = 1
    OnClick = Button2Click
  end
  object Memo1: TMemo
    Left = 200
    Top = 0
    Width = 488
    Height = 446
    Align = alRight
    TabOrder = 2
  end
  object Button3: TButton
    Left = 48
    Top = 248
    Width = 115
    Height = 41
    Caption = 'Dados Redu'#231#227'o Z'
    TabOrder = 3
    OnClick = Button3Click
  end
  object Edit1: TEdit
    Left = 96
    Top = 216
    Width = 65
    Height = 21
    TabOrder = 4
  end
end
