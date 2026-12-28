object Sintegra2004: TSintegra2004
  Left = 266
  Top = 191
  Width = 650
  Height = 505
  Caption = 'Arquivo Sintegra 2004'
  Color = clBtnFace
  Font.Charset = DEFAULT_CHARSET
  Font.Color = clWindowText
  Font.Height = -11
  Font.Name = 'MS Sans Serif'
  Font.Style = []
  OldCreateOrder = False
  PixelsPerInch = 96
  TextHeight = 13
  object Label1: TLabel
    Left = 16
    Top = 8
    Width = 39
    Height = 13
    Caption = 'Arquivo:'
  end
  object Label2: TLabel
    Left = 16
    Top = 46
    Width = 58
    Height = 13
    Caption = 'Faixa Inicial:'
  end
  object Label14: TLabel
    Left = 136
    Top = 48
    Width = 40
    Height = 13
    Caption = '(DDMM)'
  end
  object Label3: TLabel
    Left = 17
    Top = 78
    Width = 22
    Height = 13
    Caption = 'Ano:'
  end
  object Label15: TLabel
    Left = 128
    Top = 79
    Width = 34
    Height = 13
    Caption = '(AAAA)'
  end
  object Label4: TLabel
    Left = 16
    Top = 106
    Width = 66
    Height = 13
    Caption = 'Raz'#227'o Social:'
  end
  object Label5: TLabel
    Left = 16
    Top = 138
    Width = 49
    Height = 13
    Caption = 'Endere'#231'o:'
  end
  object Label6: TLabel
    Left = 16
    Top = 171
    Width = 40
    Height = 13
    Caption = 'N'#250'mero:'
  end
  object Label7: TLabel
    Left = 16
    Top = 204
    Width = 67
    Height = 13
    Caption = 'Complemento:'
  end
  object Label8: TLabel
    Left = 16
    Top = 236
    Width = 30
    Height = 13
    Caption = 'Bairro:'
  end
  object Label9: TLabel
    Left = 16
    Top = 269
    Width = 36
    Height = 13
    Caption = 'Cidade:'
  end
  object Label10: TLabel
    Left = 16
    Top = 302
    Width = 24
    Height = 13
    Caption = 'CEP:'
  end
  object Label11: TLabel
    Left = 16
    Top = 334
    Width = 45
    Height = 13
    Caption = 'Telefone:'
  end
  object Label12: TLabel
    Left = 16
    Top = 367
    Width = 20
    Height = 13
    Caption = 'Fax:'
  end
  object Label13: TLabel
    Left = 16
    Top = 400
    Width = 40
    Height = 13
    Caption = 'Contato:'
  end
  object Label16: TLabel
    Left = 200
    Top = 47
    Width = 53
    Height = 13
    Caption = 'Faixa Final:'
  end
  object Label17: TLabel
    Left = 320
    Top = 49
    Width = 40
    Height = 13
    Caption = '(DDMM)'
  end
  object Label18: TLabel
    Left = 312
    Top = 80
    Width = 34
    Height = 13
    Caption = '(AAAA)'
  end
  object Label19: TLabel
    Left = 201
    Top = 79
    Width = 22
    Height = 13
    Caption = 'Ano:'
  end
  object Estado: TLabel
    Left = 253
    Top = 272
    Width = 36
    Height = 13
    Caption = 'Estado:'
  end
  object Edit1: TEdit
    Left = 80
    Top = 8
    Width = 317
    Height = 21
    TabOrder = 0
    Text = 'C:\SWEDA\SINTEGRA.TXT'
  end
  object MaskEdit1: TMaskEdit
    Left = 80
    Top = 40
    Width = 49
    Height = 21
    EditMask = '!99/00;1;_'
    MaxLength = 5
    TabOrder = 1
    Text = '  /  '
  end
  object MaskEdit2: TMaskEdit
    Left = 80
    Top = 72
    Width = 31
    Height = 21
    EditMask = '9999;1;_'
    MaxLength = 4
    TabOrder = 2
    Text = '    '
  end
  object Edit2: TEdit
    Left = 88
    Top = 104
    Width = 319
    Height = 21
    MaxLength = 35
    TabOrder = 3
    Text = 'SWEDA INFORMATICA LTDA'
  end
  object Edit3: TEdit
    Left = 72
    Top = 136
    Width = 335
    Height = 21
    MaxLength = 34
    TabOrder = 4
    Text = 'RUA DONA BRIGIDA'
  end
  object Edit4: TEdit
    Left = 72
    Top = 168
    Width = 111
    Height = 21
    MaxLength = 5
    TabOrder = 5
    Text = '713'
  end
  object Edit5: TEdit
    Left = 96
    Top = 200
    Width = 255
    Height = 21
    MaxLength = 22
    TabOrder = 6
    Text = ' '
  end
  object Edit6: TEdit
    Left = 56
    Top = 232
    Width = 191
    Height = 21
    MaxLength = 15
    TabOrder = 7
    Text = 'VILA MARIANA'
  end
  object Edit7: TEdit
    Left = 56
    Top = 264
    Width = 191
    Height = 21
    MaxLength = 30
    TabOrder = 8
    Text = 'SAO PAULO SP'
  end
  object MaskEdit3: TMaskEdit
    Left = 56
    Top = 296
    Width = 110
    Height = 21
    EditMask = '00000\-999;1;_'
    MaxLength = 9
    TabOrder = 9
    Text = '04111-081'
  end
  object MaskEdit4: TMaskEdit
    Left = 71
    Top = 332
    Width = 109
    Height = 21
    EditMask = '!\(99\)0000-0000;1;_'
    MaxLength = 13
    TabOrder = 10
    Text = '(11)5574-5644'
  end
  object MaskEdit5: TMaskEdit
    Left = 46
    Top = 365
    Width = 113
    Height = 21
    EditMask = '!\(99\)0000-0000;1;_'
    MaxLength = 13
    TabOrder = 11
    Text = '(11)5572-4799'
  end
  object Edit8: TEdit
    Left = 64
    Top = 400
    Width = 273
    Height = 21
    TabOrder = 12
    Text = 'Nome do Contato'
  end
  object MaskEdit6: TMaskEdit
    Left = 264
    Top = 41
    Width = 48
    Height = 21
    EditMask = '!99/00;1;_'
    MaxLength = 5
    TabOrder = 13
    Text = '  /  '
  end
  object MaskEdit7: TMaskEdit
    Left = 264
    Top = 73
    Width = 31
    Height = 21
    EditMask = '9999;1;_'
    MaxLength = 4
    TabOrder = 14
    Text = '    '
  end
  object BitBtn1: TBitBtn
    Left = 536
    Top = 384
    Width = 75
    Height = 25
    TabOrder = 15
    OnClick = BitBtn1Click
    Kind = bkOK
  end
  object Edit9: TEdit
    Left = 301
    Top = 267
    Width = 100
    Height = 21
    MaxLength = 30
    TabOrder = 16
    Text = 'SP'
  end
end
