object DataModule3: TDataModule3
  Height = 750
  Width = 1000
  PixelsPerInch = 120
  object ADOConnection1: TADOConnection
    ConnectionString = 
      'Provider=SQLOLEDB.1;Password=dl380!2021;Persist Security Info=Tr' +
      'ue;User ID=sa;Initial Catalog=AGP_PS;Data Source=192.168.1.251'
    LoginPrompt = False
    Provider = 'SQLOLEDB.1'
    Left = 64
    Top = 48
  end
  object ADOQueryLogin: TADOQuery
    Connection = ADOConnection1
    CursorType = ctStatic
    Parameters = <>
    SQL.Strings = (
      'Select * from  _Connexion')
    Left = 56
    Top = 152
  end
  object DataSourceLogin: TDataSource
    DataSet = ADOQueryLogin
    Left = 40
    Top = 264
  end
end
