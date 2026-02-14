object DataModule2: TDataModule2
  Height = 750
  Width = 1000
  PixelsPerInch = 120
  object ADOConnection1: TADOConnection
    ConnectionString = 
      'Provider=SQLOLEDB.1;Password=dl380!2021;Persist Security Info=Tr' +
      'ue;User ID=sa;Initial Catalog=AGP_PROD;Data Source=192.168.1.251' +
      ';Use Procedure for Prepare=1;Auto Translate=True;Packet Size=409' +
      '6;Workstation ID=RAPIDEV-PC;Use Encryption for Data=False;Tag wi' +
      'th column collation when possible=False'
    LoginPrompt = False
    Provider = 'SQLOLEDB.1'
    Left = 40
    Top = 24
  end
  object ADOQuery_Production1: TADOQuery
    Connection = ADOConnection1
    CursorType = ctStatic
    Parameters = <>
    SQL.Strings = (
      
        'select * from Production left join production_complement on Prod' +
        'uction.attest =  production_complement.id_attest  where Cast(Dat' +
        'e_Expir as Date)=Cast(GetDate() AS DATE)'
      '')
    Left = 248
    Top = 24
  end
  object DataSource_Production1: TDataSource
    DataSet = ADOQuery_Production1
    Left = 248
    Top = 112
  end
  object ADOQuery_Temp: TADOQuery
    Connection = ADOConnection1
    CursorType = ctStatic
    Parameters = <>
    SQL.Strings = (
      'Select  top 1  * from production')
    Left = 432
    Top = 16
  end
  object ADOQueryFamille: TADOQuery
    Connection = ADOConnection1
    CursorType = ctStatic
    Parameters = <>
    SQL.Strings = (
      
        'select * from Production left join production_complement on Prod' +
        'uction.attest =  production_complement.id_attest  where Cast(Dat' +
        'e_Expir as Date)=Cast(GetDate() AS DATE)')
    Left = 248
    Top = 304
  end
  object DataSourceFamille: TDataSource
    DataSet = ADOQueryFamille
    Left = 400
    Top = 304
  end
end
