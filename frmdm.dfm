object DMfrm: TDMfrm
  OnCreate = DataModuleCreate
  Height = 306
  Width = 606
  PixelsPerInch = 144
  object ADOConnection: TADOConnection
    ConnectionString = 
      'Provider=SQLNCLI11.1;Integrated Security=SSPI;Persist Security I' +
      'nfo=False;User ID="";Initial Catalog=Schuster;Data Source=Ryzen;' +
      'Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096' +
      ';Workstation ID=HEINZELMANN;Initial File Name="";Use Encryption ' +
      'for Data=False;Tag with column collation when possible=False;MAR' +
      'S Connection=False;DataTypeCompatibility=0;Trust Server Certific' +
      'ate=False;Application Intent=READWRITE;'
    ConnectionTimeout = 10
    DefaultDatabase = 'Schuster'
    IsolationLevel = ilReadCommitted
    LoginPrompt = False
    Provider = 'SQLNCLI11.1'
    Left = 63
    Top = 36
  end
  object ADOCommand: TADOCommand
    Connection = ADOConnection
    Parameters = <>
    Left = 176
    Top = 20
  end
end
