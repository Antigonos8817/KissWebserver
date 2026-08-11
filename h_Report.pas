unit h_Report;

interface

uses
  Windows, Messages, SysUtils, Variants,
  Classes, StrUtils, Graphics,
  Controls, Forms,  frxClass,
  DB, ADODB, frxDBSet,
  frxDesgn, frxRich, frxExportXLS, frxExportHTML, frxExportDOCX, frxExportODF,
  frxExportPDF, frxADOComponents, frxCross, frxBarcode,
  frxGradient, frxDCtrl, frxDMPExport, frxChBox, frxOLE,
  frxExportRTF, frxExportMail, frxExportBaseDialog, JvComponentBase, JvComputerInfoEx, frCoreClasses, frxADOQueryBuilder, frxExportBaseImageSettingsDialog;

type
  tFastReportFormatType = (frExpPDF, frExpWord, frExpExcel, frExpHTML, frExpRTF, frExpODT);

  TFastReport = class(TForm)
    frxReport: TfrxReport;
    frxDesigner: TfrxDesigner;
    frxRichObject: TfrxRichObject;
    frxPDFExport: TfrxPDFExport;
    frxODTExport: TfrxODTExport;
    frxDOCXExport: TfrxDOCXExport;
    frxHTMLExport: TfrxHTMLExport;
    frxXLSExport: TfrxXLSExport;
    frxADOComponents1: TfrxADOComponents;
    frxCrossObject1: TfrxCrossObject;
    frxOLEObject1: TfrxOLEObject;
    frxCheckBoxObject1: TfrxCheckBoxObject;
    frxDotMatrixExport1: TfrxDotMatrixExport;
    frxDialogControls1: TfrxDialogControls;
    frxGradientObject1: TfrxGradientObject;
    frxBarCodeObject1: TfrxBarCodeObject;
    frxRTFExport: TfrxRTFExport;
    frxMailExport: TfrxMailExport;
    procedure FormCreate(Sender: TObject);
  private
    { Private-Deklarationen }
    Plural: string;
    fAusgabeName: string;
    fProgramm: string;
    FID: Integer;
    fAusgabeVerzeichnis: string;
    FVorgangsArt: string;
    FFormat: tFastReportFormatType;
    FReport: string;
    fReportName: string;
    FIDListe: tList;
    FParameter: string;
    FAdressID: Integer;
    FVorschau: Boolean;
    fSprache: string;
    FDrucker: string;
    FFilter: string;
    fGetExportDateiName: string;
    fExport: Boolean;
    fParamListe: tStringList;
    FPFIdx: Integer;
    FSchachtIdx: Integer;
    FKopien: Integer;
    FSchachtIdx2: Integer;
    FZugFerd: Boolean;
    FZugFerdDatei: String;
    function GetAusgabeVerzeichnis: string;
    function GetSprache: string;
    procedure SetFormat(const Value: tFastReportFormatType);
    procedure SetID(const Value: Integer);
    procedure SetIDListe(const Value: tList);
    procedure SetParameter(const Value: string);
    procedure SetReport(const Value: string);
    procedure SetReportname(const Value: string);
    procedure SetSprache(const Value: string);
    procedure SetVorgangsArt(const Value: string);
    procedure SetVorschau(const Value: Boolean);
    procedure SetFilter(const Value: string);
    procedure SetParamListe(const Value: tStringList);
    function GetParamListe: tStringList;
    procedure SetDrucker(const Value: string);
    procedure SetPFIdx(const Value: Integer);
    procedure SetSchachtIdx(const Value: Integer);
    procedure SetKopien(const Value: Integer);
    procedure SetSchachtIdx2(const Value: Integer);
    procedure SetZugFerd(const Value: Boolean);
    procedure SetZugFerdDatei(const Value: String);
  protected
    ReportAuswahlPFIdx, AuswahlDSIdx, AuswahlDSIdx2: Integer;
  public
    { Public-Deklarationen }
    ExportDateiNichtZeigen: Boolean;
    Nummer: string;
    ReportListe: tStringList;
    AdressIDListe: tList;
    // enthält die LinkIDs zu den Adressen falls mit IDListe gearbeitet wird
    procedure Init; // !!7.6.17: auf Standardwerte zurücksetzen u.a. wegen Export = TRUE
    procedure Erzeugen; // : Boolean;
    procedure SetzeParameter(aParameter: string; aValue: Variant);
    procedure VerbindungAktualisieren;
  published
    property VorgangsArt: string read FVorgangsArt write SetVorgangsArt;
    property AusgabeVerzeichnis: string read GetAusgabeVerzeichnis write fAusgabeVerzeichnis;
    property AusgabeName: string read fAusgabeName write fAusgabeName;
    property Export: Boolean read fExport write fExport;
    property Format: tFastReportFormatType read FFormat write SetFormat;
    property Parameter: string read FParameter write SetParameter;
    property ID: Integer read FID write SetID;
    property IDListe: tList read FIDListe write SetIDListe;
    // wird i.d.R. mit SelectedList besetzt und darf nicht freigegeben werden
    property ParamListe: tStringList read GetParamListe write SetParamListe;
    property AdressID: Integer read FAdressID write FAdressID;
    // dient nur zur richtigen Ablage in dbo.Dokumente
    property Report: string read FReport write SetReport;
    property Vorschau: Boolean read FVorschau write SetVorschau;
    property Sprache: string read GetSprache write SetSprache;
    property Programm: string read fProgramm write fProgramm;
    property Reportname: string read fReportName write SetReportname;
    property Drucker: string read FDrucker write SetDrucker;
    property Filter: string read FFilter write SetFilter;
    property ExportDateiName: string read fGetExportDateiName write fGetExportDateiName;
    property PFIdx: Integer read FPFIdx write SetPFIdx;
    property SchachtIdx: Integer read FSchachtIdx write SetSchachtIdx;
    property SchachtIdx2: Integer read FSchachtIdx2 write SetSchachtIdx2;
    property Kopien: Integer read FKopien write SetKopien;
    property ZugFerd: Boolean read FZugFerd write SetZugFerd;
    property ZugFerdDatei: String read FZugFerdDatei write SetZugFerdDatei;
  end;

var
  FastReport, FRBeleg: TFastReport;

implementation

uses
  frxExportPDFHelpers, IniFiles, ShellApi, Math, JvSimpleXml, h_Konstanten,dmWebModule;

{$R *.dfm}
{ tKissFastReport }

procedure TFastReport.SetDrucker(const Value: string);
begin
  FDrucker := Value;
  frxReport.PrintOptions.Printer := FDrucker;
end;

procedure TFastReport.SetFormat(const Value: tFastReportFormatType);
begin
  FFormat := Value;
end;

procedure TFastReport.SetID(const Value: Integer);
begin
  FID := Value;

  if Parameter = '' then // standardmäßig auf ID setzen
  begin
    // MessageDlg('Parameter nicht gesetzt, verwende ID als Parameter! Bitte in Reporteinstellungen korrigieren', mtWarning,[mbOK], 0);
    Parameter := 'ID';
  end;

  frxReport.Variables.Variables[Parameter] := Value;
end;

procedure TFastReport.SetIDListe(const Value: tList);
begin
  FIDListe := Value;
  if Assigned(FIDListe) and (FIDListe.Count > 0) then
    // sonst wird in der Vorschau nach der ID gefragt, da diese nur 1 Report erzeugt (kein Multiselect)
    ID := Integer(FIDListe[0]);
end;

procedure TFastReport.SetKopien(const Value: Integer);
begin
  if Value > 0 then
    frxReport.PrintOptions.Copies := Value;
end;

procedure TFastReport.SetReport(const Value: string);
var
  RN: string;
begin
  if Pos('.fr3', Lowercase(Value)) = 0 then
    RN := RN + '.fr3';
  Reportname := RN;

  // Parameter:=HolePropStr('Parameter', Common.Reports.ReportXML(Value + '.fr3').Properties);
end;

procedure TFastReport.SetReportname(const Value: string);
begin
  fReportName := Value;
  // Parameter:=HolePropStr('Parameter', Common.Reports.ReportXML(RN).Properties);

  frxReport.LoadFromFile(Value);
  VerbindungAktualisieren;

  // Drucker:=HolePropStr('Drucker', Common.Reports.ReportXML(RN).Properties);

end { SetReportName };

procedure TFastReport.SetVorgangsArt(const Value: string);
begin
  FVorgangsArt := Value;
  if FVorgangsArt = 'Auftrag' then
    Plural := 'Aufträge'
  else if (Pos('ung', Lowercase(FVorgangsArt)) = Length(FVorgangsArt) - 2) or
    (Pos('ion', Lowercase(FVorgangsArt)) = Length(FVorgangsArt) - 2) then
    Plural := FVorgangsArt + 'en'
  else if Lowercase(FVorgangsArt) = 'zahlungsausgang' then
    Plural := 'Zahlungsausgänge'
  else if Lowercase(FVorgangsArt) = 'charge' then
    Plural := 'Chargen'
  else if Lowercase(FVorgangsArt) = 'dispo' then
    Plural := 'Dispo'
  else if Lowercase(FVorgangsArt) = 'flug' then
    Plural := 'FLUG'
  else
    Plural := FVorgangsArt + 'e';
end;

procedure TFastReport.SetVorschau(const Value: Boolean);
begin
  FVorschau := Value;
end;

procedure TFastReport.SetzeParameter(aParameter: string; aValue: Variant);
begin
  frxReport.Variables.Variables[aParameter] := aValue;
end;

procedure TFastReport.SetZugFerd(const Value: Boolean);
begin
  FZugFerd := Value;
end;

procedure TFastReport.SetZugFerdDatei(const Value: String);
begin
  FZugFerdDatei := Value;
end;

procedure TFastReport.VerbindungAktualisieren;
var
  DB: tfrxADODatabase;
  i: Integer;
  L: tList;
  S: String;
begin
  L := frxReport.AllObjects;
  for i := 0 to L.Count - 1 do
    if tfrxComponent(L[i]) is tfrxADODatabase then
    begin
      DB := tfrxADODatabase(L[i]);
      if Assigned(DB) then
      begin
        DB.Database.Close;
        S := 'Provider=' + IfThen(Provider = '', 'SQLOLEDB.1', Provider) +
          ';Persist Security Info=true;Current Language=German;Initial Catalog=' + Datendatei;

        If Benutzer = '' then // Windows-Authentifizierung
          S := S + ';Trusted_Connection=Yes;Integrated Security=SSPI'
        else
          S := S + ';User ID=' + Benutzer + ';Password=' + Passwort;
        S := S + ';Data Source=' + ServerName;
        DB.Database.ConnectionString := S;
        break;
      end;
    end;
end;

procedure TFastReport.SetSchachtIdx(const Value: Integer);
begin
  FSchachtIdx := Value;
end;

procedure TFastReport.SetSchachtIdx2(const Value: Integer);
begin
  FSchachtIdx2 := Value;
end;

procedure TFastReport.SetSprache(const Value: string);
begin
  fSprache := Value;
end;

procedure TFastReport.FormCreate(Sender: TObject);
Var
  IniF: tIniFile;
begin
  AdressIDListe := tList.Create;

  IniF := tIniFile.Create(IniPfad + sysIniName);
  ServerName := IniF.ReadString('ADOConnection', 'Server', 'localhost');
  Passwort := IniF.ReadString('ADOConnection', 'Passwort', 'RapidSQL');
  Benutzer := IniF.ReadString('ADOConnection', 'Benutzername', 'sa');
  Provider := IniF.ReadString('ADOConnection', 'Provider', 'SQLOLEDB.1');
  IniF.Free;

  frxReport.Clear;
end;

function TFastReport.GetAusgabeVerzeichnis: string;
begin
  if fAusgabeVerzeichnis = '' then
  begin
    Result := ArchivPfad;
    If Plural <> '' then
      Result := Result + Plural + '\';
  end
  else
    Result := fAusgabeVerzeichnis;
  CheckVerzeichnis(Result);
end;

function TFastReport.GetParamListe: tStringList;
begin
  if fParamListe = nil then
    fParamListe := tStringList.Create;
  Result := fParamListe;
end;

function TFastReport.GetSprache: string;
begin
  if fSprache = '' then
    Result := 'Deutsch'
  else
    Result := fSprache;
end;

procedure TFastReport.Init;
begin
  Export := FALSE;
  Format := frExpPDF;
  AusgabeVerzeichnis := '';
  AusgabeName := '';
  Sprache := 'Deutsch';
  Vorschau := TRUE;
  SchachtIdx := 0;
  SchachtIdx2 := 0;
  PFIdx := 0;
  Kopien := 1;
end;

procedure TFastReport.Erzeugen; // : Boolean;
var
  AusgabeAuf, LC: Integer;

  function HoleArchivVerzeichnis: string;
  var
    P: Integer;
  begin
    Result := AusgabeVerzeichnis; // ist der absolute Pfad
    P := Pos('\archiv\', Lowercase(Result));
    if P > 0 then // müsste immer klappen
      Result := Copy(Result, P + 1, 999); // ab archiv kopieren
  end;

  function HoleBeschreibung: string;
  var
    i, L: Integer;
    S: string;
  begin
    Result := VorgangsArt + ' ';
    S := AusgabeName;
    L := 0;
    for i := 1 to Length(S) do
      if S[i] in Zahlen then
      begin
        Inc(L);
        Result := Result + S[i];
      end
      else
        break;
    if L > 0 then
      Delete(S, 1, L);
    Result := Result + ' ';
    if Pos('.', S) > 0 then
      Delete(S, Pos('.', S), 99);
    Result := Result + S;
  end;

  function HoleDateiName(aFN: string): string;
  var
    P: Integer;
  begin
    P := Pos('archiv', Lowercase(aFN));
    if P > 0 then
      Result := Copy(aFN, P, 99)
    else
      Result := '<ungültiger Dateiname>';
  end;

  function ErzeugeReport(istErster, istLetzter: Boolean): Boolean;
  var
    j: Integer;
    geloescht: Boolean;
    FN: string;
    oExportfilter: TfrxCustomExportFilter;

  begin { ErzeugeReport }
    Result := TRUE;
    repeat
      for j := 0 to 2 do
        case AusgabeAuf and (1 shl j) of
          1: // falls Ausgabe = 0, dann Bildschirm nehmen
            begin // Vorschau
              frxReport.PrepareReport(istErster);
              // nur beim 1.Aufruf alte Reports löschen
              if istLetzter then
                frxReport.ShowPreparedReport;
            end;
          2:
            begin // Export
              case Format of
                frExpPDF:
                  oExportfilter := TfrxCustomExportFilter(frxPDFExport);
                frExpWord:
                  oExportfilter := TfrxCustomExportFilter(frxDOCXExport);
                frExpExcel:
                  oExportfilter := TfrxCustomExportFilter(frxXLSExport);
                frExpHTML:
                  oExportfilter := TfrxCustomExportFilter(frxHTMLExport);
                frExpRTF:
                  oExportfilter := TfrxCustomExportFilter(frxRTFExport);
                frExpODT:
                  oExportfilter := TfrxCustomExportFilter(frxODTExport);
              end;
              oExportfilter.ShowDialog := FALSE;

              //FN := AusgabeVerzeichnis + AusgabeName;
              FN:=oExportfilter.FileName;

              ExportDateiName := FN;
              if not FileExists(FN) or ArchivDateiUeberschreiben then
              begin
                geloescht := DeleteFile(FN);
                // gibt keinen Fehler falls Datei nicht existiert!
                if not geloescht and FileExists(FN) then
                  AddProtokoll('Datei "' + HoleDateiName(FN) + '" konnte nicht gelöscht werden!'#13 +
                    'Der Report kann nicht erzeugt werden.')
                else
                begin

                  // E-Rechnung
                  if ZugFerd then // derzeit werden nur Rechnungen im ZugFerd-Format erstellt
                  begin
                    frxPDFExport.PDFStandard := psPDFA_3a;
                    if FileExists(ZugFerdDatei) then
                      frxPDFExport.AddEmbeddedXML(ZugFerdDatei, 'X-Facture', Now, TFileStream.Create(ZugFerdDatei, fmShareDenyNone));
                    ZugFerd := FALSE; // gilt nur für diesen Report
                  end;
                  // ----------------------------------------------

                  //oExportfilter.FileName := FN;
                  frxReport.PrepareReport(TRUE);
                  if frxReport.Export(oExportfilter) then
                  begin
                    if AdressID > 0 then
                    begin
                      Result := TRUE;
                      // DokumentenEintrag;
                    end;
                    if not ExportDateiNichtZeigen
                    { and (AusgabeAuf and 7 = 2) } then
                      // nur ausgeben, wenn nur auf Datei ausgegeben werden soll
                      ShellExecute(Application.Handle, 'open', PCHAR(FN), nil, '', SW_SHOWNORMAL);
                  end { if Export };
                end { else };
              end { if not FileExists };
            end; // Export
          4:
            begin // Drucken oder DruckServer
              frxReport.PrintOptions.ShowDialog := FALSE;
              Result := frxReport.PrepareReport(TRUE) and frxReport.Print;
            end { Drucken };
        else
          Continue;
        end { Case };

      if Assigned(ReportListe) then
        if ReportListe.Count > 1 then
        begin
          ReportListe.Delete(0);
          Report := ReportListe[0];
          AusgabeName := '';
          // damit ein neuer Dateiname für Dateiausgabe erzeugt wird
        end
        else
          FreeAndNil(ReportListe);
    until ReportListe = nil;
  end { ErzeugeReport };

begin // Erzeugen
  frxReport.PrintOptions.ShowDialog := FALSE;

  if Assigned(IDListe) then // Parameter ist ID und Einträge kommen (wahrscheinlich) aus SelectedList
  begin
    for LC := 0 to IDListe.Count - 1 do
    begin
      ID := Integer(IDListe[LC]);
      if AdressIDListe.Count = IDListe.Count then
        AdressID := Integer(AdressIDListe[LC]);
      if not ErzeugeReport(LC = 0, LC = IDListe.Count - 1) then
        break;
    end; { For }
    IDListe := nil; // wird sonst nirgendwo gelöscht und führt zu Fehldrucken
    AdressIDListe.Clear;
  end
  else if ParamListe.Count > 0 then
  begin
    for LC := 0 to ParamListe.Count - 1 do
    begin
      SetzeParameter(Parameter, ParamListe[LC]);
      if not ErzeugeReport(LC = 0, LC = ParamListe.Count - 1) then
        break;
    end; { For }
    ParamListe.Clear;
  end
  else // nur 1 Report erzeugen
  begin
    if Export then
    begin
      AusgabeAuf := 2; // auf Datei
      Format := frExpPDF;
    end;

    ErzeugeReport(TRUE, TRUE);
  end;
end { Erzeugen };

procedure TFastReport.SetParameter(const Value: string);
begin
  FParameter := Value;
end;

procedure TFastReport.SetParamListe(const Value: tStringList);
begin
  fParamListe := Value;
end;

procedure TFastReport.SetPFIdx(const Value: Integer);
begin
  FPFIdx := Value;
  tfrxReportPage(frxReport.Pages[0]).PaperSize := FPFIdx;
end;

procedure TFastReport.SetFilter(const Value: string);
var
  i: Integer;
  L: tList;
  qry: tfrxADOQuery;
  S: string;
begin
  FFilter := Value;
  L := frxReport.AllObjects;
  for i := 0 to L.Count - 1 do
    if tfrxComponent(L[i]) is tfrxADOQuery then
    begin
      qry := tfrxADOQuery(L[i]);
      if Assigned(qry) then
      begin
        S := qry.SQL.Text;
        if Pos('<Filter>', S) > 0 then
          qry.SQL.Text := ReplaceStr(S, '<Filter>', FFilter);
        break;
      end;
    end;
end;

end.
