unit dmWebModule;

interface

uses
  System.SysUtils, System.Classes, Web.HTTPApp;

type
  TWebModuleDM = class(TWebModule)
    procedure WebModule1DefaultHandlerAction(Sender: TObject; Request: TWebRequest; Response: TWebResponse; var Handled: Boolean);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  WebModuleClass: TComponentClass = TWebModuleDM;

procedure AddProtokoll(aText: String);

implementation

{%CLASSGROUP 'System.Classes.TPersistent'}

{$R *.dfm}


Uses
  System.JSON, Winapi.ActiveX, Strutils, frmDM;

procedure AddProtokoll(aText: String);
Const
  MaxZeilen = 1000;
Var
  F: TextFile;
begin
  CoInitialize(nil);
  // auf den Bildschirm
  Writeln(DateTimeToStr(Now) + ': ' + aText);

  // in die Protokolldatei
  AssignFile(F, ExtractFilePath(ParamStr(0)) + 'KissWebProtokoll.txt');
  if FileExists(ExtractFilePath(ParamStr(0)) + 'KissWebProtokoll.txt') then
    Append(F)
  else
    Rewrite(F);
  if aText = '' then
    Writeln(F, aText)
  else
    Writeln(F, DateToStr(Now) + ' ' + TimeToStr(Now) + '   ' + aText);
  CloseFile(F);

  CoUnInitialize;
end;

procedure TWebModuleDM.WebModule1DefaultHandlerAction(Sender: TObject; Request: TWebRequest; Response: TWebResponse; var Handled: Boolean);
Var
  Parts: TArray<string>;
  JobsiteId, SessionId, Kommando: String;

  procedure HandleInstruction;
  Const
    befSchusterID = 10561;
    befSelbstID = 49634;
  var
    jsInput,
      jsOutput, jsError: TJSONObject;
    jsParam, jsFields: TJSONObject;
    jsArr, jsArr2: tJsonArray;
    ProjektNr, ScheinNr, TourTyp, FährtFürSub: Integer;
    SQL: string;
    SubNr, Kennzeichen, BGSNummer, SubKuerzel: String;
    WiegeVorgangID: Integer;

    function ErrorMessage(ajsInput: TJSONObject; aFeld, aError: String): String;
    var
      ParamsObj, FieldObj, ErrObj, jsData: TJSONObject;
      FieldsArr: tJsonArray;
      I: Integer;
    begin
      jsData := ajsInput.GetValue<TJSONObject>('data');
      jsData.RemovePair('action');

      ParamsObj := jsData.GetValue<TJSONObject>('parameters');
      FieldsArr := ParamsObj.GetValue<tJsonArray>('fields');

      for I := 0 to FieldsArr.Count - 1 do
      begin
        // AddProtokoll('ErrorMessage in For-Schleife i=' + I.ToString);

        FieldObj := FieldsArr.Items[I] as TJSONObject;

        if FieldObj.GetValue<string>('key') = aFeld then
        begin
          AddProtokoll('ErrorMessage key gefunden: ' + aFeld);
          ErrObj := TJSONObject.Create;
          ErrObj.AddPair('message', aError);

          FieldObj.AddPair('error', ErrObj);
          Break;
        end;
      end;
      AddProtokoll('ErrorMessage Ergebnis: ' + jsData.ToJSON);

      Result := jsData.ToString;
    end;

    function TaraVerwiegungNötig: Boolean;
    begin
      Result := true; // mussn noch spezifiziert werden
    end;

    function JArr(const Values: array of string): tJsonArray;
    var
      S: string;
    begin
      Result := tJsonArray.Create;
      for S in Values do
        Result.Add(S);
    end;

  begin // HandleAction
    If Length(Parts) = 3 then // eine Session wird initiiert weil 4. Parameter fehlt!
    begin
      AddProtokoll('Session wird initiiert');

      If DP.ExecSkalar('Select Count(ID) from dbo.Wiegevorgang where JobsiteID=:J and SessionID=:S', [JobsiteId, SessionId]) = 0 then // sollte immer true sein, aber hängt von Optocycle ab
        DP.ExecSQLCmd('Insert into dbo.Wiegevorgang (JobsiteID,SessionID) values (:J,:S)', [JobsiteId, SessionId]);

      // erste Instruktion übermitteln
      Response.ContentType := 'application/json; charset=utf-8';
      Response.StatusCode := 200;

      jsOutput := TJSONObject.Create;
      jsOutput.AddPair('component', 'form');
      jsOutput.AddPair('instructionId', 'formInit');

      jsParam := TJSONObject.Create;
      jsParam.AddPair('title', 'Wiegescheindaten');
      // jsParam.AddPair('description', 'Geben sie die erforderlichen Daten ein zur Erstellung des Wiegeschscheins ein');

      jsArr := tJsonArray.Create;

      // Projekt

      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'Projekt')
        .AddPair('label', 'Projekt-Nr.')
        .AddPair('required', true)
        .AddPair('type', 'text')
        .AddPair('value', '')
        .AddPair('editable', true)
        );

      // Ü-Schein-Nr.
      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'ScheinNr')
        .AddPair('label', 'Übernahmeschein-Nr.')
        .AddPair('required', false)
        .AddPair('type', 'text')
        .AddPair('value', '')
        .AddPair('editable', true));

      // Begleitschein-/Registerbeleg-Nr.
      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'BGSNummer')
        .AddPair('label', 'Begleitschein-/Registerbeleg-Nr.')
        .AddPair('required', false)
        .AddPair('type', 'text')
        .AddPair('value', '')
        .AddPair('editable', true));

      // Kennzeichen
      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'Kennzeichen')
        .AddPair('label', 'Kennzeichen')
        .AddPair('required', true)
        .AddPair('type', 'text')
        .AddPair('value', '')
        .AddPair('editable', true));

      // TourTyp
      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'TourTyp')
        .AddPair('options', JArr(['Blasius Schuster', 'Subunternehmer', 'Selbstanlieferer/-abholer']))
        .AddPair('label', 'fährt für')
        .AddPair('required', true) // erzeugt JSON-Boolean: true
        .AddPair('type', 'select') // statt text
        .AddPair('value', '')
        .AddPair('editable', true) // ebenfalls korrektes JSON-Boolean
        );

      // Subunternehmer-Kürzel
      jsArr.Add(
        TJSONObject.Create
        .AddPair('key', 'Kuerzel')
        .AddPair('label', 'Sub-ID/Kürzel (nur ausfüllen bei Subunternehmer)')
        .AddPair('required', false)
        .AddPair('type', 'text')
        .AddPair('value', '')
        .AddPair('editable', true));

      jsParam.AddPair('fields', jsArr); // das Feld-Array

      jsOutput.AddPair('parameters', jsParam);

      Response.Content := jsOutput.ToJSON;
      AddProtokoll('Response.Content = ' + jsOutput.Format(2));
    end
    else
      If Length(Parts) = 4 then // das ist die Antwort von Optocycle mit den eingegebenen Daten, forminit ist der letzte Parameter
    begin
      AddProtokoll('Empfange Daten mit 4 Parametern, Instruction = ' + Parts[3] + ' und folgendem Inhalt: ' + Request.Content);
      If Parts[3] = 'forminit' then
        Try
          Response.ContentType := 'application/text; charset=utf-8';
          jsInput := TJSONObject.ParseJSONValue(Request.Content) as TJSONObject;
          If jsInput.FindValue('data').FindValue('action').Value = 'submit' then
          begin
            jsArr := jsInput.FindValue('data').FindValue('parameters').FindValue('fields') as tJsonArray;
            If Assigned(jsArr) then
            begin
              Try
                ProjektNr := jsArr[0].FindValue('value').Value.ToInteger; // 0 = Projekt
                If (ProjektNr >= 100_000) and (ProjektNr < 300_000) then
                begin
                  If DP.ExecSkalar('Select Count(ID) from Dispo.Ladung where Datum = Cast(GetDate() as Date) and ProjektNr = ' + ProjektNr.ToString) > 0 then // gibt es mindestens eine Tour heute
                  begin
                    Kennzeichen := jsArr[3].FindValue('value').Value; // 3 = Kennzeichen
                    If jsArr[4].FindValue('value').Value = 'Blasius Schuster' then // 4 = Tourtyp
                    begin
                      TourTyp := 0;
                      FährtFürSub := befSchusterID;
                    end
                    else
                      If jsArr[4].FindValue('value').Value = 'Subunternehmer' then
                      TourTyp := 1
                    else // muss es Selbstanlieferer/-abholer sein
                    begin
                      TourTyp := 2; // Selbstanlieferer/-abholer = Selbstbeförderer
                      FährtFürSub := befSelbstID; // = Anlieferung Fremdunternehmer als Dummy einsetzen
                    end;

                    If (TourTyp = 0) and // Schuster-Fahrzeug, das Kennzeichen muss passen
                      (DP.ExecSkalar('Select Count(ID) from Dispo.Fahrzeug where KfzKennzeichen=' + QuotedStr(Kennzeichen)) = 0) then
                      Response.Content := ErrorMessage(jsInput, 'Projekt', 'Dieses Kennzeichen ist nicht bekannt!')
                    else // Tourtyp 1 oder 2
                    begin
                      SubKuerzel := jsArr[5].FindValue('value').Value; // 5 = Kürzel

                      // Sub-Kürzel prüfen bei TourTyp 1
                      If (TourTyp = 1) and ((SubKuerzel = '') or (DP.ExecSkalar('Select Count(ID) from Adressen.Adressen where SubKuerzel=:K', [jsArr.FindValue('Kuerzel').Value]) = 0)) then
                        Response.Content := ErrorMessage(jsInput, 'Kennzeichen',
                          Ifthen(SubKuerzel = '', 'Das Subunternehmer-ID/Kürzel muss eingegeben werden', 'Das Subunternehmer-ID/Kürzel nicht bekannt!'))

                      else // alles passt, zwischenspeichern
                      begin
                        If jsArr[1].FindValue('value').Value > '' then // 1 = Scheinnr
                          ScheinNr := jsArr[1].FindValue('value').Value.ToInteger
                        else
                          ScheinNr := 0;

                        BGSNummer := jsArr[2].FindValue('value').Value; // 2 = BGSNummer

                        If TourTyp = 1 then // = Subunternehmer -> FährtFürSub ermitteln (FährtFürSub wurde für Typ 0 und 2 bereits besetzt)
                          FährtFürSub := DP.ExecSkalar('Select ID from Adressen.Adressen where SubKuerzel=:SK', [SubKuerzel]);

                        SQL := 'Update dbo.Wiegevorgang set ProjektNr=:PNr,ScheinNr=' + Ifthen(ScheinNr = 0, 'null', ScheinNr.ToString) +
                          ',Kennzeichen=:Kz,TourTyp=:TT,BGSNummer=' + Ifthen(BGSNummer > '', QuotedStr(BGSNummer), 'null') + ',FährtFürSub=:FFS where JobsiteID=:JSID and SessionID=:SID';
                        Try
                          DP.ExecSQLCmd(SQL, [ProjektNr, Kennzeichen, TourTyp, FährtFürSub, JobsiteId, SessionId]);
                        except
                          on e: Exception do
                            AddProtokoll(e.Message);
                        end;

                        // nächste Aktion bestimmen: Fahrzeug mit Input-Projekt muss nun gewogen werden
                        If ProjektNr div 100000 = 1 then // Input-Projekt -> Brutto-Verwiegung, abladen in der Anlage, event. Tara-Verwiegung
                          Response.Content :=
                            '{"component": "task","instructionId": "Bruttoverwiegung","parameters": {"description": "Lassen sie ihr beladenes Fahrzeug verwiegen",' +
                            '"key": "WiegungBrutto", "error": null}}'
                        else // ist es ein Output-Projekt -> event. Tara-Verwiegung und dann Laden in der Anlage, Brutto-Verwiegung
                          If TaraVerwiegungNötig then
                            Response.Content :=
                              '{"component": "task","instructionId": "Taraverwiegung","parameters": {"description": "Lassen sie ihr leeres Fahrzeug verwiegen",' +
                              '"key": "WiegungTara", "error": null}}'
                          else // Gewicht des Fahrzeugs ist bekannt und muss nicht Tara-verwogen werden -> Material laden
                            Response.Content :=
                              '{"component": "task","instructionId": "Laden>","parameters": {"description": "Fahren sie in die Anlage und nehmen sie das Material auf. ' +
                              'Fahren Sie anschließend auf die Waage.",' +
                              '"key": "Laden", "error": null}}'

                      end;
                    end;
                  end
                  else
                    Response.Content := ErrorMessage(jsInput, 'Projekt', 'Zu dieser Projekt-Nr. gibt es heute keinen Dispo-Auftrag!');
                end
                else
                  Response.Content := ErrorMessage(jsInput, 'Projekt', 'Projekt-Nr. muss eine Zahl zwischen 100000 und 299999 sein!');
              except
                Response.Content := ErrorMessage(jsInput, 'Projekt', 'Projekt-Nr. muss eine Zahl sein!');
              End;
              AddProtokoll('Response.Content = ' + Response.Content);
            end;
          end;
        except
          AddProtokoll('Fehler bei Rückantwort: ');
          Response.ContentType := 'application/text; charset=utf-8';
          Response.StatusCode := 401;
          Response.Content := 'Fehler bei Rückantwort';
        end
      else
        If Parts[3] = 'Bruttoverwiegung' then
      begin // Gewicht ermitteln, Wiegefeld-Datensatz aus dbo.Wiegevorgang und Brutto- und Nettogewicht füllen, speichern, PDF-erzeugen und vom Fahrer signieren lassen
      end
      else
        If Parts[3] = 'Taraverwiegung' then
      begin // Gewicht ermitteln, Wiegefeld-Datensatz aus dbo.Wiegevorgang und Tara-Gewicht füllen, speichern, PDF-erzeugen und vom Fahrer signieren lassen
      end;
    end

    else // sollte nicht vorkommen
    begin
      AddProtokoll('Fehlerhafte Anfrage: ');
      Response.ContentType := 'application/text; charset=utf-8';
      Response.StatusCode := 400;
      Response.Content := 'Fehlerhafte Anfrage';
    end;
  end; // HandleAction

begin
  Handled := true;
  if Request.Method = 'POST' then
  begin
    AddProtokoll(Request.Method + ': ' + Request.PathInfo);

    Parts := Request.PathInfo.Split(['/'], TStringSplitOptions.ExcludeEmpty);

    if Length(Parts) >= 3 then
    begin
      JobsiteId := Parts[0]; // 12345
      SessionId := Parts[1]; // ABCDEF
      Kommando := Parts[2]; // müsste "instruction" sein
      if Kommando = 'instruction' then
        HandleInstruction;
    end;
  end
  else
  begin
    AddProtokoll(Request.Method + ': ' + Request.PathInfo);

    Response.StatusCode := 201;
    Response.ContentType := 'application/json; charset=utf-8';
    Response.Content := '{"status":"KissSQL-WebServer gestartet"}';
  end;
end;

end.
