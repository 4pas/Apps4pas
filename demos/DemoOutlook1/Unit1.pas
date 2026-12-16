unit Unit1;

interface

uses
    Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
    Vcl.Controls, Vcl.Forms, Vcl.Dialogs, Vcl.StdCtrls, Vcl.ExtCtrls,
    Apps.Calendar,
    Apps.CalendarOutlook;


type
    TFormDemo1 = class(TForm)
    GroupBoxOutlook: TGroupBox;
    ButtonTest: TButton;
    ButtonVersion: TButton;
    ButtonCount: TButton;
    ButtonExport: TButton;
    Memo1: TMemo;
    GroupBoxSettings: TGroupBox;
    RadioGroupDriver: TRadioGroup;
    CheckBoxShowApp: TCheckBox;
    ButtonCalendars: TButton;
    procedure ButtonTestClick(Sender: TObject);
    procedure ButtonVersionClick(Sender: TObject);
    procedure ButtonCountClick(Sender: TObject);
    procedure ButtonExportClick(Sender: TObject);
    procedure ButtonCalendarsClick(Sender: TObject);
    private
        FApp: ICalendarApp;
        function GetDriverClass(): TICalendarAppClass;
        function ConnectToApp(): ICalendarApp;
        procedure PrintCalendar(ACalendar: ICalendar);
    public
    end;

var
  FormDemo1: TFormDemo1;

implementation

uses
    Apps.Utils,
    Apps.Support;

{$R *.dfm}


function TFormDemo1.GetDriverClass(): TICalendarAppClass;
begin
    case RadioGroupDriver.ItemIndex of
        0: Result := TIOutlookCalendarApp;
        else
          raise Exception.Create('Unknown driver');
    end;
end;


function TFormDemo1.ConnectToApp(): ICalendarApp;
var
    ShowApp: Boolean;
begin
    if not Assigned(FApp) then
    begin
        FApp := GetDriverClass().Create();
        try
            ShowApp := CheckBoxShowApp.Checked;
            FApp.Connect(ShowApp);
        except
            begin
                FApp := nil;
                raise;
            end;
        end;
    end;
    Result := FApp;
end;


procedure TFormDemo1.ButtonTestClick(Sender: TObject);
var
    App: ICalendarApp;
begin
    App := GetDriverClass().Create();   //check without connect
    ShowMessage(FormatInstalledAndRunning('Outlook', App.IsInstalled(), App.IsRunning()));
end;


procedure TFormDemo1.ButtonVersionClick(Sender: TObject);
begin
    ShowMessage(ConnectToApp().GetVersion());
end;

procedure TFormDemo1.ButtonCalendarsClick(Sender: TObject);
var
    App: ICalendarApp;
    Calendars: ICalendarList;
    I: Integer;
begin
    App := ConnectToApp();
    Calendars := App.Calendars;

    Memo1.Lines.BeginUpdate;
    try
        Memo1.Lines.Clear;
        Memo1.Lines.Add(Format('Found %d calendar(s):', [Calendars.Count]));
        Memo1.Lines.Add('----------------------');
        for I := 0 to Calendars.Count - 1 do
          Memo1.Lines.Add(Calendars[I].Name);
    finally
        Memo1.Lines.EndUpdate;
    end;
end;

procedure TFormDemo1.ButtonCountClick(Sender: TObject);
var
    App: ICalendarApp;
    Appointments: ICalAppmtList;
    Cals: ICalendarList;
    I: Integer;
    Total: Integer;
begin
    App := ConnectToApp();
    Cals := App.GetCalendars();
    Total := 0;

    Memo1.Lines.Clear;
    for I := 0 to Cals.Count - 1 do
    begin
        Appointments := Cals[I].GetAppointments();
        Memo1.Lines.Add(Format('%s: %d appointments', [Cals[I].Name, Appointments.Count]));
        Inc(Total, Appointments.Count);
    end;
    ShowMessage(Format('Total: %d appointments', [Total]));
end;

procedure TFormDemo1.ButtonExportClick(Sender: TObject);
var
    App: ICalendarApp;
    Cals: ICalendarList;
    I: Integer;
begin
    App := ConnectToApp();
    Cals := App.GetCalendars();

    Memo1.Lines.Clear;
    for I := 0 to Cals.Count - 1 do
      PrintCalendar(Cals[I]);
end;

procedure TFormDemo1.PrintCalendar(ACalendar: ICalendar);
var
    Appointments: ICalAppmtList;
    Appmt: ICalAppmt;
    I: Integer;
    S: string;
    Addon: string;
begin
    Appointments := ACalendar.GetAppointments();
    Memo1.Lines.BeginUpdate;
    try
        Memo1.Lines.Add(Format('Found %d appointments in ''%s'':', [Appointments.Count, ACalendar.Name]));
        Memo1.Lines.Add('----------------------');

        for I := 0 to Appointments.Count - 1 do
        begin
            Appmt := Appointments[I];
            S := '* ' + Appmt.ToString();
            Addon := ECat('Location: ', Appmt.Location);
            Addon := Cat(AddOn, ECat('ID: ', Appmt.GlobalId), ', ');
            S := S + '(' + Addon + ')';
            Memo1.Lines.Add(S);
        end;
    finally
        Memo1.Lines.EndUpdate;
    end;
end;



end.
