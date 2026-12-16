unit Apps.Calendar;

{
    Remote control of calendar application
}

interface

{
    Apps4pas

    Base class for calendar automation
}


uses
    Apps.Base,
    Apps.OleApp,
    Apps.Support;

type
    EAppsException = Apps.Base.EAppsException;


    /// Attendee of an appointment or recipient of an email
    IRecipient = interface
        function PropGetName: string;
        function PropGetEmail: string;
        property Name: string read PropGetName;
        property Email: string read PropGetEmail;
    end;

    IRecipientList = interface
        function Count(): Integer;
        function GetItem(AIndex: Integer): IRecipient;
        property Items[Index: Integer]: IRecipient read GetItem; default; // write Put;
    end;

    /// single appointment
    ICalAppmt = interface
        function ToString(): string;
        function GetAttendees(): IRecipientList;
        function PropGetStartTime: TDateTime;
        function PropGetEndTime: TDateTime;
        function PropGetBody: string;
        function PropGetSubject: string;
        function PropGetGlobalId: string;
        function PropGetUniqueGlobalId: string;
        function PropGetLocation: string;
        property StartTime: TDateTime read PropGetStartTime;
        property EndTime: TDateTime read PropGetEndTime;
        property Body: string read PropGetBody;
        property Subject: string read PropGetSubject;
        /// ID unique for this appointment (but not for recurring items) = GlobalAppointmentId in Outlook
        property GlobalId: string read PropGetGlobalId;
        /// Unique ID for every item (includes recurring items) = own format
        property UniqueGlobalId: string read PropGetUniqueGlobalId;
        property Location: string read PropGetLocation;
    end;


    /// list of appointments
    ICalAppmtList = interface
        function Count(): Integer;
        function GetItem(AIndex: Integer): ICalAppmt;
        property Items[Index: Integer]: ICalAppmt read GetItem; default; // write Put;
    end;

    /// calendar
    ICalendar = interface
        function GetName(): string;
        /// Gets the list of all appointments in this calendar
        function GetAppointments(): ICalAppmtList;
        /// Gets a filtered list of all appointments in this calendar
        function GetFilteredAppointments(AFrom: TDateTime; ATo: TDateTime;
          AIncludeRecurring: Boolean): ICalAppmtList;
        property Name: string read GetName;
    end;

    /// list of calendars
    ICalendarList = interface
        function Count(): Integer;
        function GetItem(AIndex: Integer): ICalendar;
        /// Return calendar by name. Empty AName returns default calendar
        function GetByName(AName: string): ICalendar;
        function GetNames(): IStringList;
        property Items[Index: Integer]: ICalendar read GetItem; default;
    end;

    /// App that represents a calendar (eg Outlook Calendar)
    ICalendarApp = interface(IOleApp)
        function GetCalendars(): ICalendarList;
        function GetDefaultCalendar(): ICalendar;
        property DefaultCalendar: ICalendar read GetDefaultCalendar;
        property Calendars: ICalendarList read GetCalendars;
        //function IsInstalled(): Boolean;  via IOleApp
    end;


    /// Base class for calendars
    TICalendarApp = class(TIOleApp, ICalendarApp)
    protected   //public via interface
        function GetCalendars(): ICalendarList; virtual; abstract;
        function GetDefaultCalendar(): ICalendar; virtual;
    end;

    TICalendarAppClass = class of TICalendarApp;

    /// Base functions
    TICalAppmt = class abstract(TInterfacedObject, ICalAppmt)
    public
        function ToString(): string; override;
    protected   //public via interface
        function GetAttendees(): IRecipientList; virtual; abstract;
        function PropGetStartTime: TDateTime; virtual; abstract;
        function PropGetEndTime: TDateTime; virtual; abstract;
        function PropGetBody: string; virtual; abstract;
        function PropGetSubject: string; virtual; abstract;
        function PropGetGlobalId: string; virtual; abstract;
        function PropGetUniqueGlobalId: string; virtual; abstract;
        function PropGetLocation: string; virtual; abstract;
    end;

const
    RECURRING_YES = True;
    RECURRING_NO = False;
    DESCENDING_YES = True;
    DESCENDING_NO = False;


implementation

uses
    System.SysUtils,
    System.DateUtils;

{ TICalendarApp }

// Fallback implementation: get first calendar or throw exception
function TICalendarApp.GetDefaultCalendar(): ICalendar;
var
    Cals: ICalendarList;
begin
    Cals := GetCalendars;
    if Cals.Count = 0 then
      raise Exception.Create('No calendars found')
    else
      Result := Cals[0];
end;


{ TICalAppmt }

function TICalAppmt.ToString: string;
var
    Dat: TDateTime;
begin
    Dat := DateOf(PropGetStartTime());
    if SameDate(Dat, DateOf(PropGetEndTime)) then
      Result := DateToStr(Dat) + ': ' + TimeToStr(PropGetStartTime()) + ' - ' + TimeToStr(PropGetEndTime())
    else
      Result := DateTimeToStr(PropGetStartTime()) + ' - ' + DateTimeToStr(PropGetEndTime());

    Result := Result + ': ' + PropGetSubject() + ': ' + PropGetBody();
end;

end.
