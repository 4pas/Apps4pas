unit Apps.Base;

{
    Apps4pas

    Base classes
}

interface

uses
    System.SysUtils,
    Apps.Support;

type
    EAppsException = class(Exception)
    public
        const UNKNOWN = $00000000;
        const NOT_AVAILABLE = $71C30001;        //eg not installed
        const CANNOT_CONNECT = $71C30002;       //for instance RPC server not available
        const NO_DOCUMENT = $71C30003;          //No document available
    private
        FOleClassName: string;
        FErrorCode: Integer;
    protected
        function GetErrMsgForCode(OurErrorCode: Integer): string;
    public
        constructor Create(AOurErrorCode: Integer; AOleClassName: string; AErrorMessageAddon: string = '');
    public
        class procedure RaiseForKnownExceptions(E: Exception; AOleClassName: string;
          AErrorCodeForUnknownExceptions: Integer = UNKNOWN);
        property ErrorCode: Integer read FErrorCode;
    end;

    IStringList = Apps.Support.IStringList;     //TIStringList is there

const
    SHOW_YES = True;
    SHOW_NO = False;
    FORCE_YES = True;
    FORCE_NO = False;

implementation

uses
    System.Variants,
    System.Win.ComObj;


{! The exception is defined by AOurErrorCode @see GetErrMsgForCode
   @param AErrorMessagePrefix is added to the error message if not empty
------------------------------------------------------------------------------------------------------------------}
constructor EAppsException.Create(AOurErrorCode: Integer; AOleClassName: string; AErrorMessageAddon: string = '');
var
    ErrMsg: string;
begin
    FOleClassName := AOleClassName;
    FErrorCode := AOurErrorCode;
    if (AOurErrorCode = EAppsException.UNKNOWN) and not AErrorMessageAddon.IsEmpty then
      ErrMsg := AErrorMessageAddon
    else begin
        ErrMsg := GetErrMsgForCode(AOurErrorCode);
        if not AErrorMessageAddon.IsEmpty then
          ErrMsg := ErrMsg + #13#10 + AErrorMessageAddon;
    end;
    inherited Create(ErrMsg);
end;

{! Translate error code
------------------------------------------------------------------------------------------------------------------}
function EAppsException.GetErrMsgForCode(OurErrorCode: Integer): string;
begin
    case OurErrorCode of
        EAppsException.NOT_AVAILABLE:
            Result := Format('Automatable application is not installed on this computer (%s).', [FOleClassName]);
        EAppsException.CANNOT_CONNECT:
            Result := Format('Cannot connect with application (%s).', [FOleClassName]);
        EAppsException.NO_DOCUMENT:
            Result := 'Operation is not possible. The document is not available anymore.';
        else
            begin
                Result := 'An unidentified error occurred: ' + Self.Classname + ': ' + FOleClassName;
                Assert(OurErrorCode = EAppsException.UNKNOWN);
            end;
    end;
end;


{ This can be used in an exception handler to catch known exceptions
  @param AErrorCodeForUnknownExceptions forces to throw an exception for other unknown exceptions
------------------------------------------------------------------------------------------------------------------}
class procedure EAppsException.RaiseForKnownExceptions(E: Exception; AOleClassName: string;
  AErrorCodeForUnknownExceptions: Integer = EAppsException.UNKNOWN);
const
    ERR_INVALID_CLASS_STRING: HRESULT = HRESULT($800401F3);
begin
    if E is EOleSysError then
    begin
        if (E as EOleSysError).ErrorCode = ERR_INVALID_CLASS_STRING then
          //our error message is ignored in TApplication.ShowException with this construct:
          //Exception.RaiseOuterException(EAppsException.Create(EAppsException.NOT_AVAILABLE, AOleClassName));
          raise EAppsException.Create(EAppsException.NOT_AVAILABLE, AOleClassName);
    end
    //Throw error for unknown exceptions if AErrorCodeForUnknownExceptions is specified
    else if not (E is EAppsException) and (AErrorCodeForUnknownExceptions <> EAppsException.UNKNOWN) then
      raise EAppsException.Create(AErrorCodeForUnknownExceptions, AOleClassName, E.Message + '(' + E.ClassName + ')');
end;



end.
