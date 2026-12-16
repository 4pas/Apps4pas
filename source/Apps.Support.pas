unit Apps.Support;

{
    Apps4pas

    Supporting classes and functions from other projects (capsulates helper units)
}

interface

uses
    System.SysUtils,
    Mv.LibBase,
    Mv.StringList;

type
    IStringList = Mv.StringList.IStringList;
    TIStringList = Mv.StringList.TIStringList;

const
    Cat: function(const AStr1, AStr2, AConcatenator: string): string
      = Mv.LibBase.Cat;
    ECat: function (const AStr1, AStr2: string; AConcatenator: string = ''): string
      = Mv.LibBase.ECat;
    HexToBytes: function (AValue: string): TBytes
      = Mv.LibBase.HexToBytes;



implementation


end.
