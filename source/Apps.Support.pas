unit Apps.Support;

{
    Apps4pas

    Supporting classes and functions from other projects (capsulates helper units)
}

interface

uses
    System.SysUtils,
    MvBase.Lib,
    Mv.StringListIntf;      //we must not expose MvBase.StringList

type
    IStringList = Mv.StringListIntf.IStringList;

const
    Cat: function(const AStr1, AStr2, AConcatenator: string): string
      = MvBase.Lib.Cat;
    ECat: function (const AStr1, AStr2: string; AConcatenator: string = ''): string
      = MvBase.Lib.ECat;
    HexToBytes: function (AValue: string): TBytes
      = MvBase.Lib.HexToBytes;



implementation


end.
