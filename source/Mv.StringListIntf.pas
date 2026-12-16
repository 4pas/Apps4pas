unit Mv.StringListIntf;

{
    IStringList - Interfaced access to TStringList

    Copyright (c) 2025 marvotron.de

    This code is licensed under the Mozilla Public License, version 2.0 (MPL 2.0).
    You may obtain a copy of the license at:
    https://opensource.org/licenses/MPL-2.0

    Inspired by
    http://www.dummzeuch.de/delphi/object_pascal_interfaces2/deutsch.html
}

interface

uses
    System.Classes,
    System.SysUtils;

type

    { Interface for StringList
    --------------------------------------------------------------------------------------------------------------}
    IStringList = interface
    ['{2764EDD4-1743-4D58-9554-60D75583E327}']
        function Add(const S: string): Integer;
        function AddObject(const S: string; AObject: TObject): Integer;
        procedure Append(const S: string);
        procedure AddStrings(Strings: TStrings);
        procedure Assign(Source: TPersistent);
        procedure BeginUpdate;
        procedure Clear;
        procedure Delete(Index: Integer);
        procedure EndUpdate;
        function Equals(Strings: TStrings): Boolean;
        procedure Exchange(Index1, Index2: Integer);
        function GetText: PChar;
        function IndexOf(const S: string): Integer;
        function IndexOfName(const Name: string): Integer;
        function IndexOfObject(AObject: TObject): Integer;
        procedure Insert(Index: Integer; const S: string);
        procedure InsertObject(Index: Integer; const S: string;
          AObject: TObject);
        procedure LoadFromFile(const FileName: string);
        procedure LoadFromStream(Stream: TStream);
        procedure Move(CurIndex, NewIndex: Integer);
        procedure SaveToFile(const FileName: string); overload;
        procedure SaveToFile(const FileName: string; Encoding: TEncoding); overload;
        procedure SaveToStream(Stream: TStream);
        procedure SetText(Text: PChar);
        //only Implementation of properties
        function Get(Index: Integer): string;
        function GetCapacity: Integer;
        function GetCount: Integer;
        function GetObject(Index: Integer): TObject;
        function GetTextStr: string;
        procedure Put(Index: Integer; const S: string);
        procedure PutObject(Index: Integer; AObject: TObject);
        procedure SetCapacity(NewCapacity: Integer);
        procedure SetTextStr(const Value: string);
        procedure SetUpdateState(Updating: Boolean);
        function GetCommaText: string;
        procedure SetCommaText(const Value: string);
        function GetDelimitedText: string;
        procedure SetDelimitedText(const Value: string);
        function GetDelimiter: Char;
        procedure SetDelimiter(const Value: Char);
        function GetName(Index: Integer): string;
        function GetValue(const Name: string): string;
        procedure SetValue(const Name, Value: string);
        function GetValueFromIndex(Index: Integer): string;
        procedure SetValueFromIndex(Index: Integer; const Value: string);
        function GetDuplicates: TDuplicates;
        procedure SetDuplicates(const Value: TDuplicates);
        function GetSorted: Boolean;
        procedure SetSorted(const Value: Boolean);
        function GetCaseSensitive: Boolean;
        procedure SetCaseSensitive(const Value: Boolean);
        function GetOwnsObjects: Boolean;
        procedure SetOwnsObjects(const Value: Boolean);
        function GetQuoteChar: Char;
        procedure SetQuoteChar(const Value: Char);

        //properties
        property Capacity: Integer read GetCapacity write SetCapacity;
        property CommaText: string read GetCommaText write SetCommaText;
        property Count: Integer read GetCount;
        property Names[Index: Integer]: string read GetName;
        property Objects[Index: Integer]: TObject read GetObject write PutObject;
        property Values[const Name: string]: string read GetValue write SetValue;
        property ValueFromIndex[Index: Integer]: string read GetValueFromIndex write SetValueFromIndex;
        property Strings[Index: Integer]: string read Get write Put; default;
        property Text: string read GetTextStr write SetTextStr;
        property Duplicates: TDuplicates read GetDuplicates write SetDuplicates;
        property Sorted: Boolean read GetSorted write SetSorted;
        property CaseSensitive: Boolean read GetCaseSensitive write SetCaseSensitive;
        property DelimitedText: string read GetDelimitedText write SetDelimitedText;
        property Delimiter: Char read GetDelimiter write SetDelimiter;
        property OwnsObjects: Boolean read GetOwnsObjects write SetOwnsObjects;
        property QuoteChar: Char read GetQuoteChar write SetQuoteChar;

        function GetEnumerator: TStringsEnumerator;

        //TODO: Delphi >XE2 supports OwnsObjects, this should be supported here as well

        //Native access
        function AsTStrings: TStrings;

        function AddNameValue(AName: string; AValue: string): Integer;
        function NamesAsIStringList: IStringList;
        function ValuesAsIStringList: IStringList;
        procedure AppendEach(sToAppend: string);
        procedure AddIStringList(Strings: IStringList); //error with AddStrings?
        function ToStringArray: TArray<string>;
    end;

implementation

end.
