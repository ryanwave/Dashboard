// DocHub sync — lists every Excel file under your Dashboard folder.
// Paste into Excel: Data > Get Data > From Other Sources > Blank Query > Advanced Editor.
// Name the query  DocHubSync  and load it to the sheet 'Sync Data', cell A1.
let
    // ---- settings -----------------------------------------------------------------
    // OneDrive / SharePoint folder address (as shown in the browser address bar) or a
    // local / synced folder path such as C:\Users\you\OneDrive - Company\Dashboard
    SourceFolder = "https://yourcompany-my.sharepoint.com/personal/your_name/Documents/Dashboard",
    // true = also read "Last Modified By" from inside each file (downloads each file)
    ReadEditedBy = true,

    // ---- where the files are ------------------------------------------------------
    IsWeb = Text.StartsWith(Text.Lower(SourceFolder), "http"),
    Parts = if IsWeb then Uri.Parts(SourceFolder) else null,
    // OneDrive web addresses look like .../my?id=%2Fpersonal%2F...%2FDashboard
    WebFolder = if not IsWeb then null
        else if Record.HasFields(Parts[Query], "id")
            then Parts[Scheme] & "://" & Parts[Host] & Record.Field(Parts[Query], "id")
            else Parts[Scheme] & "://" & Parts[Host] & Parts[Path],
    Sep = if IsWeb then "/" else "\",
    RootPath = if IsWeb then Text.TrimEnd(WebFolder, "/") & "/" else Text.TrimEnd(SourceFolder, "\") & "\",
    SiteUrl = Text.Combine(List.FirstN(Text.Split(RootPath, "/"), 5), "/"),
    AllFiles = if IsWeb then SharePoint.Files(SiteUrl, [ApiVersion = 15]) else Folder.Files(SourceFolder),

    // ---- keep Excel files below the root folder -----------------------------------
    ExcelFiles = Table.SelectRows(AllFiles, each
        Text.StartsWith(Text.Lower([Folder Path]), Text.Lower(RootPath))
        and List.Contains({".xlsx", ".xlsm", ".xls", ".xlsb"}, Text.Lower([Extension]))
        and not Text.StartsWith([Name], "~$")),
    WithRel = Table.AddColumn(ExcelFiles, "Rel", each
        List.Select(Text.Split(Text.Range([Folder Path], Text.Length(RootPath)), Sep), each _ <> "")),
    Visible = Table.SelectRows(WithRel, each
        not List.AnyTrue(List.Transform([Rel], each Text.StartsWith(_, ".")))),

    // ---- "Last Modified By" from docProps/core.xml inside the .xlsx (zip) ---------
    U16 = BinaryFormat.ByteOrder(BinaryFormat.UnsignedInteger16, ByteOrder.LittleEndian),
    U32 = BinaryFormat.ByteOrder(BinaryFormat.UnsignedInteger32, ByteOrder.LittleEndian),
    ZipHeader = BinaryFormat.Record([
        Version = U16, Flags = U16, Method = U16, Time = U16, Date = U16,
        Crc = U32, CompressedSize = U32, Size = U32, NameLength = U16, ExtraLength = U16]),
    ZipEntry = BinaryFormat.Choice(U32, (signature) =>
        if signature <> 67324752 then BinaryFormat.Record([Ok = BinaryFormat.Null])
        else BinaryFormat.Choice(ZipHeader, (h) => BinaryFormat.Record([
            Ok = BinaryFormat.Transform(BinaryFormat.Null, (x) => true),
            Name = BinaryFormat.Text(h[NameLength]),
            Extra = BinaryFormat.Binary(h[ExtraLength]),
            Data = BinaryFormat.Transform(BinaryFormat.Binary(h[CompressedSize]),
                (bytes) => [Method = h[Method], Bytes = bytes])]))),
    ZipEntries = BinaryFormat.List(ZipEntry, (e) => e[Ok] = true),
    LastModifiedBy = (file as binary) as nullable text =>
        try
            let
                Entries = List.Select(ZipEntries(file), (e) => e[Ok] = true and e[Name] = "docProps/core.xml"),
                Core = Entries{0}[Data],
                Xml = if Core[Method] = 8 then Binary.Decompress(Core[Bytes], Compression.Deflate) else Core[Bytes],
                Text0 = Text.FromBinary(Xml, TextEncoding.Utf8),
                Who = Text.BetweenDelimiters(Text0, "lastModifiedBy>", "<")
            in
                if Who = "" then null else Who
        otherwise null,

    // ---- output: one row per file (column order matters for the formulas) ---------
    Rows = List.Transform(Table.ToRecords(Visible), (r) =>
        let
            Rel = r[Rel],
            Model = if List.Count(Rel) > 0 then Rel{0} else "",
            Milestone = if List.Count(Rel) > 1 then Rel{1} else "",
            Variant = if List.Count(Rel) > 2 then Rel{2} else "",
            NameNoExt = Text.BeforeDelimiter(r[Name], ".", {0, RelativePosition.FromEnd}),
            Link = if IsWeb
                then Text.Replace(Text.Replace(r[Folder Path] & r[Name], " ", "%20"), "#", "%23")
                else r[Folder Path] & r[Name]
        in
            [
                Model = Model,
                Milestone = Milestone,
                Variant = Variant,
                Subfolder = Text.Combine(List.Skip(Rel, 3), "/"),
                #"File name" = r[Name],
                Document = NameNoExt,
                #"Last saved" = r[Date modified],
                #"Last saved by" = if ReadEditedBy and Text.Lower(r[Extension]) <> ".xls"
                    then LastModifiedBy(r[Content]) else null,
                Link = Link,
                Path = Text.Combine(Rel, "/"),
                #"Synced at" = DateTime.LocalNow(),
                Key = Model & "|" & Milestone & "|" & Variant & "|" & NameNoExt
            ]),
    Result = Table.FromRecords(Rows, type table [
        Model = text, Milestone = text, Variant = text, Subfolder = text, #"File name" = text,
        Document = text, #"Last saved" = datetime, #"Last saved by" = nullable text, Link = text,
        Path = text, #"Synced at" = datetime, Key = text]),
    Sorted = Table.Sort(Result, {{"Path", Order.Ascending}, {"Document", Order.Ascending}})
in
    Sorted
