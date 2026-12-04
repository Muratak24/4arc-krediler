using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace PaymentPlanScript.Services;

public static class PaymentPlanScriptSampleExcel
{
    public const string FileName = "Odeme_Plani_Ornek.xlsx";
    public const string MimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    private const string DataSheetName = "Ödeme Planı";
    private const string HelpSheetName = "Açıklamalar";
    private const int HeaderRow = 6;
    private const int PromptLastRow = 500;

    internal const uint HeaderStyle = 1;
    private const uint AmountStyle = 2;
    internal const uint RequiredStyle = 3;

    private sealed record SampleColumn(string Header, double Width, uint Style, string Rule);

    private const string Optional = "İsteğe bağlı, boşsa 0.";
    private const string NotRead = "Okunmaz; boş bırakılabilir.";
    private const string DateRule = "gg.aa.yyyy (ör. 01.02.2027); metin ya da Excel tarihi olabilir.";

    private static readonly (string Label, object Value, string Rule)[] KeyCells =
    [
        ("Şube Kodu", 1000L, "Zorunlu. Kredinin şube kodu; kredi script'te şube kodu + referans no ile bulunur."),
        ("Referans No", 12345L, "Zorunlu. Kredinin referans numarası."),
        ("Müşteri Numarası", 100001L, "İsteğe bağlı. Yalnız ekranda kontrol için gösterilir, script'e girmez."),
    ];

    private static readonly SampleColumn[] Columns =
    [
        new("Sıra", 8, RequiredStyle, "Zorunlu. Taksit sıra numarası; 1'den başlayıp birer artar, tekrar edemez."),
        new("Dönem Başlangıç Tarihi", 14, RequiredStyle, "Zorunlu. " + DateRule),
        new("Dönem Bitiş Tarihi", 14, RequiredStyle, "Zorunlu. " + DateRule),
        new("Ödeme Tarihi", 14, RequiredStyle, "Zorunlu. " + DateRule + " Son taksitin ödeme tarihi kredinin vadesi olur."),
        new("Tahakkuk Tarihi", 14, 0, NotRead),
        new("Faiz Gün Sayısı", 10, RequiredStyle, "Zorunlu. Script'e olduğu gibi yazılır, tarihlerden hesaplanmaz."),
        new("Kalan Anapara", 16, RequiredStyle, "Zorunlu. Dönem başındaki anapara."),
        new("Ödemesi Gereken Anapara", 16, RequiredStyle, "Zorunlu. Bu taksitte ödenecek anapara; yoksa 0."),
        new("Ödenmesi Gereken Faiz", 16, RequiredStyle, "Zorunlu. Bu taksitte ödenecek faiz; yoksa 0."),
        new("Ödemesi Gereken Bsmv", 14, 0, Optional),
        new("KdvAmount", 12, 0, NotRead),
        new("Ödemesi Gereken Kkdf", 14, 0, Optional),
        new("Toplam Ödeme Tutarı", 16, 0, NotRead),
        new("Endeks Faiz Oranı", 12, 0, Optional),
        new("Spread Faiz Oranı (%)", 12, 0, Optional),
        new("SpreadAdjustment", 12, 0, NotRead),
        new("Faiz Oranı", 10, RequiredStyle, "Zorunlu. Yıllık faiz oranı, yüzde olarak (36 = %36)."),
        new("Endeks Oran Tarihi", 14, 0, "İsteğe bağlı. " + DateRule + " Boşsa script'e NULL yazılır."),
        new("Hesaplanan Faiz", 16, RequiredStyle,
            "Zorunlu. Dönemin faizi. Kalan anapara × faiz oranı × gün / 36000 ile tutmazsa ekran uyarır, değer yine olduğu gibi yazılır. Kredinin toplam faizi bu kolonun toplamıdır."),
        new("Hesaplanan BSMV Tutarı", 14, 0, Optional),
        new("Hesaplanan KKDF Tutarı", 14, 0, Optional),
        new("Taksit Tutar Güncellendi mi?", 12, 0, "İsteğe bağlı. Evet / Hayır; boş bırakılabilir."),
        new("Taksit Ödendi mi?", 12, RequiredStyle, "Zorunlu. Evet / Hayır."),
        new("Anapara Ödemesi Yapılacak mı?", 12, RequiredStyle,
            "Zorunlu. Evet / Hayır. Ödenecek anaparayla çelişirse (Evet ama 0 ya da Hayır ama tutar var) ekran uyarır."),
        new("Faiz", 10, RequiredStyle,
            "Zorunlu. Faiz ödemesi yapılacak mı: Evet / Hayır. Ödenecek faizle çelişirse ekran uyarır."),
        new("Ödenen Tarih", 14, 0, NotRead),
        new("Ödenen Anapara Gecikme Faizi", 14, 0, NotRead),
        new("Ödenen Anapara Gecikme KKDF Tutarı", 14, 0, NotRead),
        new("Ödenen Anapara Gecikme BSMV Tutarı", 14, 0, NotRead),
        new("Gecikme Gün Sayısı", 10, 0, NotRead),
    ];

    private static readonly object?[][] SampleRows =
    [
        [1L, "01.01.2027", "01.02.2027", "01.02.2027", "01.02.2027", 31L, 300000m, 100000m, 9300m, 0m, 0m, 0m, 109300m, 0m, 0m, 0m, 36m, null, 9300m, 0m, 0m, null, "Evet", "Evet", "Evet"],
        [2L, "01.02.2027", "01.03.2027", "01.03.2027", "01.03.2027", 28L, 200000m, 100000m, 5600m, 0m, 0m, 0m, 105600m, 0m, 0m, 0m, 36m, null, 5600m, 0m, 0m, null, "Hayır", "Evet", "Evet"],
        [3L, "01.03.2027", "01.04.2027", "01.04.2027", "01.04.2027", 31L, 100000m, 100000m, 3100m, 0m, 0m, 0m, 103100m, 0m, 0m, 0m, 36m, null, 3100m, 0m, 0m, null, "Hayır", "Evet", "Evet"],
    ];

    private static readonly string[] Notes =
    [
        "Yalnız ilk sayfa okunur; bu açıklama sayfası okunmaz. Sayfa ve başlık düzeni değiştirilmemelidir.",
        "B1, B2, B3 kredinin bilgileridir. 6. satır başlıktır, 7. satırdan itibaren her satır bir taksittir; ilk boş satırda okuma biter.",
        "Kalın ve renkli başlıklı kolonlar zorunludur. Okunmayan kolonlar boş bırakılabilir ya da silinmeden olduğu gibi kalabilir.",
        "Tutarlar iki haneye yuvarlanır. Hesaplanan faiz ile ödenecek faizin farkı sonraki taksitlerin faizli anaparasına eklenir.",
        "Tek hatalı satırda (eksik zorunlu alan, okunamayan tarih ya da sayı) dosya okunmaz; hata satır numarasıyla ekranda gösterilir.",
        "Ekran hiçbir kayıt yapmaz; yalnız script üretir. Örnek satırlar örnektir, kendi planınızla değiştirin.",
    ];

    public static byte[] Build()
    {
        using MemoryStream stream = new MemoryStream();
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            WorkbookStylesPart stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylesPart.Stylesheet = BuildStylesheet();

            WorksheetPart dataPart = workbookPart.AddNewPart<WorksheetPart>();
            dataPart.Worksheet = BuildDataSheet();

            WorksheetPart helpPart = workbookPart.AddNewPart<WorksheetPart>();
            helpPart.Worksheet = BuildHelpSheet();

            workbookPart.Workbook = new Workbook(new Sheets(
                new Sheet { Name = DataSheetName, SheetId = 1, Id = workbookPart.GetIdOfPart(dataPart) },
                new Sheet { Name = HelpSheetName, SheetId = 2, Id = workbookPart.GetIdOfPart(helpPart) }));
        }

        return stream.ToArray();
    }

    private static Worksheet BuildDataSheet()
    {
        SheetData data = new SheetData();
        for (int i = 0; i < KeyCells.Length; i++)
        {
            int rowIndex = i + 1;
            Row row = new Row { RowIndex = (uint)rowIndex };
            row.Append(TextCell($"A{rowIndex}", KeyCells[i].Label, HeaderStyle));
            row.Append(ValueCell($"B{rowIndex}", KeyCells[i].Value, 0));
            data.Append(row);
        }

        Row header = new Row { RowIndex = HeaderRow };
        for (int i = 0; i < Columns.Length; i++)
        {
            uint style = Columns[i].Style == RequiredStyle ? RequiredStyle : HeaderStyle;
            header.Append(TextCell(CellReference(i, HeaderRow), Columns[i].Header, style));
        }

        data.Append(header);
        for (int r = 0; r < SampleRows.Length; r++)
        {
            data.Append(SampleRow(SampleRows[r], HeaderRow + 1 + r));
        }

        Worksheet worksheet = new Worksheet(FrozenHeaderView(), DataColumns(), data);
        worksheet.Append(BuildPrompts());
        return worksheet;
    }

    private static Columns DataColumns()
    {
        Columns columns = new Columns();
        for (int i = 0; i < Columns.Length; i++)
        {
            uint index = (uint)i + 1;
            columns.Append(new Column { Min = index, Max = index, Width = Columns[i].Width, CustomWidth = true });
        }

        return columns;
    }

    private static Row SampleRow(object?[] values, int rowIndex)
    {
        Row row = new Row { RowIndex = (uint)rowIndex };
        for (int i = 0; i < values.Length; i++)
        {
            if (values[i] is object value)
            {
                row.Append(ValueCell(CellReference(i, rowIndex), value, value is decimal ? AmountStyle : 0));
            }
        }

        return row;
    }

    private static DataValidations BuildPrompts()
    {
        DataValidations validations = new DataValidations();
        for (int i = 0; i < KeyCells.Length; i++)
        {
            validations.Append(Prompt($"B{i + 1}", KeyCells[i].Label, KeyCells[i].Rule));
        }

        for (int i = 0; i < Columns.Length; i++)
        {
            string range = $"{CellReference(i, HeaderRow + 1)}:{CellReference(i, PromptLastRow)}";
            validations.Append(Prompt(range, Columns[i].Header, Columns[i].Rule));
        }

        validations.Count = (uint)validations.ChildElements.Count;
        return validations;
    }

    private static DataValidation Prompt(string range, string title, string rule)
    {
        return new DataValidation
        {
            Type = DataValidationValues.None,
            AllowBlank = true,
            ShowInputMessage = true,
            PromptTitle = Truncate(title, 32),
            Prompt = Truncate(rule, 255),
            SequenceOfReferences = new ListValue<StringValue> { InnerText = range },
        };
    }

    private static Worksheet BuildHelpSheet()
    {
        SheetData data = new SheetData();
        int rowIndex = 1;
        data.Append(HelpRow(rowIndex++, "Hücre / Kolon", "Başlık", "Kural", HeaderStyle));
        for (int i = 0; i < KeyCells.Length; i++)
        {
            data.Append(HelpRow(rowIndex++, $"B{i + 1}", KeyCells[i].Label, KeyCells[i].Rule, 0));
        }

        for (int i = 0; i < Columns.Length; i++)
        {
            data.Append(HelpRow(rowIndex++, ColumnName(i), Columns[i].Header, Columns[i].Rule, 0));
        }

        rowIndex++;
        foreach (string note in Notes)
        {
            Row row = new Row { RowIndex = (uint)rowIndex };
            row.Append(TextCell($"A{rowIndex}", note, 0));
            data.Append(row);
            rowIndex++;
        }

        return new Worksheet(
            new Columns(
                new Column { Min = 1, Max = 1, Width = 14, CustomWidth = true },
                new Column { Min = 2, Max = 2, Width = 34, CustomWidth = true },
                new Column { Min = 3, Max = 3, Width = 110, CustomWidth = true }),
            data);
    }

    private static Row HelpRow(int rowIndex, string reference, string header, string rule, uint style)
    {
        Row row = new Row { RowIndex = (uint)rowIndex };
        row.Append(
            TextCell($"A{rowIndex}", reference, style),
            TextCell($"B{rowIndex}", header, style),
            TextCell($"C{rowIndex}", rule, style));
        return row;
    }

    private static SheetViews FrozenHeaderView()
    {
        string topLeft = $"A{HeaderRow + 1}";
        return new SheetViews(new SheetView(
            new Pane { VerticalSplit = HeaderRow, TopLeftCell = topLeft, ActivePane = PaneValues.BottomLeft, State = PaneStateValues.Frozen },
            new Selection { Pane = PaneValues.BottomLeft, ActiveCell = topLeft, SequenceOfReferences = new ListValue<StringValue> { InnerText = topLeft } })
        { WorkbookViewId = 0 });
    }

    internal static Stylesheet BuildStylesheet()
    {
        return new Stylesheet(
            new Fonts(
                new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" }),
                new Font(new Bold(), new FontSize { Val = 11 }, new FontName { Val = "Calibri" }))
            { Count = 2 },
            new Fills(
                new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                new Fill(new PatternFill(new ForegroundColor { Rgb = "FFE7EEF7" }) { PatternType = PatternValues.Solid }),
                new Fill(new PatternFill(new ForegroundColor { Rgb = "FFFFE7A8" }) { PatternType = PatternValues.Solid }))
            { Count = 4 },
            new Borders(new Border(new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(), new DiagonalBorder())) { Count = 1 },
            new CellStyleFormats(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 },
            new CellFormats(
                new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 },
                new CellFormat { NumberFormatId = 0, FontId = 1, FillId = 2, BorderId = 0, FormatId = 0, ApplyFont = true, ApplyFill = true },
                new CellFormat { NumberFormatId = 4, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0, ApplyNumberFormat = true },
                new CellFormat { NumberFormatId = 0, FontId = 1, FillId = 3, BorderId = 0, FormatId = 0, ApplyFont = true, ApplyFill = true })
            { Count = 4 },
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
    }

    private static Cell ValueCell(string reference, object value, uint style)
    {
        return value switch
        {
            long number => NumberCell(reference, number.ToString(CultureInfo.InvariantCulture), style),
            decimal amount => NumberCell(reference, amount.ToString(CultureInfo.InvariantCulture), style),
            _ => TextCell(reference, Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty, style),
        };
    }

    internal static Cell TextCell(string reference, string text, uint style)
    {
        Cell cell = new Cell(new InlineString(new Text(text) { Space = SpaceProcessingModeValues.Preserve }))
        {
            CellReference = reference,
            DataType = CellValues.InlineString,
        };
        if (style != 0)
        {
            cell.StyleIndex = style;
        }

        return cell;
    }

    internal static Cell NumberCell(string reference, string value, uint style)
    {
        Cell cell = new Cell(new CellValue(value)) { CellReference = reference, DataType = CellValues.Number };
        if (style != 0)
        {
            cell.StyleIndex = style;
        }

        return cell;
    }

    private static string Truncate(string text, int length)
    {
        return text.Length <= length ? text : text[..(length - 1)] + "…";
    }

    private static string CellReference(int column, int row)
    {
        return ColumnName(column) + row.ToString(CultureInfo.InvariantCulture);
    }

    private static string ColumnName(int column)
    {
        string name = string.Empty;
        int index = column + 1;
        while (index > 0)
        {
            int remainder = (index - 1) % 26;
            name = (char)('A' + remainder) + name;
            index = (index - 1) / 26;
        }

        return name;
    }
}
