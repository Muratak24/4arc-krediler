using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace PaymentPlanScript.Services.Kmh;

// İş biriminin gönderdiği listenin düzeni: 1. satır başlık, 2. satırdan itibaren hesaplar. A, B, C ve E okunur.
public static class KmhRateSampleExcel
{
    public const string FileName = "KMH_Faiz_Orani_Ornek.xlsx";
    public const string MimeType = PaymentPlanScriptSampleExcel.MimeType;

    private const string DataSheetName = "Düzeltilecek";
    private const string HelpSheetName = "Açıklamalar";

    private static readonly (string Header, double Width, bool Read, string Rule)[] Columns =
    [
        ("ŞUBE", 10, true, "Zorunlu. Hesabın şube kodu."),
        ("HESAP NO", 14, true, "Zorunlu. Hesap numarası."),
        ("EK NO", 8, true, "Zorunlu. Hesabın ek numarası (suffix)."),
        ("KREDİ LİMİTİ", 14, false, "Okunmaz; boş bırakılabilir."),
        ("FAİZ ORANI", 12, true,
            "Zorunlu. Yeni yıllık borç faiz oranı, yüzde olarak (41.88 = %41,88). İki haneye yuvarlanır. Hem COR.ACCOUNT.DEBIT_INTEREST_RATE hem COR.ACCOUNT_DETAIL.DEBIT_INTEREST_RATE_IRR'e yazılır."),
    ];

    private static readonly object[][] SampleRows =
    [
        [1000L, 1234567L, 1L, 50000m, 41.88m],
        [1000L, 1234568L, 4L, 50000m, 47.88m],
        [2050L, 7654321L, 7L, 25000m, 41.88m],
    ];

    private static readonly string[] Notes =
    [
        "Yalnız ilk sayfa okunur; bu açıklama sayfası okunmaz.",
        "1. satır başlıktır ve A1 ŞUBE, B1 HESAP NO, C1 EK NO, E1 FAİZ ORANI olmalıdır; kolonlar kaymışsa dosya reddedilir.",
        "2. satırdan itibaren her satır bir hesaptır; ilk boş satırda okuma biter. F ve sonraki kolonlar (müşteri adı, ürün vb.) okunmaz.",
        "Aynı hesap (şube + hesap no + ek no) iki kez yazılamaz. Excel'de gizli (filtrelenmiş) satırlar da script'e girer; ekran bunu uyarır.",
        "Ekran hiçbir kayıt yapmaz; yalnız script üretir. Örnek satırlar örnektir, iş biriminin listesiyle değiştirin.",
    ];

    public static byte[] Build()
    {
        using MemoryStream stream = new();
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            WorkbookStylesPart stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylesPart.Stylesheet = PaymentPlanScriptSampleExcel.BuildStylesheet();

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
        SheetData data = new();
        Row header = new() { RowIndex = 1 };
        for (int i = 0; i < Columns.Length; i++)
        {
            uint style = Columns[i].Read ? PaymentPlanScriptSampleExcel.RequiredStyle : PaymentPlanScriptSampleExcel.HeaderStyle;
            header.Append(PaymentPlanScriptSampleExcel.TextCell(Reference(i, 1), Columns[i].Header, style));
        }

        data.Append(header);
        for (int r = 0; r < SampleRows.Length; r++)
        {
            int rowIndex = r + 2;
            Row row = new() { RowIndex = (uint)rowIndex };
            for (int i = 0; i < SampleRows[r].Length; i++)
            {
                string value = Convert.ToString(SampleRows[r][i], CultureInfo.InvariantCulture)!;
                row.Append(PaymentPlanScriptSampleExcel.NumberCell(Reference(i, rowIndex), value, 0));
            }

            data.Append(row);
        }

        Columns columns = new();
        for (int i = 0; i < Columns.Length; i++)
        {
            uint index = (uint)i + 1;
            columns.Append(new Column { Min = index, Max = index, Width = Columns[i].Width, CustomWidth = true });
        }

        return new Worksheet(columns, data);
    }

    private static Worksheet BuildHelpSheet()
    {
        SheetData data = new();
        int rowIndex = 1;
        data.Append(HelpRow(rowIndex++, "Kolon", "Başlık", "Kural", PaymentPlanScriptSampleExcel.HeaderStyle));
        for (int i = 0; i < Columns.Length; i++)
        {
            data.Append(HelpRow(rowIndex++, ((char)('A' + i)).ToString(), Columns[i].Header, Columns[i].Rule, 0));
        }

        rowIndex++;
        foreach (string note in Notes)
        {
            Row row = new() { RowIndex = (uint)rowIndex };
            row.Append(PaymentPlanScriptSampleExcel.TextCell($"A{rowIndex}", note, 0));
            data.Append(row);
            rowIndex++;
        }

        return new Worksheet(
            new Columns(
                new Column { Min = 1, Max = 1, Width = 10, CustomWidth = true },
                new Column { Min = 2, Max = 2, Width = 16, CustomWidth = true },
                new Column { Min = 3, Max = 3, Width = 120, CustomWidth = true }),
            data);
    }

    private static Row HelpRow(int rowIndex, string column, string header, string rule, uint style)
    {
        Row row = new() { RowIndex = (uint)rowIndex };
        row.Append(
            PaymentPlanScriptSampleExcel.TextCell($"A{rowIndex}", column, style),
            PaymentPlanScriptSampleExcel.TextCell($"B{rowIndex}", header, style),
            PaymentPlanScriptSampleExcel.TextCell($"C{rowIndex}", rule, style));
        return row;
    }

    private static string Reference(int column, int row)
        => ((char)('A' + column)).ToString() + row.ToString(CultureInfo.InvariantCulture);
}
