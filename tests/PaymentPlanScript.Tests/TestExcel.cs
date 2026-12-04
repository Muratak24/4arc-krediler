using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services;

namespace PaymentPlanScript.Tests;

// Örnek Excel'den (Retina'daki üreticinin aynısı) türetilmiş test dosyaları. İlk sayfadaki hücreler değiştirilir.
internal sealed class TestExcel
{
    private readonly MemoryStream _stream = new();
    private readonly SpreadsheetDocument _document;
    private readonly SheetData _sheetData;
    private uint? _dateStyle;

    private TestExcel(byte[] content)
    {
        _stream.Write(content);
        _stream.Position = 0;
        _document = SpreadsheetDocument.Open(_stream, true);
        WorkbookPart workbook = _document.WorkbookPart!;
        Sheet first = workbook.Workbook!.Sheets!.Elements<Sheet>().First();
        WorksheetPart sheet = (WorksheetPart)workbook.GetPartById(first.Id!.Value!);
        _sheetData = sheet.Worksheet!.GetFirstChild<SheetData>()!;
    }

    public static TestExcel FromSample() => new(PaymentPlanScriptSampleExcel.Build());

    public static TestExcel FromKmhSample() => new(PaymentPlanScript.Services.Kmh.KmhRateSampleExcel.Build());

    public TestExcel HideRow(int rowIndex)
    {
        _sheetData.Elements<Row>().First(r => r.RowIndex?.Value == rowIndex).Hidden = true;
        return this;
    }

    public TestExcel Clear(string reference)
    {
        FindCell(reference)?.Remove();
        return this;
    }

    public TestExcel ClearRow(int rowIndex)
    {
        _sheetData.Elements<Row>().FirstOrDefault(r => r.RowIndex?.Value == rowIndex)?.Remove();
        return this;
    }

    public TestExcel Text(string reference, string value)
    {
        Cell cell = Replace(reference);
        cell.DataType = CellValues.InlineString;
        cell.Append(new InlineString(new Text(value)));
        return this;
    }

    public TestExcel Number(string reference, decimal value)
    {
        Cell cell = Replace(reference);
        cell.DataType = CellValues.Number;
        cell.CellValue = new CellValue(value.ToString(CultureInfo.InvariantCulture));
        return this;
    }

    // Excel'in kendi tarih hücresi: seri numara + tarih biçimli stil (biçim 14 = kısa tarih).
    public TestExcel ExcelDate(string reference, DateTime value)
    {
        Cell cell = Replace(reference);
        cell.DataType = CellValues.Number;
        cell.StyleIndex = DateStyle();
        cell.CellValue = new CellValue(value.ToOADate().ToString(CultureInfo.InvariantCulture));
        return this;
    }

    public byte[] ToBytes()
    {
        _document.Save();
        _document.Dispose();
        return _stream.ToArray();
    }

    public PaymentPlanUpload ToUpload(string fileName = "plan.xlsx")
    {
        byte[] bytes = ToBytes();
        return Upload(bytes, fileName);
    }

    public static PaymentPlanUpload Upload(byte[] bytes, string fileName = "plan.xlsx")
        => new(fileName, bytes.Length, () => new MemoryStream(bytes, writable: false));

    public static PaymentPlanScript.Services.Kmh.KmhRateScriptService KmhService()
        => new(Options.Create(new PaymentPlanScriptOptions()));

    public static PaymentPlanScriptService Service(int maxFileSizeMb = 10)
        => new(Options.Create(new PaymentPlanScriptOptions { MaxFileSizeMb = maxFileSizeMb }));

    private uint DateStyle()
    {
        if (_dateStyle is uint existing)
        {
            return existing;
        }

        CellFormats formats = _document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!;
        formats.Append(new CellFormat { NumberFormatId = 14, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0, ApplyNumberFormat = true });
        formats.Count = (uint)formats.ChildElements.Count;
        _dateStyle = formats.Count - 1;
        return _dateStyle.Value;
    }

    private Cell? FindCell(string reference)
    {
        return _sheetData.Descendants<Cell>().FirstOrDefault(c => c.CellReference?.Value == reference);
    }

    private Cell Replace(string reference)
    {
        FindCell(reference)?.Remove();

        uint rowIndex = uint.Parse(new string(reference.Where(char.IsDigit).ToArray()), CultureInfo.InvariantCulture);
        Row row = _sheetData.Elements<Row>().FirstOrDefault(r => r.RowIndex?.Value == rowIndex) ?? InsertRow(rowIndex);

        Cell cell = new() { CellReference = reference };
        Cell? after = row.Elements<Cell>().FirstOrDefault(c => ColumnIndex(c.CellReference!.Value!) > ColumnIndex(reference));
        if (after is null)
        {
            row.Append(cell);
        }
        else
        {
            row.InsertBefore(cell, after);
        }

        return cell;
    }

    private Row InsertRow(uint rowIndex)
    {
        Row row = new() { RowIndex = rowIndex };
        Row? after = _sheetData.Elements<Row>().FirstOrDefault(r => r.RowIndex!.Value > rowIndex);
        if (after is null)
        {
            _sheetData.Append(row);
        }
        else
        {
            _sheetData.InsertBefore(row, after);
        }

        return row;
    }

    private static int ColumnIndex(string reference)
    {
        int value = 0;
        foreach (char c in reference.TakeWhile(char.IsLetter))
        {
            value = value * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
        }

        return value;
    }
}
