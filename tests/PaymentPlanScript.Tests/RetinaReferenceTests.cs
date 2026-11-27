using PaymentPlanScript.Services;

namespace PaymentPlanScript.Tests;

// Retina'nın "Ödeme Planı Script'i" ekranından alınmış referans çıktılar. Fixtures/ altında her çift:
//   <ad>__<TalepNo>.xlsx  Retina ekranına yüklenen Excel
//   <ad>__<TalepNo>.sql   Retina'nın aynı Excel ve talep no için indirdiği script (dokunulmadan)
// Yeni uygulama aynı girdiyle bayt bayt aynı çıktıyı vermeli (başlık yorum satırları Retina'da yok, burada da
// karşılaştırmaya girmez: CreateScript gövdeyi döner, başlığı sayfa ekler).
public class RetinaReferenceTests
{
    private static readonly string FixtureDirectory = Path.Combine(AppContext.BaseDirectory, "Fixtures");

    public static TheoryData<string> Fixtures()
    {
        TheoryData<string> data = [];
        if (Directory.Exists(FixtureDirectory))
        {
            foreach (string path in Directory.GetFiles(FixtureDirectory, "*.xlsx").Order(StringComparer.Ordinal))
            {
                data.Add(Path.GetFileNameWithoutExtension(path));
            }
        }

        return data;
    }

    [Fact]
    public void At_least_one_retina_reference_exists()
    {
        Assert.True(Fixtures().Any(), $"Retina referans dosyası yok: {FixtureDirectory} altına <ad>__<TalepNo>.xlsx + .sql çifti ekleyin.");
    }

    [Theory]
    [MemberData(nameof(Fixtures))]
    public void Script_is_byte_identical_to_retina_output(string name)
    {
        int separator = name.LastIndexOf("__", StringComparison.Ordinal);
        Assert.True(separator > 0, $"Dosya adı <ad>__<TalepNo> biçiminde olmalı: {name}");
        string requestNo = name[(separator + 2)..];

        byte[] excel = File.ReadAllBytes(Path.Combine(FixtureDirectory, name + ".xlsx"));
        byte[] expected = File.ReadAllBytes(Path.Combine(FixtureDirectory, name + ".sql"));

        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.Upload(excel, name + ".xlsx"), requestNo);
        byte[] actual = PaymentPlanScriptService.ScriptEncoding.GetBytes(result.Script);

        Assert.Equal(PaymentPlanScriptService.ScriptEncoding.GetString(expected), result.Script);
        Assert.Equal(expected, actual);
    }
}
