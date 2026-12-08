using System;
using System.Globalization;
using System.IO;
using System.Text;
using Catalog = ExportPartsCatalog_Run;

public static class ExportPartsCatalogTests
{
    public static int Run()
    {
        string file = Path.Combine(Path.GetTempPath(), "PartsCatalogTest-" + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            var first = new Part("CE.007508", "1", "007508", "CE");
            first.Properties.ARTICLE_DESCR1 = new Value("Description, \"quoted\"\r\nsecond line \u00e9");
            var second = new Part("CE.007508", "2", "007508", "CE");
            second.Properties.ARTICLE_ORDERNR = new Value(null);
            using (var writer = new StringWriter(CultureInfo.InvariantCulture))
            {
                int count = Catalog.WriteCatalog(writer, new[] { first, second });
                string expected = "PartNumber,Variant,OrderNumber,Manufacturer,Description1,TypeNumber" + Environment.NewLine +
                    "\"CE.007508\",\"1\",\"007508\",\"CE\",\"Description, \"\"quoted\"\"\r\nsecond line \u00e9\",\"\"" + Environment.NewLine +
                    "\"CE.007508\",\"2\",\"\",\"CE\",\"\",\"\"" + Environment.NewLine;
                Assert(count == 2 && writer.ToString() == expected,
                    "CSV must retain variants, leading zeroes, blank fields, commas, quotes and multiline text.");
            }
            Console.WriteLine("PASS: exact CSV output, hidden Properties getter, inherited part number and empty values");

            int saved = Catalog.SaveCatalog(file, new[] { new Part("F-222055", "1", "001", "F") });
            byte[] bytes = File.ReadAllBytes(file);
            Assert(saved == 1 && bytes[0] == 0xef && bytes[1] == 0xbb && bytes[2] == 0xbf,
                "CSV must use UTF-8 with BOM.");
            string original = File.ReadAllText(file);
            ExpectFailure(delegate { Catalog.SaveCatalog(file, new object[] { first, new object() }); });
            Assert(File.ReadAllText(file) == original, "Failed export replaced a valid catalog.");
            ExpectFailure(delegate { Catalog.SaveCatalog(file, new Part[0]); });
            Assert(File.ReadAllText(file) == original, "Empty database replaced a valid catalog.");
            ExpectFailure(delegate { Catalog.SaveCatalog(file, new[] { new Part(" ", "1", "", "") }); });
            Assert(File.ReadAllText(file) == original, "Invalid part number replaced a valid catalog.");
            Console.WriteLine("PASS: failed, empty and invalid exports preserve the destination");

            var broken = new Part("BROKEN", "1", "", "") { FailProperties = true };
            ExpectFailure(delegate { Catalog.SaveCatalog(file, new[] { first, broken }); });
            Assert(File.ReadAllText(file) == original, "An API read failure replaced a valid catalog.");
            Console.WriteLine("PASS: API read failures are not exported as blank values");

            Catalog.SaveCatalog(file, new[] { new Part("BuR.0AC808.9-1", "1", "0AC808.9-1", "BuR") });
            Assert(File.ReadAllText(file).Contains("\"BuR.0AC808.9-1\"") &&
                !File.ReadAllText(file).Contains("\"F-222055\""), "Successful overwrite failed.");
            File.Delete(file);
            ExpectFailure(delegate { Catalog.SaveCatalog(file, new object[] { first, new object() }); });
            Assert(!File.Exists(file), "Failed new export left a partial destination.");
            Console.WriteLine("PASS: complete replacement and no partial new catalog");
            return 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex);
            return 1;
        }
        finally
        {
            if (File.Exists(file)) File.Delete(file);
        }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    private static void ExpectFailure(Action action)
    {
        try { action(); }
        catch (Exception) { return; }
        throw new Exception("Expected an export failure.");
    }

    public class BasePart
    {
        public string PartNr { get; protected set; }
        public object Properties
        {
            get { throw new InvalidOperationException("The base Properties getter must not be used."); }
        }
    }

    public sealed class Part : BasePart
    {
        public string Variant { get; private set; }
        public bool FailProperties { get; set; }
        private readonly PartProperties properties;
        public new PartProperties Properties
        {
            get
            {
                if (FailProperties) throw new InvalidOperationException("Simulated database read failure.");
                return properties;
            }
        }
        public Part(string number, string variant, string order, string manufacturer)
        {
            PartNr = number;
            Variant = variant;
            properties = new PartProperties {
                ARTICLE_ORDERNR = new Value(order), ARTICLE_MANUFACTURER = new Value(manufacturer),
                ARTICLE_DESCR1 = new Value(null), ARTICLE_TYPENR = new Value(null)
            };
        }
    }

    public sealed class PartProperties
    {
        public Value ARTICLE_ORDERNR { get; set; }
        public Value ARTICLE_MANUFACTURER { get; set; }
        public Value ARTICLE_DESCR1 { get; set; }
        public Value ARTICLE_TYPENR { get; set; }
    }

    public sealed class Value
    {
        private readonly string text;
        public Value(string value) { text = value; }
        public bool IsEmpty { get { return text == null; } }
        public override string ToString()
        {
            if (IsEmpty) throw new InvalidOperationException("Empty properties cannot be read as strings.");
            return text;
        }
    }
}
