// Compile this file together with UI/RibbonIcons.cs. Pass the directory
// containing Ribbon1.Designer.cs and Ribbon1.resx as the only argument.
using System;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Manuscript_guide.UI;

internal static class GenerateRibbonIcons
{
    public static int Main(string[] args)
    {
        if (args.Length != 1) return 2;
        string designer = File.ReadAllText(Path.Combine(args[0], "Ribbon1.Designer.cs"));
        string path = Path.Combine(args[0], "Ribbon1.resx");
        var names = Regex.Matches(designer, @"this\.(btn\w+) = this.Factory.CreateRibbonButton\(\);")
            .Cast<Match>().Select(m => m.Groups[1].Value).ToArray();
        if (names.Length == 0 || names.Distinct().Count() != names.Length) return 3;
        var doc = XDocument.Load(path);
        doc.Root.Elements("data").Where(n => Regex.IsMatch((string)n.Attribute("name") ?? "", @"^btn\w+\.Image$")).Remove();
        foreach (string name in names)
        {
            bool large = designer.Contains("this." + name + ".ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;");
            using (var icon = RibbonIcons.Create(name, large ? 32 : 16))
            using (var stream = new MemoryStream())
            {
                icon.Save(stream, ImageFormat.Png);
                doc.Root.Add(new XElement("data", new XAttribute("name", name + ".Image"),
                    new XAttribute("type", "System.Drawing.Bitmap, System.Drawing, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a"),
                    new XAttribute("mimetype", "application/x-microsoft.net.object.bytearray.base64"),
                    new XElement("value", Convert.ToBase64String(stream.ToArray()))));
            }
        }
        doc.Save(path);
        Console.WriteLine("Embedded " + names.Length + " ribbon PNGs");
        return 0;
    }
}
