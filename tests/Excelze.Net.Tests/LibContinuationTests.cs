using System.Text;
using System.Xml;

using Excelze.Net;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Excelze.Net.Tests;

// 中文说明：验证 lib.go 续 port 中 XML、命名空间、转义字符串、分数和 ZIP 限制辅助能力。
[TestClass]
public sealed class LibContinuationTests
{
    // 中文说明：验证字符串查找的大小写敏感和不敏感分支。
    [TestMethod]
    public void TestInStrSlice()
    {
        Assert.AreEqual(-1, Excelize.InStrSlice([], string.Empty, true));
        var values = new[] { "Alpha", "beta", "alpha" };
        Assert.AreEqual(0, Excelize.InStrSlice(values, "Alpha", true));
        Assert.AreEqual(2, Excelize.InStrSlice(values, "alpha", true));
        Assert.AreEqual(0, Excelize.InStrSlice(values, "alpha", false));
        Assert.AreEqual(-1, Excelize.InStrSlice(values, "gamma", false));
    }

    // 中文说明：验证 XML 属性包装类型的默认值。
    [TestMethod]
    public void TestAttrValue()
    {
        Assert.AreEqual(string.Empty, new AttrValString().Value());
        Assert.IsFalse(new AttrValBool().Value());
        Assert.AreEqual(0d, new AttrValFloat().Value());
    }

    // 中文说明：验证布尔属性按 0、1 写出。
    [TestMethod]
    public void TestBoolValMarshal()
    {
        var value = new AttrValBool { Val = true };
        var xml = SerializeBoolAttribute(value);
        Assert.AreEqual("<b val=\"1\"></b>", xml);
    }

    // 中文说明：验证空值、0、非法值和非法子节点的读取行为。
    [TestMethod]
    public void TestBoolValUnmarshalXML()
    {
        using var reader = XmlReader.Create(new StringReader("<b val=\"\"></b>"));
        reader.MoveToContent();
        var empty = new AttrValBool();
        empty.ReadXml(reader);
        Assert.IsTrue(empty.Val);

        using var falseReader = XmlReader.Create(new StringReader("<b val=\"0\"></b>"));
        falseReader.MoveToContent();
        var falseValue = new AttrValBool();
        falseValue.ReadXml(falseReader);
        Assert.IsFalse(falseValue.Val);

        using var invalidReader = XmlReader.Create(new StringReader("<b val=\"x\"></b>"));
        invalidReader.MoveToContent();
        var invalid = new AttrValBool();
        Assert.Throws<FormatException>(() => invalid.ReadXml(invalidReader));

        using var childReader = XmlReader.Create(new StringReader("<b val=\"0\"><i /></b>"));
        childReader.MoveToContent();
        var child = new AttrValBool();
        Assert.Throws<InvalidDataException>(() => child.ReadXml(childReader));
    }

    // 中文说明：验证扩展列表读取 URI 和命名空间声明。
    [TestMethod]
    public void TestExtUnmarshalXML()
    {
        const string uri = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/slicer";
        const string x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        var xml = $"<extLst><ext uri=\"{uri}\" xmlns:x14=\"{x14}\" /></extLst>";

        using var reader = XmlReader.Create(new StringReader(xml));
        reader.MoveToContent();
        var list = new DecodeExtLst();
        list.ReadXml(reader);

        Assert.AreEqual(1, list.Ext.Count);
        Assert.AreEqual(uri, list.Ext[0].URI);
        Assert.AreEqual(x14, list.Ext[0].Xmlns["x14"]);
    }

    // 中文说明：验证字节替换的零次、全量和单次限制。
    [TestMethod]
    public void TestBytesReplace()
    {
        var source = new byte[] { 0x01 };
        CollectionAssert.AreEqual(source, Excelize.BytesReplace(source, [], [], 0));
        CollectionAssert.AreEqual(new byte[] { 9, 2, 9 }, Excelize.BytesReplace([1, 2, 1], [1], [9], -1));
        CollectionAssert.AreEqual(new byte[] { 9, 2, 1 }, Excelize.BytesReplace([1, 2, 1], [1], [9], 1));
    }

    // 中文说明：验证根元素属性收集以及默认工作表命名空间补全。
    [TestMethod]
    public void TestGetRootElement()
    {
        using var empty = XmlReader.Create(new StringReader(string.Empty));
        CollectionAssert.AreEqual(Array.Empty<XmlAttributeValue>(), Excelize.GetRootElement(empty).ToArray());

        const string xml = "<x:workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"></x:workbook>";
        using var reader = XmlReader.Create(new StringReader(xml));
        var attrs = Excelize.GetRootElement(reader);
        Assert.AreEqual(3, attrs.Count);
        Assert.IsTrue(attrs.Any(attribute => attribute.Value == "http://schemas.openxmlformats.org/spreadsheetml/2006/main"));
    }

    // 中文说明：验证受支持命名空间加入 Ignorable 属性。
    [TestMethod]
    public void TestSetIgnorableNameSpace()
    {
        using var file = Excelize.NewFile();
        file.XmlAttributes["xml_path"] = [new XmlAttributeValue(string.Empty, string.Empty, string.Empty)];
        file.SetIgnorableNamespace("xml_path", 0, new XmlAttributeValue(string.Empty, "c14", string.Empty));

        Assert.AreEqual("c14", file.XmlAttributes["xml_path"][0].Value);
    }

    // 中文说明：验证 XML 命名空间属性的序列化文本。
    [TestMethod]
    public void TestGenXMLNamespace()
    {
        var attrs = new[]
        {
            new XmlAttributeValue("http://www.w3.org/XML/1998/namespace", "space", "preserve")
        };
        Assert.AreEqual("xml:space=\"preserve\">", Excelize.GenXmlNamespace(attrs));
    }

    // 中文说明：验证基础字符串转义的全部上游边界表。
    [TestMethod]
    public void TestBstrUnmarshal()
    {
        var values = new Dictionary<string, string>
        {
            ["*"] = "*",
            ["*_x0000_"] = "*\0",
            ["*_x0008_"] = "*\b",
            ["_x0008_*"] = "\b*",
            ["*_x0008_*"] = "*\b*",
            ["*_x4F60__x597D_"] = "*你好",
            ["*_xG000_"] = "*_xG000_",
            ["*_xG05F_x0001_*"] = "*_xG05F\x01*",
            ["*_x005F__x0008_*"] = "*\b*",
            ["*_x005F_x0001_*"] = "*_x0001_*",
            ["*_x005f_x005F__x0008_*"] = "*_x005F_\b*",
            ["*_x005F_x005F_xG05F_x0006_*"] = "*_x005F_xG05F\x06*",
            ["*_x005F_x005F_x005F_x0006_*"] = "*_x005F_x0006_*",
            ["_x005F__x0008_******"] = "_\b******",
            ["******_x005F__x0008_"] = "******\b",
            ["******_x005F__x0008_******"] = "******\b******",
            ["_x000x_x005F_x000x_"] = "_x000x_x000x_"
        };

        foreach (var pair in values)
        {
            Assert.AreEqual(pair.Value, Excelize.BstrUnmarshal(pair.Key), pair.Key);
        }

    }

    // 中文说明：验证基础字符串转义编码的全部上游边界表。
    [TestMethod]
    public void TestBstrMarshal()
    {
        var values = new Dictionary<string, string>
        {
            ["*_xG05F_*"] = "*_xG05F_*",
            ["*_x0008_*"] = "*_x005F_x0008_*",
            ["*_x005F_*"] = "*_x005F_x005F_*",
            ["*_x005F_xG006_*"] = "*_x005F_x005F_xG006_*",
            ["*_x005F_x0006_*"] = "*_x005F_x005F_x005F_x0006_*"
        };

        foreach (var pair in values)
        {
            Assert.AreEqual(pair.Value, Excelize.BstrMarshal(pair.Key), pair.Key);
        }
    }

    // 中文说明：验证浮点数连续分数和占位宽度。
    [TestMethod]
    public void TestFloat2Frac()
    {
        Assert.AreEqual(string.Empty, Excelize.FloatToFraction(0.19, 0, 0));
        Assert.AreEqual("1/5", Excelize.FloatToFraction(0.19, 1, 1));
        Assert.AreEqual("9999/10000", Excelize.FloatToFraction(0.9999, 10, 10).Trim());
        Assert.AreEqual("954888175898973913/351283728530932463", Excelize.FloatToFraction(Math.E, 1, 18));
    }

    // 中文说明：验证单文件和累计解压大小限制。
    [TestMethod]
    public void TestCheckFileSize()
    {
        using var file = Excelize.NewFile();
        Assert.AreEqual(0, file.CheckFileSize(1, 1));
        var limit = file.CurrentOptions.UnzipSizeLimit;
        Assert.Throws<ExcelizeException>(() => file.CheckFileSize(limit + 1, 1));
        Assert.Throws<ExcelizeException>(() => file.CheckFileSize(1, limit + 1));
        Assert.Throws<ExcelizeException>(() => file.CheckFileSize(-1, 1));
    }

    // 中文说明：生成布尔属性片段并保持无 BOM 的 UTF-8 输出。
    private static string SerializeBoolAttribute(AttrValBool value)
    {
        using var stream = new MemoryStream();
        using (var writer = XmlWriter.Create(stream, new XmlWriterSettings { OmitXmlDeclaration = true, Encoding = new UTF8Encoding(false) }))
        {
            writer.WriteStartElement("b");
            value.WriteXml(writer);
            writer.WriteFullEndElement();
        }

        return Encoding.UTF8.GetString(stream.ToArray());
    }
}
