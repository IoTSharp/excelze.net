// Continuation of the upstream lib.go helper port.
// Upstream commit: 1449cf6548318e30cb4f1ae280ab5bd1332cbc80.
// 中文说明：本文件承接 lib.go 中 XML、命名空间、转义字符串、分数和 ZIP 限制辅助能力的 .NET 实现。

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Schema;
using System.Xml.Serialization;

namespace Excelze.Net;

/// <summary>中文说明：保存 XML 属性的命名空间、局部名称和属性值。</summary>
internal readonly record struct XmlAttributeValue(string Namespace, string LocalName, string Value);

/// <summary>中文说明：保存可选字符串 XML 属性并提供空值默认行为。</summary>
internal sealed class AttrValString
{
    /// <summary>中文说明：属性中的字符串值。</summary>
    public string? Val { get; set; }

    /// <summary>中文说明：返回字符串值，缺少属性时返回空字符串。</summary>
    public string Value() => Val ?? string.Empty;
}

/// <summary>中文说明：保存可选浮点 XML 属性并提供零值默认行为。</summary>
internal sealed class AttrValFloat
{
    /// <summary>中文说明：属性中的浮点值。</summary>
    public double Val { get; set; }

    /// <summary>中文说明：返回浮点值，未设置时保持零。</summary>
    public double Value() => Val;
}

/// <summary>中文说明：按 Excelize 规则读写 0、1 和布尔文本 XML 属性。</summary>
internal sealed class AttrValBool : IXmlSerializable
{
    /// <summary>中文说明：属性中的布尔值。</summary>
    public bool Val { get; set; }

    /// <summary>中文说明：返回布尔值，未设置时保持 false。</summary>
    public bool Value() => Val;

    /// <summary>中文说明：XML Schema 不由该轻量属性类型提供。</summary>
    public XmlSchema? GetSchema() => null;

    /// <summary>中文说明：将布尔值编码为 Excel 使用的 0 或 1 属性。</summary>
    public void WriteXml(XmlWriter writer)
    {
        writer.WriteAttributeString("val", Val ? "1" : "0");
    }

    /// <summary>中文说明：读取空值、0、1 以及 true、false，并拒绝未知子元素和文本。</summary>
    public void ReadXml(XmlReader reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        if (reader.NodeType != XmlNodeType.Element)
        {
            throw new InvalidDataException("expected an XML element for attrValBool");
        }

        var value = reader.GetAttribute("val");
        if (reader.IsEmptyElement)
        {
            reader.Read();
        }
        else
        {
            // 中文说明：先验证元素内容，再解析属性，确保异常子节点不会被静默接受。
            reader.ReadStartElement();
            reader.MoveToContent();
            if (reader.NodeType == XmlNodeType.Element)
            {
                throw new InvalidDataException("unexpected child of attrValBool");
            }

            while (reader.NodeType != XmlNodeType.EndElement)
            {
                if (!reader.Read())
                {
                    throw new EndOfStreamException();
                }

                reader.MoveToContent();
            }

            reader.ReadEndElement();
        }

        if (string.IsNullOrEmpty(value))
        {
            Val = true;
            return;
        }

        Val = value switch
        {
            "1" => true,
            "0" => false,
            _ when bool.TryParse(value, out var parsed) => parsed,
            _ => throw new FormatException($"The value '{value}' is not a valid boolean.")
        };
    }
}

/// <summary>中文说明：保存字体节点中用于测试布尔属性编码的最小模型。</summary>
internal sealed class XlsxFont
{
    /// <summary>中文说明：字体加粗属性。</summary>
    public AttrValBool? B { get; set; }
}

/// <summary>中文说明：读取并保留扩展节点 URI 和命名空间声明。</summary>
internal sealed class XlsxExt : IXmlSerializable
{
    /// <summary>中文说明：扩展节点的 URI 属性。</summary>
    public string URI { get; set; } = string.Empty;

    /// <summary>中文说明：扩展节点上的命名空间前缀到 URI 映射。</summary>
    public Dictionary<string, string> Xmlns { get; } = new(StringComparer.Ordinal);

    /// <summary>中文说明：XML Schema 不由该扩展类型提供。</summary>
    public XmlSchema? GetSchema() => null;

    /// <summary>中文说明：写出扩展的 URI、命名空间声明和结束标记。</summary>
    public void WriteXml(XmlWriter writer)
    {
        writer.WriteAttributeString("uri", URI);
        foreach (var attribute in Xmlns)
        {
            writer.WriteAttributeString("xmlns", attribute.Key, null, attribute.Value);
        }

        writer.WriteFullEndElement();
    }

    /// <summary>中文说明：读取扩展属性并跳过其内容，保留命名空间声明。</summary>
    public void ReadXml(XmlReader reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        if (reader.NodeType != XmlNodeType.Element)
        {
            throw new InvalidDataException("expected an ext element");
        }

        URI = reader.GetAttribute("uri") ?? string.Empty;
        Xmlns.Clear();
        if (reader.HasAttributes)
        {
            // 中文说明：只保留 xmlns 声明，避免把扩展自身的其他属性误当成前缀映射。
            for (var index = 0; index < reader.AttributeCount; index++)
            {
                reader.MoveToAttribute(index);
                if (reader.Prefix == "xmlns")
                {
                    Xmlns[reader.LocalName] = reader.Value;
                }
                else if (reader.Name == "xmlns")
                {
                    Xmlns[string.Empty] = reader.Value;
                }
            }

            reader.MoveToElement();
        }

        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }

        reader.Skip();
    }
}

/// <summary>中文说明：保存扩展列表并负责读取其中的 ext 节点。</summary>
internal sealed class DecodeExtLst : IXmlSerializable
{
    /// <summary>中文说明：扩展节点集合，按 XML 出现顺序保存。</summary>
    public List<XlsxExt> Ext { get; } = [];

    /// <summary>中文说明：XML Schema 不由该扩展列表类型提供。</summary>
    public XmlSchema? GetSchema() => null;

    /// <summary>中文说明：按列表顺序写出扩展节点。</summary>
    public void WriteXml(XmlWriter writer)
    {
        foreach (var extension in Ext)
        {
            writer.WriteStartElement("ext");
            extension.WriteXml(writer);
        }
    }

    /// <summary>中文说明：读取 extLst，并忽略未识别的子节点。</summary>
    public void ReadXml(XmlReader reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        if (reader.NodeType != XmlNodeType.Element)
        {
            throw new InvalidDataException("expected an extLst element");
        }

        Ext.Clear();
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }

        reader.ReadStartElement();
        reader.MoveToContent();
        // 中文说明：扩展列表允许出现未知节点，未知节点跳过后继续读取后续扩展。
        while (reader.NodeType != XmlNodeType.EndElement && !reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "ext")
            {
                var extension = new XlsxExt();
                extension.ReadXml(reader);
                Ext.Add(extension);
            }
            else
            {
                reader.Skip();
            }

            reader.MoveToContent();
        }

        if (reader.NodeType == XmlNodeType.EndElement)
        {
            reader.ReadEndElement();
        }
    }
}

public static partial class Excelize
{
    /// <summary>中文说明：按指定大小写规则查找字符串并返回首个索引，找不到时返回 -1。</summary>
    internal static int InStrSlice(IReadOnlyList<string> values, string value, bool caseSensitive)
    {
        for (var index = 0; index < values.Count; index++)
        {
            if (string.Equals(values[index], value, caseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase))
            {
                return index;
            }
        }

        return -1;
    }

    /// <summary>中文说明：按最多替换次数替换字节序列，零次或空源序列保持原数组。</summary>
    internal static byte[] BytesReplace(byte[] value, byte[] source, byte[] target, int count)
    {
        ArgumentNullException.ThrowIfNull(value);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(target);
        if (count == 0 || source.Length == 0)
        {
            return value;
        }

        var maximum = count < 0 ? int.MaxValue : count;
        var result = new List<byte>(value.Length);
        var offset = 0;
        var replacements = 0;
        // 中文说明：每轮最多消费一个匹配项，count 为负数时仍受输入长度限制。
        while (offset < value.Length && replacements < maximum)
        {
            var relative = value.AsSpan(offset).IndexOf(source);
            if (relative < 0)
            {
                break;
            }

            result.AddRange(value.AsSpan(offset, relative).ToArray());
            result.AddRange(target);
            offset += relative + source.Length;
            replacements++;
        }

        result.AddRange(value.AsSpan(offset).ToArray());
        return result.ToArray();
    }

    /// <summary>中文说明：读取 XML 根元素属性，缺少默认工作表命名空间时补入该声明。</summary>
    internal static List<XmlAttributeValue> GetRootElement(XmlReader reader)
    {
        ArgumentNullException.ThrowIfNull(reader);
        var attributes = new List<XmlAttributeValue>();
        try
        {
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element)
                {
                    continue;
                }

                if (reader.HasAttributes)
                {
                    for (var index = 0; index < reader.AttributeCount; index++)
                    {
                        reader.MoveToAttribute(index);
                        attributes.Add(new XmlAttributeValue(reader.NamespaceURI, reader.LocalName, reader.Value));
                    }

                    reader.MoveToElement();
                }

                // 中文说明：上游 XML 可能只有带前缀的工作表命名空间，保留默认声明以便后续序列化。
                if (!attributes.Any(attribute => attribute.Namespace == string.Empty && attribute.LocalName == "xmlns"))
                {
                    attributes.Add(new XmlAttributeValue(string.Empty, "xmlns", Constants.SpreadsheetNamespace));
                }

                return attributes;
            }
        }
        catch (XmlException) when (attributes.Count == 0)
        {
            return attributes;
        }

        return attributes;
    }

    /// <summary>中文说明：将 XML 属性集合按前缀规则拼接为根元素属性文本。</summary>
    internal static string GenXmlNamespace(IEnumerable<XmlAttributeValue> attributes)
    {
        var values = new List<string>();
        foreach (var attribute in attributes)
        {
            var prefix = GetXmlNamespace(attribute.Namespace, attributes);
            if (prefix == "http://www.w3.org/XML/1998/namespace")
            {
                prefix = "xml";
            }

            values.Add(string.IsNullOrEmpty(prefix)
                ? $"{attribute.LocalName}=\"{attribute.Value}\""
                : $"{prefix}:{attribute.LocalName}=\"{attribute.Value}\"");
        }

        return string.Join(' ', values) + ">";
    }

    /// <summary>中文说明：根据属性命名空间或声明值解析 XML 前缀。</summary>
    private static string GetXmlNamespace(string space, IEnumerable<XmlAttributeValue> attributes)
    {
        foreach (var attribute in attributes)
        {
            if (attribute.Value == space)
            {
                return attribute.LocalName;
            }
        }

        return space;
    }

    /// <summary>中文说明：解码 XML 1.0 不允许直接出现的 `_xHHHH_` 字符串转义。</summary>
    internal static string BstrUnmarshal(string value)
    {
        if (!value.Contains("_x", StringComparison.Ordinal))
        {
            return value;
        }

        var result = new StringBuilder(value.Length);
        // 中文说明：按字符位置推进，遇到无效转义时只消费一个字符，保证输入一定向前收敛。
        for (var index = 0; index < value.Length;)
        {
            if (!TryReadBstrEscape(value, index, out var codeUnit))
            {
                result.Append(value[index++]);
                continue;
            }

            if (codeUnit == 0x005F && index > 0 && index + 14 <= value.Length && TryReadBstrEscape(value, index + 7, out _))
            {
                index += 7;
                continue;
            }

            result.Append((char)codeUnit);
            index += 7;
        }

        return result.ToString();
    }

    /// <summary>中文说明：编码 XML 1.0 不允许直接出现的控制字符转义序列。</summary>
    internal static string BstrMarshal(string value)
    {
        var result = new StringBuilder(value.Length);
        var cursor = 0;
        foreach (Match match in BstrEscapeExpression.Matches(value))
        {
            result.Append(value, cursor, match.Index - cursor);
            var token = match.Value;
            if (token == "_x005F_")
            {
                cursor = match.Index + match.Length;
                if (cursor + 6 <= value.Length
                    && BstrEscapeLiteralExpression.IsMatch(value[cursor..(cursor + 6)])
                    && IsUnicodeEscape(value.AsSpan(cursor + 1, 4)))
                {
                    result.Append(token).Append("x005F").Append(token);
                }
                else
                {
                    result.Append(token).Append("x005F_");
                }

                continue;
            }

            cursor = match.Index + match.Length;
            if (IsUnicodeEscape(token.AsSpan(2, 4)))
            {
                result.Append("_x005F").Append(token);
            }
            else
            {
                result.Append(token);
            }
        }

        result.Append(value, cursor, value.Length - cursor);
        return result.ToString();
    }

    /// <summary>中文说明：按照指定占位宽度将浮点数转换为连续分数表示。</summary>
    internal static string FloatToFraction(double value, int numeratorPlaceholder, int denominatorPlaceholder)
    {
        if (denominatorPlaceholder <= 0)
        {
            return string.Empty;
        }

        var denominatorLimit = checked((long)Math.Pow(10, denominatorPlaceholder));
        var (numerator, denominator) = FloatToFractionContinued(value, denominatorLimit);
        if (numerator == 0)
        {
            return new string(' ', numeratorPlaceholder + denominatorPlaceholder + 1);
        }

        var numeratorText = numerator.ToString(CultureInfo.InvariantCulture);
        var denominatorText = denominator.ToString(CultureInfo.InvariantCulture);
        var numeratorPadding = Math.Max(numeratorPlaceholder - numeratorText.Length, 0);
        var denominatorPadding = Math.Max(denominatorPlaceholder - denominatorText.Length, 0);
        return new string(' ', numeratorPadding) + numeratorText + "/" + denominatorText + new string(' ', denominatorPadding);
    }

    /// <summary>中文说明：检查单个文件大小和累计解压大小是否超过工作簿限制。</summary>
    internal static int CheckFileSize(this File file, long fileSize, long unzipSize)
    {
        ArgumentNullException.ThrowIfNull(file);
        var limit = file.CurrentOptions.UnzipSizeLimit;
        if (limit < 0 || fileSize < 0 || fileSize > limit || unzipSize > limit)
        {
            throw Errors.UnzipSizeLimit(limit);
        }

        return 0;
    }

    /// <summary>中文说明：使用连续分数计算最接近的有限分母近似值。</summary>
    private static (long Numerator, long Denominator) FloatToFractionContinued(double value, long denominatorLimit)
    {
        long previousNumerator = 1;
        long previousDenominator = 0;
        long priorNumerator = 0;
        long priorDenominator = 1;
        long lastNumerator = 0;
        long lastDenominator = 0;
        var current = value;

        for (var iteration = 0; iteration < 128; iteration++)
        {
            // 中文说明：固定最多 128 次迭代，避免异常浮点输入造成无界循环。
            var whole = checked((long)Math.Floor(current));
            var numerator = unchecked(whole * previousNumerator + priorNumerator);
            var denominator = unchecked(whole * previousDenominator + priorDenominator);
            priorNumerator = previousNumerator;
            priorDenominator = previousDenominator;
            previousNumerator = numerator;
            previousDenominator = denominator;

            var fraction = current - whole;
            if (denominator >= denominatorLimit)
            {
                return (lastNumerator, lastDenominator);
            }

            if (Math.Abs(fraction) < 1e-12)
            {
                return (numerator, denominator);
            }

            lastNumerator = numerator;
            lastDenominator = denominator;
            current = 1.0 / fraction;
        }

        return (lastNumerator, lastDenominator);
    }

    /// <summary>中文说明：判断四位十六进制字符是否构成有效 Unicode 转义。</summary>
    private static bool IsUnicodeEscape(ReadOnlySpan<char> value)
    {
        return value.Length == 4 && int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _);
    }

    /// <summary>中文说明：从指定位置读取完整的 `_xHHHH_` 转义。</summary>
    private static bool TryReadBstrEscape(string value, int index, out int codeUnit)
    {
        codeUnit = 0;
        if (index < 0 || index + 7 > value.Length || value[index] != '_' || value[index + 1] != 'x' || value[index + 6] != '_')
        {
            return false;
        }

        return int.TryParse(value.AsSpan(index + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out codeUnit);
    }

    private static readonly Regex BstrEscapeExpression = new(@"_x[a-fA-F\d]{4}_", RegexOptions.Compiled | RegexOptions.CultureInvariant);
    private static readonly Regex BstrEscapeLiteralExpression = new(@"x[a-fA-F\d]{4}_", RegexOptions.Compiled | RegexOptions.CultureInvariant);
}

public sealed partial class File
{
    /// <summary>中文说明：保存 XML 部件属性，供命名空间更新逻辑复用。</summary>
    internal Dictionary<string, List<XmlAttributeValue>> XmlAttributes { get; } = new(StringComparer.Ordinal);

    /// <summary>中文说明：将受支持的命名空间加入指定 XML 部件的 Ignorable 列表。</summary>
    internal void SetIgnorableNamespace(string path, int index, XmlAttributeValue namespaceAttribute)
    {
        if (!XmlAttributes.TryGetValue(path, out var attributes) || index < 0 || index >= attributes.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        const string ignorableNamespaces = "c14 cdr14 a14 pic14 x14 xdr14 x14ac dsp mso14 dgm14 x15 x12ac x15ac xr xr2 xr3 xr4 xr5 xr6 xr7 xr8 xr9 xr10 xr11 xr12 xr13 xr14 xr15 x16 x16r2 mo mx mv o v";
        if (!ignorableNamespaces.Split(' ', StringSplitOptions.RemoveEmptyEntries).Contains(namespaceAttribute.LocalName, StringComparer.Ordinal))
        {
            return;
        }

        var current = attributes[index].Value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        // 中文说明：命名空间只加入一次，并以空格分隔保持 XML Ignorable 属性格式。
        if (!current.Contains(namespaceAttribute.LocalName, StringComparer.Ordinal))
        {
            attributes[index] = attributes[index] with
            {
                Value = string.Join(' ', current.Append(namespaceAttribute.LocalName))
            };
        }
    }
}
